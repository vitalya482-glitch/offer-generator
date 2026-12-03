import os
os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from concurrent.futures import ThreadPoolExecutor
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest import TestCase
from unittest.mock import patch
import shutil

from docx import Document
from openpyxl import Workbook, load_workbook
from PySide6.QtCore import QSettings

from core.models import OfferContext
from core.offer_workflow import SourceChanged, effective_review, generate_reviewed, match_specifications, read_review
from core.template_bindings import DIRECTIONS, TemplateBindings, binding_key, validate_template


def make_calc(path, model="Unit A", *, duplicate=False):
    path.parent.mkdir(parents=True, exist_ok=True)
    workbook = Workbook()
    for sheet, suffix, price in ((workbook.active, "", 100),
                                 (workbook.create_sheet("Other"), " other", 300)):
        if sheet is workbook.active:
            sheet.title = "Calc"
        for row in (["Version 1"], ["Model", None, None, "Q-ty", model + suffix],
                    ["Quantity", None, None, 2], ["Total per unit", None, None, None, price],
                    ["TOTAL", None, None, None, 2 * price], ["VAT, %", 0], ["DDP Алматы"]):
            sheet.append(row)
        sheet["E5"].number_format = '#,##0.00 "EUR"'
        if duplicate:
            for cell, value in {"G2": "Q-ty", "H2": model + suffix, "G3": 3, "H4": 150, "H5": 450}.items():
                sheet[cell] = value
            sheet["H5"].number_format = '#,##0.00 "EUR"'
    workbook.save(path)
    return path


def make_riello_calc(path):
    path.parent.mkdir(parents=True, exist_ok=True)
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "CIP"
    for cell, value in {"D2": "Riello UPS", "C4": 2, "A28": "EUR", "D29": 1,
                        "B31": 0, "D31": 0, "D36": 100, "D37": 200, "A32": "CIP Минск"}.items():
        sheet[cell] = value
    workbook.save(path)
    return path


def document_text(path):
    document = Document(path)
    return "\n".join([p.text for p in document.paragraphs]
                     + [c.text for t in document.tables for r in t.rows for c in r.cells])


def parameters(review):
    return dict(currency=review.currency, vat=review.vat if review.vat is not None else 0,
                vat_included=review.vat_included if review.vat_included is not None else False,
                delivery=review.delivery, payment_terms="Test payment", delivery_time="Test delivery",
                project_name="Demo project", version="2", engineering=True, installation=True, startup=True)


class OfferWorkflowTest(TestCase):
    def context(self, root, path, direction, settings, sheet="Calc"):
        return OfferContext(DIRECTIONS[direction], root, Path(TemplateBindings(settings).path(direction)),
                            path, root / "wrong-stale-output", "Demo Client", sheet_name=sheet,
                            brand_options={"stulz_include_specifications": False})

    def test_real_documents_all_four_directions_and_dc_languages(self):
        with TemporaryDirectory() as directory:
            root = Path(directory).resolve()
            settings = QSettings(str(root / "test.ini"), QSettings.IniFormat)
            for direction in ("stulz", "riello", "dc_eltek", "hvac"):
                with self.subTest(direction=direction):
                    path = (make_riello_calc if direction == "riello" else make_calc)(root / direction / "Sales" / "Calc.xlsx")
                    sheet = "CIP" if direction == "riello" else "Calc"
                    original, template = path.read_bytes(), TemplateBindings(settings).path(direction)
                    template_bytes = Path(template).read_bytes()
                    review = read_review(path, sheet, direction)
                    selected = {item.key for item in review.items}
                    context = self.context(root, path, direction, settings, sheet)
                    for language in (("ru", "en") if direction == "dc_eltek" else ("ru",)):
                        output = generate_reviewed(review, selected, parameters(review), context, language=language)
                        self.assertEqual(output.parent, path.parent)
                        text = document_text(output)
                        self.assertIn("Demo Client", text)
                        self.assertIn(review.items[0].name, text)
                        self.assertIn("200,00", text)
                        self.assertIn("Test payment", text)
                        self.assertIn("Test delivery", text)
                        self.assertNotIn("{{", text)
                        if language == "en":
                            self.assertIn("COMMERCIAL OFFER", text)
                    self.assertEqual(path.read_bytes(), original)
                    self.assertEqual(Path(template).read_bytes(), template_bytes)
                    self.assertFalse((root / "wrong-stale-output").exists())

    def test_currency_terms_use_calc_rate_in_all_four_directions(self):
        with TemporaryDirectory() as directory:
            root = Path(directory).resolve()
            settings = QSettings(str(root / "test.ini"), QSettings.IniFormat)
            for direction in ("stulz", "riello", "dc_eltek", "hvac"):
                with self.subTest(direction=direction):
                    path = root / direction / "Sales" / "Calc.xlsx"
                    if direction == "riello":
                        make_riello_calc(path)
                        sheet = "CIP"
                        source_currency = "USD"
                    else:
                        make_calc(path, duplicate=True)
                        sheet = "Calc"
                        source_currency = "EUR"
                    workbook = load_workbook(path)
                    if direction == "riello":
                        workbook[sheet]["A28"] = "KZT"
                        workbook[sheet]["A11"] = source_currency
                        workbook[sheet]["D29"] = 530
                    else:
                        workbook[sheet].append(["Rate of currency", 530])
                        for cell in ("E5", "H5"):
                            workbook[sheet][cell].number_format = '#,##0.00 "KZT"'
                    workbook.save(path)
                    workbook.close()
                    review = read_review(path, sheet, direction)
                    self.assertEqual(review.currency, "KZT")
                    context = self.context(root, path, direction, settings, sheet)
                    # The user adds the marker to their own HVAC template.
                    # Exercise that contract using a temporary copy only.
                    if direction == "hvac":
                        template = Document(context.template_path)
                        template.add_paragraph("{{currency_terms}}")
                        context.template_path = root / "hvac-template.docx"
                        template.save(context.template_path)
                    expected = (
                        f"Расчет был сделан в тенге согласно курса 1 {source_currency} = 530 тенге, "
                        "при увеличении данного курса более чем на 1 % стоимость предложения будет неактуальна."
                    )
                    for language in (("ru", "en") if direction == "dc_eltek" else ("ru",)):
                        output = generate_reviewed(review, {"0"}, parameters(review), context, language=language)
                        text = document_text(output)
                        if language == "en":
                            self.assertIn("1 EUR = 530 tenge", text)
                            self.assertIn("increases by more than 1%", text)
                            self.assertIn("the offer price will no longer be valid", text)
                        else:
                            self.assertIn(expected, text)
                        self.assertNotIn("{{currency_terms}}", text)
                        self.assertNotIn("на 3 тенге", text)
                        self.assertIn("200,00", text)
                        if direction != "riello":
                            self.assertNotIn("650,00", text)

    def test_currency_terms_do_not_invent_a_conversion_rate(self):
        from core.offer_document import build_currency_terms
        for rate in (None, 0, 1, -530, float("nan"), float("inf")):
            with self.subTest(rate=rate):
                self.assertEqual(build_currency_terms("KZT", rate), "Стоимость указана в тенге.")
        self.assertEqual(
            build_currency_terms("KZT", 530.5, "CHF"),
            "Расчет был сделан в тенге согласно курса 1 CHF = 530,50 тенге, "
            "при увеличении данного курса более чем на 1 % стоимость предложения будет неактуальна.",
        )
        self.assertIn("на день оплаты", build_currency_terms("EUR", 1))

    def test_duplicate_names_keep_original_selection_and_sheet_prices(self):
        with TemporaryDirectory() as directory:
            root = Path(directory).resolve()
            path = make_calc(root / "Sales" / "Calc.xlsx", duplicate=True)
            settings = QSettings(str(root / "test.ini"), QSettings.IniFormat)
            for direction in ("stulz", "dc_eltek", "hvac"):
                review = read_review(path, "Calc", direction)
                effective = effective_review(review, {"1"}, parameters(review))
                self.assertEqual([(item.qty, item.total) for item in effective.items], [(3, 450)])
                self.assertEqual(len(review.items), 2)
                output = generate_reviewed(review, {"1"}, parameters(review), self.context(root, path, direction, settings))
                text = document_text(output)
                self.assertIn("450,00", text)
                self.assertNotIn("650,00", text)
            other = read_review(path, "Other", "hvac")
            self.assertEqual(other.items[0].total, 600)
            self.assertIn("other", other.items[0].name)

    def test_riello_vat_preview_and_word_agree(self):
        with TemporaryDirectory() as directory:
            root = Path(directory).resolve()
            path = make_riello_calc(root / "Sales" / "Calc.xlsx")
            settings = QSettings(str(root / "test.ini"), QSettings.IniFormat)
            review = read_review(path, "CIP", "riello")
            values = dict(parameters(review), vat=12, currency="USD")
            effective = effective_review(review, {"0"}, values)
            self.assertEqual(effective.items[0].total, 224)
            output = generate_reviewed(review, {"0"}, values, self.context(root, path, "riello", settings, "CIP"))
            text = document_text(output)
            self.assertIn("224,00", text)
            self.assertIn("доллар", text)
            self.assertIn("12%", text)
            self.assertEqual(review.items[0].total, 200)

    def test_changed_source_and_changed_snapshot_block_output(self):
        with TemporaryDirectory() as directory:
            root = Path(directory).resolve()
            path = make_calc(root / "Sales" / "Calc.xlsx")
            settings = QSettings(str(root / "test.ini"), QSettings.IniFormat)
            review = read_review(path, "Calc", "dc_eltek")
            context = self.context(root, path, "dc_eltek", settings)
            original = path.read_bytes()
            path.write_bytes(original + b"changed")
            with self.assertRaises(SourceChanged):
                generate_reviewed(review, {"0"}, parameters(review), context)
            path.write_bytes(original)
            review = read_review(path, "Calc", "dc_eltek")
            copy = shutil.copyfile
            def tamper(source, destination):
                result = copy(source, destination)
                if Path(source) == path:
                    path.write_bytes(original + b"changed during copy")
                return result
            with patch("core.offer_workflow.shutil.copyfile", side_effect=tamper), self.assertRaises(SourceChanged):
                generate_reviewed(review, {"0"}, parameters(review), context)
            self.assertFalse(list(path.parent.glob("*.docx")))

    def test_binding_migration_external_paths_persistence_and_invalid_templates(self):
        with TemporaryDirectory() as directory:
            root = Path(directory).resolve()
            settings_path = str(root / "test.ini")
            settings = QSettings(settings_path, QSettings.IniFormat)
            bindings = TemplateBindings(settings)
            external = root / "external.docx"
            shutil.copyfile(bindings.path("dc_eltek"), external)
            settings.setValue("dc_eltek_template_path", str(external))
            bindings.migrate()
            self.assertEqual(bindings.path("dc_eltek"), str(external))
            self.assertFalse(settings.contains(binding_key("riello")))
            self.assertTrue(all(validate_template(key, bindings.path(key)).valid for key in ("stulz", "riello", "dc_eltek", "hvac")))
            bindings.save({"genset": str(external), "dc_eltek": str(root / "missing.docx")})
            reopened = TemplateBindings(QSettings(settings_path, QSettings.IniFormat))
            self.assertEqual(reopened.path("dc_eltek"), str(root / "missing.docx"))
            self.assertFalse(validate_template("dc_eltek", reopened.path("dc_eltek")).valid)
            self.assertFalse(validate_template("Generator", reopened.path("genset")).supported)
            external.write_text("not Word")
            self.assertFalse(validate_template("dc_eltek", external).valid)
            document = Document()
            document.add_paragraph("{{client_company_full}}")
            document.save(external)
            status = validate_template("dc_eltek", external)
            self.assertFalse(status.valid)
            self.assertIn("item_name", status.message)

    def test_missing_prices_and_unimplemented_directions_cannot_generate(self):
        with TemporaryDirectory() as directory:
            root = Path(directory).resolve()
            path = make_calc(root / "Sales" / "Calc.xlsx")
            settings = QSettings(str(root / "test.ini"), QSettings.IniFormat)
            review = read_review(path, "Calc", "battery")
            with self.assertRaisesRegex(ValueError, "не подключено"):
                generate_reviewed(review, {"0"}, parameters(review), self.context(root, path, "battery", settings))
            from openpyxl import load_workbook
            book = load_workbook(path)
            book["Calc"]["E4"] = "=100"
            book["Calc"]["E5"] = "=200"
            book.save(path)
            for direction in ("stulz", "dc_eltek", "hvac"):
                with self.subTest(direction=direction), self.assertRaises(ValueError):
                    read_review(path, "Calc", direction)

    def test_atomic_write_and_concurrent_dc_revisions(self):
        with TemporaryDirectory() as directory:
            root = Path(directory).resolve()
            path = make_calc(root / "Sales" / "Calc.xlsx")
            settings = QSettings(str(root / "test.ini"), QSettings.IniFormat)
            review = read_review(path, "Calc", "dc_eltek")
            context = self.context(root, path, "dc_eltek", settings)
            def write(_):
                return generate_reviewed(review, {"0"}, parameters(review), context)
            with ThreadPoolExecutor(2) as pool:
                paths = list(pool.map(write, range(2)))
            self.assertEqual(len(set(paths)), 2)
            originals = {path: path.read_bytes() for path in paths}
            with patch("docx.document.Document.save", side_effect=OSError("write interrupted")), self.assertRaises(OSError):
                write(0)
            self.assertEqual({path: path.read_bytes() for path in paths}, originals)
            self.assertEqual(set(path.parent.glob("*.docx")), set(paths))

    def test_stulz_matches_city_and_physical_model_independently(self):
        from types import SimpleNamespace
        from gui.pages.stulz_calc_mapping_runtime import match_spec_rows

        def entry(city, folder, model="ASD1152A"):
            pdf = Path(folder) / f"CyberSheet_{city}_Calc.pdf"
            return dict(key=str(pdf), model=model, qty=1, source_dir=str(pdf.parent),
                        source_label=folder, calc_pdf=str(pdf))

        aktau = entry("Aktau", "supplier-1")
        aktobe = entry("Project", "SAM@CyberSheet_Aktobe_ASD 1152 A")
        entries = [aktobe, entry("Aktau", "other-model", "ASD1152AB"), aktau,
                   entry("AktauWest", "other-site")]
        names = ["Актау ASD 1152 A + KSV", "ASD1152A (Aktobe)", "Uralsk ASD1152A",
                 "Aktau ASD1152", "Akt ASD1152A"]
        items = [SimpleNamespace(name=name, qty=1, legend="Version 1") for name in names]
        with patch("gui.pages.stulz_calc_mapping_runtime._discover_for_context", return_value=entries):
            rows = match_spec_rows(None, items, {})
            self.assertEqual([r["spec_key"] for r in rows], [aktau["key"], aktobe["key"], "", "", ""])
            # An obsolete automatic assignment cannot override new physical evidence.
            cached = dict(rows[0], spec_key=aktobe["key"])
            self.assertEqual(match_spec_rows(None, items, {cached["calc_key"]: cached}), rows)
            entries.append(entry("Aktau", "another-revision"))
            self.assertFalse(match_spec_rows(None, items, {})[0]["spec_key"])
            manual = dict(rows[0], mapping_mode="manual")
            restored = match_spec_rows(None, items, {manual["calc_key"]: manual})
            self.assertEqual(restored[0], manual)

    def test_stulz_physical_specifications_keep_duplicate_position_identity(self):
        import fitz
        from gui.pages.stulz_calc_mapping_runtime import spec_selection
        with TemporaryDirectory() as directory:
            root = Path(directory).resolve()
            path = make_calc(root / "Sales" / "Calc.xlsx", "ASD211A", duplicate=True)
            spec_dir = root / "Specifications"
            for name, qty in (("CityA", 2), ("CityB", 3)):
                folder = spec_dir / name
                folder.mkdir(parents=True)
                document = fitz.open()
                document.new_page().insert_text((72, 72),
                    f"1401862 ASD 211 A 100.00 EUR\nQuantity: {qty}\nTotal per device: 100.00 EUR")
                document.save(folder / "Calc.pdf")
                document.close()
            review = read_review(path, "Calc", "stulz")
            rows = match_specifications(review, str(root), str(spec_dir), {})
            self.assertEqual([Path(row["source_dir"]).name for row in rows], ["CityA", "CityB"])
            self.assertNotEqual(rows[0]["calc_key"], rows[1]["calc_key"])
            settings = QSettings(str(root / "test.ini"), QSettings.IniFormat)
            context = self.context(root, path, "stulz", settings)
            context.pdf_dir = spec_dir
            context.spec_models = [spec_selection(row) for row in rows]
            context.brand_options["stulz_include_specifications"] = True
            with patch("core.pdf_parsers.stulz_calc_pdf.save_missing_options"):
                output = generate_reviewed(review, {"1"}, parameters(review), context)
            text = document_text(output)
            self.assertIn("450,00", text)
            self.assertIn("CityB", text)
            self.assertNotIn("CityA", text)
