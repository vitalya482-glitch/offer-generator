from concurrent.futures import ThreadPoolExecutor
from pathlib import Path
from tempfile import TemporaryDirectory
from threading import Barrier, local
from unittest import TestCase
from unittest.mock import patch

from docx import Document
from openpyxl import Workbook, load_workbook

from brands import stulz_runtime
from brands.stulz_position_selection_runtime import _filter_calc
from core.excel_calc_maker import ExcelCalcMaker
from core.excel_reader import parse_stulz_calc
from core.models import CalcData, OfferContext, OfferItem
from core.offer_document import money_in_words
from core.output_files import staged_output
from core.riello_offer_word import generate_riello_word_offer
from core.stulz_calc_writer import StulzCalcWriter
from core.stulz_reference import import_options_from_xlsm


ROOT = Path(__file__).resolve().parents[1]


class OfferIntegrityTest(TestCase):
    def test_fresh_calc_requires_saved_prices_and_explicit_zero_is_valid(self):
        with TemporaryDirectory() as directory:
            path = Path(directory) / "Calc.xlsx"
            template = next((ROOT / "templates/calc exel").glob("*.xlsx"))
            book = load_workbook(template, read_only=True)
            sheet = book.sheetnames[0]
            book.close()
            StulzCalcWriter().write(template_path=template, sheet_name=sheet, output_path=path,
                                    models=[dict(model="Audit", qty_value=2, unit_purchase_price=100, currency="EUR")],
                                    currency="EUR", delivery_terms="DDP", delivery_point="ALA", exchange_rate=1,
                                    vat_percent=12, margin_percent=20)
            with self.assertRaisesRegex(ValueError, "Пересчитайте"):
                parse_stulz_calc(path, sheet)
            book = Workbook()
            ws = book.active
            for row in ([], ["Model", None, None, "Q-ty", "Free"], ["Quantity", None, None, 2],
                        ["Total per unit", None, None, None, 0], ["TOTAL", None, None, None, 0]):
                ws.append(row)
            book.save(path)
            self.assertEqual(parse_stulz_calc(path, ws.title).items[0].total_price, 0)

    def test_spec_mapping_keeps_original_row_identity(self):
        root = Path(".")
        ctx = OfferContext("Stulz", root, root, root, root, "Audit",
                           brand_options={"stulz_disabled_item_indexes": [0]})
        items = [OfferItem(i, "Duplicate", i, 1, i) for i in (1, 2, 3)]
        data = _filter_calc(ctx, CalcData("Calc", "1", "EUR", 0, 1, "DDP", items=items))
        ctx.spec_models = [dict(calc_key=f"calc:{i}:duplicate", model="Duplicate", source_dir=f"folder{i}")
                           for i in (1, 2)]
        result = stulz_runtime._physical_specs(ctx, data)
        self.assertEqual([(r["source_dir"], r["qty"]) for r in result], [("folder1", 2), ("folder2", 3)])
        for row in ctx.spec_models:
            row["enabled"] = False
        with patch.object(stulz_runtime, "discover_stulz_spec_entries", side_effect=AssertionError):
            self.assertEqual(stulz_runtime._physical_specs(ctx, data), [])

    def test_word_includes_each_paid_option_fraction_and_source_currency(self):
        with TemporaryDirectory() as directory:
            root = Path(directory)
            source = root / "price.xlsx"
            book = Workbook()
            sheet = book.active
            sheet.title = "DDP Алматы"
            for key, value in {"D2": "UPS A", "E2": "Option X", "C4": 1, "A11": "USD", "A28": "KZT",
                               "D29": 500, "A32": "DDP", "B31": 0, "D36": 100.75, "D37": 100.75,
                               "E36": 20, "E37": 20}.items():
                sheet[key] = value
            book.save(source)
            output = generate_riello_word_offer(calc_path=source, sheet_name=sheet.title,
                template_path=next((ROOT / "templates/riello").glob("*.docx")), output_dir=root, client_name="Demo")
            doc = Document(output)
            rows = [r.cells for r in doc.tables[0].rows]
            self.assertEqual([r[-1].text for r in rows[1:]], ["100,75", "20,00", "120,75"])
            text = "\n".join(p.text for p in doc.paragraphs)
            self.assertIn("1 USD = 500 тенге", text)
            self.assertIn("сто двадцать тенге 75", text)
            for code in ("EUR", "USD", "KZT", "CHF"):
                for cents in (1, 50, 75):
                    self.assertIn(f" {cents:02} ", money_in_words(120 + cents / 100, code))

    def test_concurrent_revisions_literal_text_and_supplier_total(self):
        with TemporaryDirectory() as directory:
            root = Path(directory)
            template = next((ROOT / "templates/riello").glob("*.xlsx"))
            barrier, state = Barrier(2), local()
            next_path = ExcelCalcMaker.next_output_path
            def select(*args, **kwargs):
                path = next_path(*args, **kwargs)
                if not getattr(state, "synchronized", False):
                    state.synchronized = True
                    barrier.wait(timeout=10)
                return path
            def save(name, total=200):
                return ExcelCalcMaker().make_calc([dict(name=name, quantity=2, unit_price=100,
                        total=total, currency="EUR")], brand="Riello", client_name="Demo",
                        template_path=template, output_dir=root)
            with self.assertRaisesRegex(ValueError, "180"):
                save("Discount", 180)
            with patch.object(ExcelCalcMaker, "next_output_path", staticmethod(select)), ThreadPoolExecutor(2) as pool:
                paths = list(pool.map(save, ["=Label", "Second"]))
            self.assertEqual(len(set(paths)), 2)
            for path, expected in zip(paths, ["=Label", "Second"]):
                book = load_workbook(path)
                try:
                    cell = book["conf"]["B3"]
                    self.assertEqual((cell.data_type, cell.value), ("s", expected))
                    self.assertEqual(book["conf"]["F3"].data_type, "f")
                finally:
                    book.close()
            original = paths[0].read_bytes()
            with self.assertRaises(OSError), staged_output(paths[0], overwrite=True) as staging:
                staging.write_bytes(b"unfinished")
                raise OSError("write interrupted")
            self.assertEqual(paths[0].read_bytes(), original)

    def test_dictionary_import_reads_standard_xlsx(self):
        with TemporaryDirectory() as directory:
            path = Path(directory) / "dictionary.xlsx"
            book = Workbook()
            book.active.title = "Options"
            book.active.append(["A", "Source", "Перевод"])
            book.save(path)
            self.assertEqual(import_options_from_xlsm(path)[0]["ru_description"], "Перевод")
