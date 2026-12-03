from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch

from openpyxl import Workbook
from openpyxl.worksheet._read_only import ReadOnlyWorksheet
from docx import Document

from core.riello_offer_word import (
    apply_riello_offer_terms,
    generate_riello_word_offer,
    read_riello_offer_calc,
)


TEMPLATE = Path(__file__).resolve().parents[1] / "templates" / "riello" / "Offer_Company_17-08-26_TAGGED_UPS.docx"


class RielloOfferSheetTest(unittest.TestCase):
    def test_selected_sheet_controls_position_price_delivery_and_vat(self):
        with TemporaryDirectory() as directory:
            path = Path(directory) / "calc.xlsx"
            book = Workbook()
            for sheet, model, delivery, total, vat, rate in (
                (book.active, "Input Card", "CIP Минск", 1980, 0, 1),
                (book.create_sheet("DDP Алматы"), "Other UPS", "DDP Алматы", 34053, 12, 450),
            ):
                sheet.title = delivery
                sheet["D2"] = model
                sheet["C4"] = 3
                sheet["A28"] = "kzt"
                sheet["D29"] = rate
                sheet["A32"] = delivery
                sheet["B31"] = vat
                sheet["D31"] = total * vat / (100 + vat)
                sheet["D36"] = total / 3
                sheet["D37"] = total
            book.save(path)

            with patch.object(ReadOnlyWorksheet, "_get_cell", side_effect=AssertionError("re-reading sheet XML")):
                parsed = read_riello_offer_calc(path, "CIP Минск")
            self.assertEqual(parsed.sheet_name, "CIP Минск")
            self.assertEqual([item.model for item in parsed.items], ["Input Card"])
            self.assertEqual(parsed.ddp_total, 1980)
            self.assertEqual(parsed.delivery_terms, "CIP Минск")
            self.assertEqual(parsed.vat_rate, 0)
            self.assertEqual(parsed.currency, "EUR")

            reviewed = apply_riello_offer_terms(parsed, currency="USD", vat_rate=12)
            self.assertEqual(reviewed.currency, "USD")
            self.assertEqual(reviewed.items[0].total, 2217.60)
            self.assertEqual(reviewed.vat_amount, 237.60)
            self.assertEqual(parsed.items[0].total, 1980)

            other = read_riello_offer_calc(path, "DDP Алматы")
            self.assertEqual(other.items[0].model, "Other UPS")
            self.assertEqual(other.ddp_total, 34053)
            self.assertEqual(other.vat_rate, 12)
            self.assertEqual(other.currency, "KZT")

    def test_word_offer_uses_shared_revision_price_and_specification_layout(self):
        with TemporaryDirectory() as directory:
            root = Path(directory)
            path = root / "calc.xlsx"
            book = Workbook()
            sheet = book.active
            sheet.title = "CIP Минск_v1"
            sheet["D2"] = "Input Card MST 100"
            sheet["C4"] = 3
            sheet["A28"] = "kzt"
            sheet["D29"] = 1
            sheet["A32"] = "CIP Минск"
            sheet["B31"] = 0
            sheet["D36"] = 660
            sheet["D37"] = 1980
            book.save(path)

            source = read_riello_offer_calc(path, sheet.title)
            with patch("core.riello_offer_word.read_riello_offer_calc", side_effect=AssertionError("re-reading preview")):
                output = generate_riello_word_offer(
                    calc_path=path,
                    sheet_name=sheet.title,
                    source_calc=source,
                    template_path=TEMPLATE,
                    output_dir=root,
                    client_name="Demo",
                )
            document = Document(output)
            text = "\n".join(
                [paragraph.text for paragraph in document.paragraphs]
                + [cell.text for table in document.tables for row in table.rows for cell in row.cells]
            )
            self.assertIn("_rev1.docx", output.name)
            self.assertEqual(len(document.tables), 4)
            self.assertIn("одна тысяча девятьсот восемьдесят евро", text)
            self.assertIn("70% предоплата", text)
            self.assertIn("СПЕЦИФИКАЦИЯ", text)
            self.assertIn("Input Card MST 100", text)


if __name__ == "__main__":
    unittest.main()
