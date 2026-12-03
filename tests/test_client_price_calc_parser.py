from pathlib import Path
from tempfile import TemporaryDirectory
import unittest

from openpyxl import Workbook

from core.excel_calc_parser import parse_calculation
from core.riello_offer_word import read_riello_offer_calc


class ClientPriceCalculationTest(unittest.TestCase):
    def test_pac_style_calculation_uses_customer_prices_and_final_total(self):
        with TemporaryDirectory() as directory:
            path = Path(directory) / "Calc_PAC.xlsx"
            workbook = Workbook()
            sheet = workbook.active
            sheet.title = "Spare Parts"
            for cell, value in {
                "B1": "Partno.", "C1": "Q-ty", "D1": "Price per unit",
                "E1": "Price per q-ty", "F1": "Price per unit for client",
                "G1": "Price per q-ty for client",
                "A3": "UPS DPA UPScale ST40kW S2", "B3": "4NWP101578R22AA",
                "C3": 2, "D3": 2000, "E3": 4000, "F3": 2980, "G3": 5960,
                "A4": "UPS Module DPA UPScale 20kW", "B4": "00-9383",
                "C4": 2, "D4": 3140, "E4": 6280, "F4": 4679, "G4": 9358,
                "A16": "Total EXW for us", "E16": 10280, "G16": 15318,
                "A17": "€, euro", "A30": "TOTAL DDP - ALA", "E30": 15300,
                "A31": "kzt", "A32": "Rate of currency", "E32": 1,
                "A34": "VAT, %", "B34": 0,
                "A35": "TOTAL DDP - ALA", "E35": 15300,
            }.items():
                sheet[cell] = value
            workbook.create_sheet("Лист1")["A1"] = "Raw supplier positions"
            workbook.save(path)

            result = parse_calculation(path)
            self.assertEqual(result.sheet_name, "Spare Parts")
            self.assertEqual(len(result.items), 2)
            self.assertEqual(result.items[0].code, "4NWP101578R22AA")
            self.assertEqual(result.items[0].qty, 2)
            self.assertEqual(result.items[0].unit_price, 2980)
            self.assertEqual(result.items[0].total_price, 5960)
            self.assertEqual(result.items[1].total_price, 9358)
            self.assertEqual(result.currency, "EUR")
            self.assertEqual(result.exchange_rate, 1)
            self.assertEqual(result.vat_percent, 0)
            self.assertEqual(result.delivery_basis, "DDP ALA")
            self.assertEqual(result.subtotal, 15318)
            self.assertEqual(result.grand_total, 15300)
            self.assertEqual(len(result.warnings), 1)
            self.assertIn("18,00 EUR", result.warnings[0])

            preview = read_riello_offer_calc(path, "Spare Parts")
            self.assertEqual(len(preview.items), 2)
            self.assertEqual(preview.items[0].code, "4NWP101578R22AA")
            self.assertEqual(preview.items[0].kind, "ИБП")
            self.assertEqual(preview.currency, "EUR")
            self.assertEqual(preview.vat_rate, 0)
            self.assertEqual(preview.delivery_terms, "DDP ALA")
            self.assertEqual(preview.ddp_total, 15300)
            self.assertIn("18,00 EUR", preview.warnings[0])


if __name__ == "__main__":
    unittest.main()
