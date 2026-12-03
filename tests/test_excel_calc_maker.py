from datetime import datetime
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

from core.excel_calc_maker import ExcelCalcMaker


TEMPLATE = Path(__file__).resolve().parents[1] / "templates" / "riello" / "calc_08-04-26 UPS.xlsx"


class ExcelCalcMakerTest(unittest.TestCase):
    def test_riello_template_receives_selected_rows_and_dynamic_totals(self):
        rows = [
            {"name": "UPS 60 kVA", "brand": "Riello", "quantity": 2, "unit_price": 1250.5, "currency": "EUR", "delivery_terms": "EXW Italy"},
            {"name": "Battery cabinet", "brand": "Riello", "quantity": 3, "unit_price": 400, "currency": "EUR", "delivery_terms": "DAP Almaty"},
            *[
                {"name": f"Option {index}", "brand": "Riello", "quantity": 1, "unit_price": index * 10, "currency": "EUR", "delivery_terms": "EXW Italy"}
                for index in range(3, 13)
            ],
        ]
        with TemporaryDirectory() as directory:
            output = ExcelCalcMaker().make_calc(
                rows,
                brand="Riello",
                client_name="Demo Client",
                template_path=TEMPLATE,
                output_dir=directory,
                now=datetime(2026, 10, 2),
            )
            workbook = load_workbook(output, data_only=False)
            try:
                conf = workbook["conf"]
                config = workbook["UPS configuration"]
                ddp = workbook[workbook.sheetnames[0]]
                conf_total = 3 + len(rows)
                config_total = 4 + len(rows)

                self.assertEqual(conf["B3"].value, "UPS 60 kVA")
                self.assertEqual(conf["F3"].value, "=D3*E3")
                self.assertEqual(conf[f"B{conf_total}"].value, "TOTAL")
                self.assertEqual(conf[f"F{conf_total}"].value, f"=SUM(F3:F{conf_total - 1})")
                self.assertEqual(config["I4"].value, "EXW Italy")
                self.assertEqual(config[f"B{config_total - 1}"].value, "Option 12")
                self.assertEqual(config[f"H{config_total}"].value, f"=SUM(H4:H{config_total - 1})")
                self.assertEqual(ddp["D2"].value, "UPS 60 kVA")
                self.assertEqual(ddp["D4"].value, 2)
                self.assertEqual(ddp["D6"].value, "=conf!D3")
                self.assertEqual(ddp["D8"].value, "=D4*D6*D7")
                self.assertEqual(ddp["D12"].value, "EXW Italy")
                self.assertEqual(ddp["E2"].value, "Battery cabinet")
                self.assertEqual(ddp["E4"].value, 3)
                self.assertEqual(ddp["E6"].value, "=conf!D4")
                self.assertEqual(ddp["E8"].value, "=E4*E6*E7")
                self.assertEqual(ddp["E12"].value, "DAP Almaty")
                self.assertEqual(ddp["E23"].value, "=SUM(E8:E22)")
                self.assertEqual(ddp["E24"].value, "=E23*$B$24/100")
                self.assertEqual(ddp["E36"].value, "=ROUND(E35/E4,0.5)")
                self.assertEqual(ddp["E37"].value, "=E36*E4")
                last_column = get_column_letter(3 + len(rows))
                self.assertEqual(ddp[f"{last_column}2"].value, "Option 12")
                self.assertEqual(ddp[f"{last_column}6"].value, "=conf!D14")
                self.assertEqual(ddp[f"{last_column}23"].value, f"=SUM({last_column}8:{last_column}22)")
                self.assertNotIn("C4:D4", {str(item) for item in ddp.merged_cells.ranges})
                self.assertNotIn("C6:D6", {str(item) for item in ddp.merged_cells.ranges})
                self.assertTrue(workbook.calculation.fullCalcOnLoad)
                # This template's defined names depend on its external-link
                # relationship; dropping the relationship makes Excel repair
                # every generated calculation on open.
                self.assertTrue(workbook._external_links)
            finally:
                workbook.close()

    def test_mixed_currencies_are_rejected_before_writing(self):
        rows = [
            {"name": "EUR item", "quantity": 1, "unit_price": 10, "currency": "EUR"},
            {"name": "USD item", "quantity": 1, "unit_price": 10, "currency": "USD"},
        ]
        with TemporaryDirectory() as directory:
            with self.assertRaisesRegex(ValueError, "несколько валют"):
                ExcelCalcMaker().make_calc(
                    rows,
                    brand="Riello",
                    client_name="Demo Client",
                    template_path=TEMPLATE,
                    output_dir=directory,
                )
            self.assertEqual(list(Path(directory).glob("*.xlsx")), [])


if __name__ == "__main__":
    unittest.main()
