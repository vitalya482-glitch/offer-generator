from pathlib import Path
from tempfile import TemporaryDirectory
import unittest

from openpyxl import load_workbook

from core.riello_excel_exporter import (
    RielloQuoteConfig,
    RielloQuoteLine,
    export_riello_excel,
    is_riello_calc_template,
)
from core.riello_price import RielloPriceItem


ROOT = Path(__file__).resolve().parents[1]
RIELLO_TEMPLATE = ROOT / "templates" / "riello" / "calc_08-04-26 UPS.xlsx"
STULZ_TEMPLATE = ROOT / "templates" / "calc exel" / "Calc_14-08-26 Stulz.xlsx"


class RielloExcelExporterTest(unittest.TestCase):
    def setUp(self):
        item = RielloPriceItem("MHT 100", "EMHTM10ANB00RUB", "800 x 850 x 1900", 700, 10455)
        self.line = RielloQuoteLine(item, 1)

    def test_rejects_stulz_template_before_saving(self):
        self.assertTrue(is_riello_calc_template(RIELLO_TEMPLATE))
        self.assertFalse(is_riello_calc_template(STULZ_TEMPLATE))
        with TemporaryDirectory() as directory:
            output = Path(directory) / "result.xlsx"
            with self.assertRaisesRegex(ValueError, "не шаблон расчета Riello"):
                export_riello_excel(STULZ_TEMPLATE, output, RielloQuoteConfig("Client", lines=[self.line]))
            self.assertFalse(output.exists())

    def test_ups_and_many_options_fit_template_and_keep_links(self):
        config = RielloQuoteConfig("UPS Servis Plus", lines=[self.line] * 12)
        with TemporaryDirectory() as directory:
            output = Path(directory) / "result.xlsx"
            export_riello_excel(RIELLO_TEMPLATE, output, config)
            workbook = load_workbook(output)
            try:
                conf = workbook["conf"]
                ups = workbook["UPS configuration"]
                ddp = next(sheet for sheet in workbook if sheet.title.lower().startswith("ddp"))
                self.assertEqual(conf["B3"].value, "MHT 100")
                self.assertEqual(conf["F15"].value, "=SUM(F3:F14)")
                self.assertEqual(ups["F8"].value, 10455)
                self.assertEqual(ups["G15"].value, 1)
                self.assertEqual(ups["H17"].value, "=SUM(H4:H15)")
                self.assertEqual(ddp["C6"].value, "=conf!F15")
                self.assertTrue(workbook._external_links)
            finally:
                workbook.close()


if __name__ == "__main__":
    unittest.main()
