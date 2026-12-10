import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

import fitz

from core.models import CalcData, OfferItem
from core.stulz_spec_catalog import discover_stulz_spec_entries
from core.stulz_specification import build_stulz_specification


def write_pdf(path, lines):
    with fitz.open() as document:
        page = document.new_page()
        for x, y, text in lines:
            page.insert_text((x, y), text)
        document.save(path)


class OrderSpecificationTest(unittest.TestCase):
    def test_offer_reads_order_and_winplan_without_a_drawing(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            order = root / "Project_OrderSpec_ASU221A.pdf"
            write_pdf(order, [
                (20, 30, "Order specification Stulz GmbH"),
                (20, 50, "Project: Wrong_ASU211A"), (20, 70, "Quantity: 8"),
                (20, 90, "Selected unit: ASU 221 A"),
                (340, 110, "Sales price"), (430, 110, "Purchase price"),
                (120, 130, "ASU 221 A(CA99487)"), (340, 130, "150,00"), (430, 130, "150,00"),
                (20, 150, "CE99948"), (95, 150, "2"), (120, 150, "Shutdown by external firealarm"),
                (340, 150, "535,00"), (430, 150, "535,00"), (120, 165, "with reset at controller"),
                (20, 185, "Total per device:"),
            ])
            winplan = root / "Project_WinPlan_ASU221A.pdf"
            # Values appear before labels in the PDF content stream.
            write_pdf(winplan, [
                (20, 30, "Data sheet"), (20, 50, "Unit"),
                (170, 70, "18,0 kW"), (400, 70, "6 500 m3/h"),
                (20, 70, "Cooling capacity (total):"), (300, 70, "Airflow:"),
                (20, 90, "Fan (Data per unit)"), (20, 110, "StulzSelect Vers. 5.5.0 CN"),
            ])
            entry, = discover_stulz_spec_entries(root)
            self.assertEqual((entry.model, entry.quantity, entry.calc_pdf), ("ASU221A", 8, order))
            self.assertEqual(discover_stulz_spec_entries(root, include_order_specs=False), [])

            calc = CalcData("Calc", "1", "KZT", 16, 1, "DDP", items=[OfferItem(1, "ASU221A", 4, 5, 20)])
            with patch("core.pdf_parsers.stulz_calc_pdf._remember_missing_option"):
                data = build_stulz_specification(root, calc)
            self.assertEqual((data.calc_pdf, data.winplan_pdf, data.drawing_pdf), (order, winplan, None))
            option, = data.options
            self.assertEqual((option.code, option.qty), ("CE99948", "2 * 4 шт"))
            self.assertEqual(option.source_name, "Shutdown by external firealarm with reset at controller")
            self.assertEqual([row.value for row in data.technical_specs], ["18,0 кВт", "6 500 м³/ч"])

            # Adding the priced PDF must preserve the original Calc-based set.
            priced = root / "Project_Calc.pdf"
            write_pdf(priced, [(20, 30, "1401862 ASU 221 A 100,00 EUR")])
            self.assertEqual([e.calc_pdf for e in discover_stulz_spec_entries(root)], [priced])
