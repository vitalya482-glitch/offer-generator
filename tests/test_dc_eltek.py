import unittest
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch

from openpyxl import Workbook

from brands.dc_eltek import read_dc_eltek_offer_items
from core.excel_calc_parser import parse_calculation
from core.excel_reader import parse_stulz_calc


class EltekQuantityColumnsTest(unittest.TestCase):
    def test_paired_columns_are_parsed_once_in_the_common_parser(self):
        with TemporaryDirectory() as directory:
            path = Path(directory) / 'calculation.xlsx'
            workbook = Workbook()
            sheet = workbook.active
            sheet.title = 'DDP_Almaty'
            sheet.append([])
            sheet.append(['Model', None, None, 'Q-ty', 'Station A', None, 'Q-ty', 'Station B'])
            sheet.append(['Quantity', None, None, 2, None, None, 3, None])
            sheet.append(['Total per unit', None, None, None, 100, None, None, 200])
            sheet.append(['TOTAL', None, None, None, 200, None, None, 600])
            sheet.append(['EUR'])
            workbook.save(path)

            common = parse_calculation(path, 'DDP_Almaty')
            stulz = parse_stulz_calc(path, 'DDP_Almaty')
            with patch("brands.dc_eltek.parse_calculation", wraps=parse_calculation) as parse:
                eltek = read_dc_eltek_offer_items(path, 'DDP_Almaty')
                self.assertEqual(read_dc_eltek_offer_items(path, sheet.title), eltek)
                parse.assert_called_once()
                sheet["E2"] = "Updated station"
                workbook.save(path)
                updated = read_dc_eltek_offer_items(path, sheet.title)
                self.assertEqual(updated["items"][0]["name"], "Updated station")

        self.assertEqual(
            [(item.name, item.qty, item.unit_price, item.total_price, item.source_col)
             for item in common.items],
            [('Station A', 2, 100, 200, 5), ('Station B', 3, 200, 600, 8)],
        )
        self.assertEqual(
            [(item['name'], item['quantity'], item['unit_price'], item['total'], item['source_column'])
             for item in eltek['items']],
            [('Station A', 2, 100, 200, 5), ('Station B', 3, 200, 600, 8)],
        )
        self.assertEqual(eltek['summary']['total'], 800)
        self.assertEqual(
            [(item.name, item.qty, item.unit_price, item.total_price) for item in stulz.items],
            [('Station A', 2, 100, 200), ('Station B', 3, 200, 600)],
        )

    def test_row_oriented_table_is_normalized_to_the_same_common_item_model(self):
        with TemporaryDirectory() as directory:
            path = Path(directory) / 'table_calculation.xlsx'
            workbook = Workbook()
            sheet = workbook.active
            sheet.title = 'Offer'
            sheet.append(['Description', 'Quantity', 'Unit price', 'Total'])
            sheet.append(['Station A', 2, 100, 200])
            sheet.append(['Station B', 3, 200, 600])
            sheet.append(['TOTAL', None, None, 800])
            workbook.save(path)

            result = parse_calculation(path, 'Offer')

        self.assertEqual(
            [(item.name, item.qty, item.unit_price, item.total_price)
             for item in result.items],
            [('Station A', 2, 100, 200), ('Station B', 3, 200, 600)],
        )


if __name__ == '__main__':
    unittest.main()
