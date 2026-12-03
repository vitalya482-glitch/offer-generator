import unittest
from pathlib import Path
from tempfile import TemporaryDirectory
from types import SimpleNamespace
from unittest.mock import patch

from openpyxl import Workbook
from openpyxl.worksheet._read_only import ReadOnlyWorksheet

from gui.pages.stulz_currency_runtime import detect_stulz_currency
from gui.pages.stulz_page import StulzPage


class StulzLoadingTest(unittest.TestCase):
    def test_currency_uses_formatted_cells_without_random_access_on_stream(self):
        with TemporaryDirectory() as directory:
            path = Path(directory) / "Calc.xlsx"
            workbook = Workbook()
            sheet = workbook.active
            sheet.append(["TOTAL", 125])
            sheet["B1"].number_format = '#,##0.00 "USD"'
            workbook.save(path)
            with patch.object(ReadOnlyWorksheet, "_get_cell", side_effect=AssertionError):
                self.assertEqual(detect_stulz_currency(path, sheet.title), "USD")

    def test_outdated_project_result_and_error_leave_latest_selection_intact(self):
        jobs = []
        seen = []
        owner = SimpleNamespace(run_background=lambda *args: jobs.append(args))
        page = SimpleNamespace(owner=owner, _requests={})
        for _ in range(2):
            StulzPage._load_latest(page, "offer_scan", lambda: None, seen.append, seen.append)

        jobs[1][1]("current")
        jobs[0][1]("stale")
        jobs[0][2](OSError("disconnected"))
        self.assertEqual(seen, ["current"])
