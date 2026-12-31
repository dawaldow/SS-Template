"""Finding the Project Schedule sheet and exporting it. Nothing here contacts Smartsheet."""
import contextlib
import io
import tempfile
import unittest
from datetime import date
from pathlib import Path
from unittest import mock

from docx import Document
from fake_smartsheet import ARCHIVE, PLANS, PROJECT, SCHEDULE, FakeSmartsheet, item
from openpyxl import load_workbook

import ss_export


class FindSheets(unittest.TestCase):
    def find(self, contents):
        self.smartsheet = FakeSmartsheet(contents)
        with mock.patch.object(ss_export.requests, "get", self.smartsheet.get):
            return ss_export.find_sheets(str(PROJECT), "token")

    def test_on_a_later_page_in_a_folder(self):
        name, sheets, schedules = self.find({
            PROJECT: ([item(1, "RAID Log")], [item(PLANS, "Plans"), item(ARCHIVE, "Archive")]),
            PLANS: ([item(2, "Notes"), item(3, "Budget"), item(SCHEDULE, " project SCHEDULE ")], []),
            ARCHIVE: ([], []),
        })
        self.assertEqual(name, "Demo Project")
        self.assertEqual(schedules, {str(SCHEDULE): "Plans / project SCHEDULE"})
        self.assertEqual(sheets, {"1": "RAID Log", "2": "Plans / Notes", "3": "Plans / Budget"} | schedules)

    def test_only_addresses_smartsheet_still_has(self):
        self.find({PROJECT: ([item(SCHEDULE, "Project Schedule")], [item(PLANS, "Plans")]), PLANS: ([], [])})
        for address in self.smartsheet.addresses:
            self.assertRegex(address, r"^(workspaces/\d+/(metadata|children)|folders/\d+/children)$")

    def test_nothing_visible(self):
        with self.assertRaisesRegex(ValueError, "No sheets were found in workspace"):
            self.find({PROJECT: ([], [])})


class Export(unittest.TestCase):
    def test_makes_both_files(self):
        smartsheet = FakeSmartsheet({PROJECT: ([item(1, "RAID Log"), item(SCHEDULE, "Project Schedule")], [])})
        screen = io.StringIO()
        with tempfile.TemporaryDirectory() as folder, mock.patch.object(ss_export.requests, "get", smartsheet.get):
            with contextlib.redirect_stdout(screen):
                self.assertEqual(ss_export.run_batch([str(PROJECT)], "token", Path(folder)), 0)
            day = f"{date.today():%y%m%d}"
            workbook = load_workbook(Path(folder, f"Demo Project_project_data_{day}.xlsx"))
            self.assertIn("Tasks", workbook.sheetnames)
            workbook.close()
            text = "\n".join(p.text for p in Document(Path(folder, f"Demo Project_project_summary_{day}.docx")).paragraphs)
        self.assertIn("Demo Project", text)
        self.assertNotIn("not reliable", text + screen.getvalue())
        self.assertNotIn("SMARTSHEET_SHEET_ID", screen.getvalue())


if __name__ == "__main__":
    unittest.main()
