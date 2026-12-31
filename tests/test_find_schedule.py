"""Finding the Project Schedule sheet and exporting it. Nothing here contacts Smartsheet."""
import contextlib
import io
import re
import tempfile
import unittest
from datetime import date
from pathlib import Path
from unittest import mock

import requests
from docx import Document
from openpyxl import load_workbook

import ss_export

PROJECT, PLANS, ARCHIVE, SCHEDULE = 1000, 2000, 3000, 9000


def item(item_id, name):
    return {"id": item_id, "name": name}


class FakeSmartsheet:
    """Answers like Smartsheet does since June 2026: contents come from /children, two at a time."""

    def __init__(self, contents):
        self.contents = contents  # {workspace or folder ID: ([sheets], [folders])}
        self.addresses = []

    def get(self, url, headers=None, params=None, timeout=None, verify=None):
        address = url.split("/2.0/")[1].split("?")[0]
        self.addresses.append(address)
        response = requests.Response()
        response.url, response.status_code = url, 200
        kind, item_id, *part = address.split("/")
        if kind == "sheets":
            answer = {
                "columns": [item(1, "x") | {"title": "Task Name"}, item(2, "x") | {"title": "End Date"}],
                "rows": [{"id": 5, "cells": [{"columnId": 1, "value": "Kick-off"}, {"columnId": 2, "value": "2027-01-04"}]}],
            }
        elif int(item_id) not in self.contents or not part:  # no such project, or an address Smartsheet removed
            response.status_code, response.reason, answer = 404, "Not Found", {}
        elif part == ["metadata"]:
            answer = item(int(item_id), "Demo Project")
        else:
            entries = self.contents[int(item_id)][params["childrenResourceTypes"] == "folders"]
            start = int(params.get("lastKey", 0))
            answer = {"data": entries[start:start + 2]}
            if start + 2 < len(entries):
                answer["lastKey"] = str(start + 2)
        response.json = lambda: answer
        return response


class FindSchedule(unittest.TestCase):
    def find(self, contents):
        self.smartsheet = FakeSmartsheet(contents)
        with mock.patch.object(ss_export.requests, "get", self.smartsheet.get):
            return ss_export.download_project(str(PROJECT), "token")

    def problem(self, contents):
        with self.assertRaises(ValueError) as caught:
            self.find(contents)
        return str(caught.exception)

    def test_on_a_later_page_in_a_folder(self):
        sheet_id, name, _ = self.find({
            PROJECT: ([item(1, "RAID Log")], [item(PLANS, "Plans"), item(ARCHIVE, "Archive")]),
            PLANS: ([item(2, "Notes"), item(3, "Budget"), item(SCHEDULE, " project SCHEDULE ")], []),
            ARCHIVE: ([], []),
        })
        self.assertEqual((sheet_id, name), (str(SCHEDULE), "Demo Project"))

    def test_only_addresses_smartsheet_still_has(self):
        self.find({PROJECT: ([item(SCHEDULE, "Project Schedule")], [item(PLANS, "Plans")]), PLANS: ([], [])})
        for address in self.smartsheet.addresses:
            self.assertRegex(address, r"^(workspaces/\d+/(metadata|children)|folders/\d+/children|sheets/\d+)$")

    def test_other_name_lists_what_was_found(self):
        text = self.problem({PROJECT: ([item(1, "RAID Log")], [item(PLANS, "Plans")]), PLANS: ([item(2, "Demo Schedule")], [])})
        self.assertIn("No sheet is named Project Schedule in workspace 'Demo Project'", text)
        self.assertIn("Sheets found: Plans / Demo Schedule; RAID Log", text)

    def test_two_schedules(self):
        text = self.problem({PROJECT: ([item(1, "Project Schedule")], [item(ARCHIVE, "Archive")]), ARCHIVE: ([item(2, "Project Schedule")], [])})
        self.assertIn("More than one sheet is named Project Schedule", text)
        self.assertIn("Archive / Project Schedule; Project Schedule", text)

    def test_nothing_visible(self):
        self.assertIn("No sheets were found in workspace", self.problem({PROJECT: ([], [])}))


class Export(unittest.TestCase):
    def test_makes_both_files(self):
        smartsheet = FakeSmartsheet({PROJECT: ([item(SCHEDULE, "Project Schedule")], [])})
        with tempfile.TemporaryDirectory() as folder, mock.patch.object(ss_export.requests, "get", smartsheet.get):
            with contextlib.redirect_stdout(io.StringIO()):
                self.assertEqual(ss_export.run_batch([str(PROJECT)], "token", Path(folder)), 0)
            day = f"{date.today():%y%m%d}"
            workbook = load_workbook(Path(folder, f"Demo Project_project_data_{day}.xlsx"))
            self.assertIn("Tasks", workbook.sheetnames)
            workbook.close()
            text = "\n".join(p.text for p in Document(Path(folder, f"Demo Project_project_summary_{day}.docx")).paragraphs)
            self.assertTrue(re.search("Demo Project", text))


if __name__ == "__main__":
    unittest.main()
