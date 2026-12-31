"""Which sheet is exported: the question, SMARTSHEET_SHEET_ID and SMARTSHEET_ASSET_ID. Nothing here contacts Smartsheet."""
import contextlib
import csv
import io
import os
import tempfile
import unittest
from pathlib import Path
from unittest import mock

from docx import Document
from fake_smartsheet import ARCHIVE, OTHER_PROJECT, PLANS, PROJECT, SCHEDULE, FakeSmartsheet, item
from openpyxl import load_workbook

import ss_export

# Shown in this order: 1. Budget  2. Plans / Rollout  3. RAID Log
NO_SCHEDULE = {PROJECT: ([item(1, "RAID Log"), item(2, "Budget")], [item(PLANS, "Plans")]), PLANS: ([item(3, "Rollout")], [])}
WITH_SCHEDULE = {PROJECT: ([item(1, "RAID Log"), item(SCHEDULE, "Project Schedule")], [])}
TWO_SCHEDULES = {PROJECT: ([item(1, "RAID Log"), item(4, "Project Schedule")], [item(ARCHIVE, "Archive")]),
                 ARCHIVE: ([item(5, "Project Schedule")], [])}


class ExportCase(unittest.TestCase):
    def export(self, contents, answers=None, sheet_ids=(), asset_ids=(PROJECT,), **smartsheet):
        """Run an export. Without answers, nobody is there to ask."""
        self.smartsheet = FakeSmartsheet(contents, **smartsheet)
        screen = io.StringIO()
        with (
            tempfile.TemporaryDirectory() as folder,
            mock.patch.object(ss_export.requests, "get", self.smartsheet.get),
            mock.patch.object(ss_export, "can_ask", return_value=answers is not None),
            mock.patch("builtins.input", side_effect=answers or AssertionError("asked")) as self.question,
            contextlib.redirect_stdout(screen),
        ):
            self.code = ss_export.run_batch([str(n) for n in asset_ids], "token", Path(folder), [str(n) for n in sheet_ids])
            self.names = sorted({path.name.split("_project_")[0] for path in Path(folder).glob("*_project_*")})
            self.words = [p.text for path in Path(folder).glob("*.docx") for p in Document(path).paragraphs]
            self.cells = []
            for path in Path(folder).glob("*.xlsx"):
                workbook = load_workbook(path)
                self.cells += [cell.value for row in workbook["Summary"].iter_rows() for cell in row]
                workbook.close()
            self.errors = []
            for path in Path(folder).glob("export_errors_*.csv"):
                with path.open(encoding="utf-8-sig", newline="") as report:
                    self.errors += csv.DictReader(report)
        self.screen = screen.getvalue()


class AskWhichSheet(ExportCase):
    def test_pick_one(self):
        self.export(NO_SCHEDULE, answers=["4", "Budget", "0", "2"])
        self.assertIn("   1. Budget\n   2. Plans / Rollout\n   3. RAID Log\n", self.screen)
        self.assertEqual(self.screen.count("Please type a number from 1 to 3."), 3)
        self.assertEqual((self.code, self.names), (0, ["Demo Project - Rollout"]))
        self.assertIn("attempted=1, succeeded=1, failed=0", self.screen)
        self.assertIn("\nSMARTSHEET_SHEET_ID=3\n", self.screen)

    def test_pick_several(self):
        self.export(NO_SCHEDULE, answers=["3, 1,3"])
        self.assertEqual((self.code, self.names), (0, ["Demo Project - Budget", "Demo Project - RAID Log"]))
        self.assertIn("attempted=2, succeeded=2", self.screen)
        self.assertIn("\nSMARTSHEET_SHEET_ID=1,2\n", self.screen)

    def test_skip(self):
        for answers in ([""], [EOFError()]):
            self.export(NO_SCHEDULE, answers=answers)
            self.assertEqual((self.code, self.names), (1, []))
            self.assertIn("No sheet was chosen, so this project was skipped.", self.errors[0]["error_message"])
            self.assertNotIn("SMARTSHEET_SHEET_ID=", self.screen)

    def test_ask_for_all_projects_before_downloading(self):
        contents = NO_SCHEDULE | {OTHER_PROJECT: ([item(6, "Timeline")], [])}
        self.export(contents, answers=["1", "1"], asset_ids=(PROJECT, OTHER_PROJECT))
        self.assertEqual((self.code, self.names), (0, ["Demo Project - Budget", "Other Project - Timeline"]))
        self.assertEqual(self.smartsheet.addresses[-2:], ["sheets/2", "sheets/6"])
        self.assertIn("\nSMARTSHEET_SHEET_ID=2,6\n", self.screen)

    def test_nobody_to_ask(self):
        self.export(NO_SCHEDULE)
        self.assertEqual((self.code, self.names), (1, []))
        message = self.errors[0]["error_message"]
        self.assertIn("No sheet is named Project Schedule in workspace 'Demo Project'.", message)
        self.assertIn("set SMARTSHEET_SHEET_ID", message)
        self.assertIn("Sheets found: Budget (ID 2); Plans / Rollout (ID 3); RAID Log (ID 1)", message)

    def test_two_schedules(self):
        self.export(TWO_SCHEDULES, answers=["2"])
        self.assertIn("More than one sheet is named Project Schedule", self.screen)
        self.assertIn("   1. Archive / Project Schedule\n   2. Project Schedule\n", self.screen)
        self.assertNotIn("RAID Log", self.screen)
        self.assertEqual((self.code, self.names), (0, ["Demo Project"]))
        self.assertEqual(self.smartsheet.addresses[-1], "sheets/4")

    def test_same_name_twice_shows_the_ids(self):
        self.export({PROJECT: ([item(4, "Plan"), item(5, "Plan"), item(6, "Notes")], [])}, answers=["3"])
        self.assertIn("   1. Notes\n   2. Plan (ID 4)\n   3. Plan (ID 5)\n", self.screen)


class SheetIdSetting(ExportCase):
    def test_answers_the_question(self):
        self.export(NO_SCHEDULE, sheet_ids=(3, 777))
        self.assertEqual((self.code, self.names), (0, ["Demo Project - Rollout"]))
        self.assertNotIn("SMARTSHEET_SHEET_ID=", self.screen)
        self.export(TWO_SCHEDULES, sheet_ids=(5,))
        self.assertEqual((self.code, self.names, self.smartsheet.addresses[-1]), (0, ["Demo Project"], "sheets/5"))

    def test_asset_id_comes_first(self):
        self.export(WITH_SCHEDULE, sheet_ids=(1,))
        self.assertEqual((self.code, self.names), (0, ["Demo Project"]))
        self.assertEqual(self.smartsheet.addresses[-1], f"sheets/{SCHEDULE}")

    def test_from_another_project(self):
        self.export(NO_SCHEDULE, sheet_ids=(777,), answers=["1"])
        self.assertIn("SMARTSHEET_SHEET_ID has no sheet from this project.", self.screen)
        self.assertEqual((self.code, self.names), (0, ["Demo Project - Budget"]))
        self.assertIn("\nSMARTSHEET_SHEET_ID=777,2\n", self.screen)

    def test_without_asset_id(self):
        contents = {PROJECT: ([item(2, "Budget"), item(SCHEDULE, "Project Schedule")], [])}
        self.export(contents, asset_ids=(), sheet_ids=(2, SCHEDULE, 8), loose_sheets=[item(8, "Timeline")])
        self.assertEqual(self.names, ["Demo Project", "Demo Project - Budget", "Timeline"])
        self.assertEqual((self.code, self.smartsheet.addresses), (0, ["sheets/2", f"sheets/{SCHEDULE}", "sheets/8"]))

    def test_one_of_two_cannot_be_opened(self):
        self.export(NO_SCHEDULE, asset_ids=(), sheet_ids=(2, 777))
        self.assertEqual((self.code, self.names), (1, ["Demo Project - Budget"]))
        self.assertIn("attempted=2, succeeded=1, failed=1", self.screen)
        self.assertEqual(self.errors[0]["sheet_id"], "777")


class Columns(ExportCase):
    def test_without_task_names_there_is_nothing_to_export(self):
        self.export(NO_SCHEDULE, answers=["1"], columns=("Activity", "Finish"))
        self.assertEqual((self.code, self.names), (1, []))
        self.assertIn("'Demo Project - Budget' has no column named Task Name", self.errors[0]["error_message"])
        self.assertIn("Its columns: Activity, Finish", self.errors[0]["error_message"])
        self.assertNotIn("SMARTSHEET_SHEET_ID=", self.screen)
        self.export(NO_SCHEDULE, answers=["1, 2"], columns=("Activity", "Finish"))
        self.assertIn("attempted=2, succeeded=0, failed=2", self.screen)

    def test_missing_columns_are_named_in_the_results_and_both_files(self):
        self.export(NO_SCHEDULE, sheet_ids=(2,), columns=("Task Name", "Finish", "% Complete", "% Expected", "At Risk", "Is Parent Row", "Is Phase Row"))
        note = "Note: this sheet has no column named End Date, Assigned To. Counts that depend on these columns are not reliable."
        self.assertEqual(self.code, 0)
        self.assertIn(note, self.screen)
        self.assertIn(note, self.words)
        self.assertIn(note, self.cells)


class ReadSettings(unittest.TestCase):
    def start(self, settings):
        """Start the program with this .env file. Returns what it would export, or None if it stops first."""
        self.export = mock.Mock(return_value=0)
        screen = io.StringIO()
        others = {name: value for name, value in os.environ.items() if not name.startswith("SMARTSHEET")}
        with (
            tempfile.TemporaryDirectory() as folder,
            mock.patch.dict(os.environ, others, clear=True),
            mock.patch.object(ss_export, "ENV_FILE", Path(folder, ".env")),
            mock.patch.object(ss_export, "OUTPUT_FOLDER", Path(folder, "output")),
            mock.patch.object(ss_export, "run_batch", self.export),
            contextlib.redirect_stdout(screen),
        ):
            Path(folder, ".env").write_text(settings, encoding="utf-8")
            self.code = ss_export.main()
        self.screen = screen.getvalue()
        if not self.export.called:
            return None
        asset_ids, _, _, sheet_ids = self.export.call_args.args
        return asset_ids, sheet_ids

    def test_one_of_them_is_enough(self):
        self.assertEqual(self.start("SMARTSHEET_TOKEN=x\nSMARTSHEET_ASSET_ID=11, 22\n"), (["11", "22"], []))
        self.assertNotIn("SMARTSHEET_SHEET_ID", self.screen)
        self.assertEqual(self.start("SMARTSHEET_TOKEN=x\nSMARTSHEET_ASSET_ID=\nSMARTSHEET_SHEET_ID=33\n"), ([], ["33"]))
        self.assertNotIn("SMARTSHEET_ASSET_ID", self.screen)

    def test_both(self):
        self.assertEqual(self.start("SMARTSHEET_TOKEN=x\nSMARTSHEET_ASSET_ID=11\nSMARTSHEET_SHEET_ID=33,44\n"), (["11"], ["33", "44"]))
        self.assertIn("SMARTSHEET_ASSET_ID comes first", self.screen)

    def test_neither(self):
        example = Path(ss_export.__file__).with_name(".env.example").read_text(encoding="utf-8")
        for settings in ("SMARTSHEET_TOKEN=x\n", "SMARTSHEET_TOKEN=x\nSMARTSHEET_ASSET_ID= \nSMARTSHEET_SHEET_ID=\n", example):
            self.assertIsNone(self.start(settings))
            self.assertEqual(self.code, 1)
            self.assertIn("Neither SMARTSHEET_ASSET_ID nor SMARTSHEET_SHEET_ID is configured.", self.screen)

    def test_example_text_left_in_the_asset_id(self):
        example = Path(ss_export.__file__).with_name(".env.example").read_text(encoding="utf-8")
        self.assertEqual(self.start(example.replace("SMARTSHEET_SHEET_ID=", "SMARTSHEET_SHEET_ID=33")), ([], ["33"]))

    def test_mistakes(self):
        self.assertEqual(self.start("SMARTSHEET_TOKEN=x\nSMARTSHEET_ASSET_ID=11\nSMARTSHEET_SHEET_ID=my sheet\n"), (["11"], []))
        self.assertIn("SMARTSHEET_SHEET_ID is not used: SMARTSHEET_SHEET_ID entry 1 must be a non-empty numeric ID.", self.screen)
        self.assertIsNone(self.start("SMARTSHEET_TOKEN=x\nSMARTSHEET_ASSET_ID=11,\nSMARTSHEET_SHEET_ID=33\n"))
        self.assertIn("SMARTSHEET_ASSET_ID entry 2 must be a non-empty numeric ID.", self.screen)


if __name__ == "__main__":
    unittest.main()
