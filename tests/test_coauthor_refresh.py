import json
import os
import tempfile
import time
import unittest
from decimal import Decimal
from pathlib import Path
from unittest.mock import patch

from coauthor_refresh import excel_value, iso_to_serial, same_value, serial_to_iso, text_id
import lccs_tracker_job as job
from lccs_tracker import TRACKER_COLUMNS
import sync_workbook_to_dashboard as local_sync


class ValueComparisonTests(unittest.TestCase):
    def test_dates_compare_with_excel_serials(self):
        self.assertEqual(iso_to_serial("2026-12-04"), 46360.0)
        self.assertEqual(serial_to_iso(46360.0), "2026-12-04")
        self.assertTrue(same_value(46360.0, "2026-12-04", is_date=True))
        self.assertFalse(same_value(46359.0, "2026-12-04", is_date=True))

    def test_numbers_text_and_blanks(self):
        self.assertTrue(same_value(2595405.0, "2595405"))     # LCCS_ID stored as a number
        self.assertTrue(same_value("2595405", "2595405"))
        self.assertTrue(same_value(35.5, Decimal("35.5")))    # CD weight from MySQL
        self.assertTrue(same_value("07:15:00", "07:15:00"))
        self.assertFalse(same_value(0.302083, "07:15:00"))    # Excel turned it into a time: rewrite
        self.assertTrue(same_value(None, ""))
        self.assertFalse(same_value("6E 353", "XX 999"))
        self.assertFalse(same_value(None, "6E 353"))

    def test_text_that_excel_would_convert_is_written_as_text(self):
        self.assertEqual(excel_value("2595405"), ("2595405", "@"))
        self.assertEqual(excel_value("07:15:00"), ("07:15:00", "@"))
        self.assertEqual(excel_value("-"), ("-", "@"))
        self.assertEqual(excel_value("6E 353"), ("6E 353", "@"))  # harmless: stays text
        self.assertEqual(excel_value("POBC"), ("POBC", None))
        self.assertEqual(excel_value("2026-12-04", is_date=True), (46360.0, "dd-mm-yyyy"))
        self.assertEqual(excel_value('=IF(C5="","",1)'), ('=IF(C5="","",1)', None))
        self.assertEqual(excel_value(Decimal("35.5")), (35.5, None))
        self.assertEqual(excel_value(None), (None, None))

    def test_ids_read_back_as_text(self):
        self.assertEqual(text_id(2595405.0), "2595405")
        self.assertEqual(text_id(" 2595405 "), "2595405")
        self.assertEqual(text_id(None), "")


class GridLayoutTests(unittest.TestCase):
    def test_headers_are_found_by_name_including_the_renamed_column(self):
        headers = [None, "Sheet_Region", "LCCS_ID"] + [
            "Estimated Impact Cons" if name == "Impacted cons" else name for name in TRACKER_COLUMNS]
        header_row, columns = job.grid_layout({1: ("t",), 2: tuple(headers)})
        self.assertEqual(header_row, 2)
        self.assertEqual(columns[0], 4)  # Departure_Date in D
        self.assertEqual(columns[TRACKER_COLUMNS.index("Impacted cons")], 4 + TRACKER_COLUMNS.index("Impacted cons"))

    def test_missing_headers_are_reported(self):
        with self.assertRaises(job.TrackerJobError):
            job.grid_layout({1: ("a", "b", "c")})


class WriteModeTests(unittest.TestCase):
    def test_write_mode_is_saved_next_to_the_workbook_path(self):
        with tempfile.TemporaryDirectory() as directory:
            config = Path(directory) / "lccs-tracker.json"
            config.write_text(json.dumps({"workbookPath": "C:/tracker.xlsx"}), encoding="utf-8")
            with patch.object(job, "JOB_CONFIG_PATH", config), patch.object(job, "CONFIG_DIRECTORY", Path(directory)):
                self.assertEqual(job.saved_write_mode(), "local")
                job.set_write_mode("coauthor")
                self.assertEqual(job.saved_write_mode(), "coauthor")
                self.assertEqual(json.loads(config.read_text())["workbookPath"], "C:/tracker.xlsx")
                with self.assertRaises(job.TrackerJobError):
                    job.set_write_mode("cloud")


class DashboardSourceTests(unittest.TestCase):
    def test_dashboard_uploads_the_newer_of_onedrive_copy_and_snapshot(self):
        with tempfile.TemporaryDirectory() as directory:
            workbook = Path(directory) / "tracker.xlsx"
            snapshot = Path(directory) / "tracker-latest.xlsx"
            workbook.write_bytes(b"a")
            self.assertEqual(local_sync.newest_workbook(workbook, snapshot), workbook)  # no snapshot yet
            snapshot.write_bytes(b"b")
            now = time.time()
            os.utime(workbook, (now - 60, now - 60))
            self.assertEqual(local_sync.newest_workbook(workbook, snapshot), snapshot)
            os.utime(workbook, (now + 60, now + 60))  # OneDrive brought down a newer online version
            self.assertEqual(local_sync.newest_workbook(workbook, snapshot), workbook)


if __name__ == "__main__":
    unittest.main()
