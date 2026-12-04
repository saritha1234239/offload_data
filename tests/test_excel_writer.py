import datetime
import io
import unittest
import zipfile
from decimal import Decimal

import openpyxl

from excel_writer import _excel_value, _runs, fragile_features, sheet_plan
from lccs_tracker_job import _header_key
from workbook_sync import _tracker_header_key


def workbook_bytes(extra_parts=None, sheet_xml_suffix=""):
    buffer = io.BytesIO()
    openpyxl.Workbook().save(buffer)
    if not extra_parts and not sheet_xml_suffix:
        return buffer.getvalue()
    source = zipfile.ZipFile(io.BytesIO(buffer.getvalue()))
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w") as target:
        for name in source.namelist():
            data = source.read(name)
            if name == "xl/worksheets/sheet1.xml" and sheet_xml_suffix:
                data = data.replace(b"</worksheet>", sheet_xml_suffix.encode() + b"</worksheet>")
            target.writestr(name, data)
        for name in extra_parts or ():
            target.writestr(name, "<x/>")
    return out.getvalue()


class FragileFeatureTests(unittest.TestCase):
    def test_plain_workbook_has_none(self):
        self.assertEqual(fragile_features(workbook_bytes()), [])

    def test_dynamic_arrays_charts_and_x14_validation_are_detected(self):
        self.assertIn("metadata.xml", fragile_features(workbook_bytes(["xl/metadata.xml"])))
        self.assertIn("charts", fragile_features(workbook_bytes(["xl/charts/chart1.xml"])))
        self.assertIn("extended sheet features", fragile_features(workbook_bytes(sheet_xml_suffix="<extLst/>")))


class ValueTests(unittest.TestCase):
    def test_dates_times_and_decimals_become_excel_numbers(self):
        self.assertEqual(_excel_value(datetime.date(2026, 12, 4)), 46360.0)
        self.assertEqual(_excel_value(datetime.datetime(2026, 12, 4, 12, 0)), 46360.5)
        self.assertEqual(_excel_value(datetime.time(6, 0)), 0.25)
        self.assertEqual(_excel_value(Decimal("35.5")), 35.5)
        self.assertEqual(_excel_value("07:15:00"), "07:15:00")
        self.assertIsNone(_excel_value(None))

    def test_runs_group_contiguous_columns(self):
        self.assertEqual(_runs([2, 3, 4, 7, 8, 10]), [(2, 4), (7, 8), (10, 10)])


class SheetPlanTests(unittest.TestCase):
    def test_plan_marks_text_and_date_columns_and_covers_old_rows(self):
        sheet = openpyxl.Workbook().active
        sheet.title = "North"
        sheet["B2"], sheet["C2"], sheet["D2"], sheet["E2"] = "North", "2615935", datetime.date(2026, 12, 4), 3
        sheet["F2"] = datetime.time(7, 15)
        sheet["F2"].number_format = "h:mm"
        plan = sheet_plan(sheet, [2, 3, 4, 5, 6], 2, date_columns=[4], manual_columns=[5, 6],
                          data_rows=1, loose_rows=0, clear_to=5)
        self.assertEqual((plan["first_row"], plan["last_row"]), (2, 5))  # rows 3-5 are emptied
        self.assertEqual(plan["text_columns"], [2, 3])  # LCCS_ID stays text, not a number
        self.assertEqual(plan["date_columns"], [4])
        self.assertEqual(plan["cell_formats"], {(2, 6): "h:mm"})
        first, last, rows = plan["blocks"][0]
        self.assertEqual((first, last, len(rows)), (2, 6, 4))
        self.assertEqual(rows[0][:4], ("North", "2615935", 46360.0, 3))
        self.assertEqual(rows[3], (None,) * 5)
        self.assertEqual((plan["lccs_columns"], plan["manual_columns"]), ([2, 3, 4], [5, 6]))


class RenamedHeaderTests(unittest.TestCase):
    def test_estimated_impact_cons_is_read_as_impacted_cons(self):
        self.assertEqual(_header_key("Estimated Impact Cons"), _header_key("Impacted cons"))
        self.assertEqual(_tracker_header_key("Estimated Impact Cons"), _tracker_header_key("Impacted cons"))


if __name__ == "__main__":
    unittest.main()
