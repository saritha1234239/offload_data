"""Write the tracker's region sheets through Excel, so team-built sheets survive.

openpyxl (used to read the workbook and work out its new contents) cannot keep
newer Excel features: dynamic-array formulas (FILTER, UNIQUE, spill ranges),
"x14" data validations such as a dropdown that lists another sheet, slicers,
charts and pivot tables. When the workbook has any of these, the refresh
writes its region sheets through a private, hidden Excel instance working on a
copy outside OneDrive, and Excel keeps everything else exactly as it was.
"""
import datetime
import re
import shutil
import tempfile
import zipfile
from decimal import Decimal
from io import BytesIO
from pathlib import Path

EXCEL_EPOCH = datetime.datetime(1899, 12, 30)
XL_CALCULATION_MANUAL = -4135
XL_CALCULATION_AUTOMATIC = -4105
WRITE_CHUNK_ROWS = 500
FRAGILE_PARTS = ("xl/metadata.xml", "xl/charts/", "xl/pivotTables/", "xl/pivotCache/",
                 "xl/slicers/", "xl/slicerCaches/", "xl/timelines/", "xl/drawings/", "xl/tables/")
FRAGILE_SHEET_MARKERS = ("<extLst", ' cm="')


class ExcelWriterError(Exception):
    pass


def fragile_features(data):
    """Names of workbook parts that openpyxl would drop or damage on save."""
    found = []
    with zipfile.ZipFile(BytesIO(data)) as archive:
        names = archive.namelist()
        for prefix in FRAGILE_PARTS:
            if any(name.startswith(prefix) for name in names):
                found.append(prefix.rstrip("/").split("/")[-1])
        for name in names:
            if re.fullmatch(r"xl/worksheets/sheet\d+\.xml", name):
                xml = archive.read(name).decode("utf-8", "ignore")
                if any(marker in xml for marker in FRAGILE_SHEET_MARKERS):
                    found.append("extended sheet features")
                    break
    return found


def excel_available():
    try:
        import win32com.client  # noqa: F401
    except ImportError:
        return False
    return True


def _excel_value(value):
    """Python value -> what Excel stores (dates and times as serial numbers)."""
    if isinstance(value, datetime.datetime):
        return (value - EXCEL_EPOCH).total_seconds() / 86400
    if isinstance(value, datetime.date):
        return float((value - EXCEL_EPOCH.date()).days)
    if isinstance(value, datetime.time):
        return (value.hour * 3600 + value.minute * 60 + value.second) / 86400
    if isinstance(value, bool) or isinstance(value, (int, float)):
        return value
    if isinstance(value, Decimal):  # from MySQL; Excel silently drops array writes containing it
        return float(value)
    return value  # str, formula string or None


def _runs(columns):
    """Split sorted column numbers into contiguous (first, last) runs."""
    runs = []
    for column in sorted(columns):
        if runs and column == runs[-1][1] + 1:
            runs[-1][1] = column
        else:
            runs.append([column, column])
    return [tuple(run) for run in runs]


def sheet_plan(sheet, owned_columns, first_row, date_columns, manual_columns, data_rows, loose_rows,
               clear_to=0):
    """What to write into one region sheet, taken from the sheet openpyxl prepared.

    owned_columns: columns the refresh owns (hidden B:C and the tracker columns).
    data_rows: number of LCCS rows; loose_rows: typed rows kept below them.
    clear_to: last row that held data before the refresh, so rows left over are emptied.
    """
    last_row = max(first_row + data_rows + loose_rows - 1, clear_to, first_row)
    text_columns = []
    cell_formats = {}
    blocks = []
    for first, last in _runs(owned_columns):
        rows = []
        for row in range(first_row, last_row + 1):
            rows.append(tuple(_excel_value(sheet.cell(row, column).value) for column in range(first, last + 1)))
        blocks.append((first, last, rows))
    for column in owned_columns:
        values = [sheet.cell(row, column).value for row in range(first_row, last_row + 1)]
        present = [v for v in values if v not in (None, "")]
        if present and all(isinstance(v, str) and not v.startswith("=") for v in present):
            text_columns.append(column)  # stored as text, e.g. LCCS_ID, "07:15:00"
        elif column not in date_columns:
            for offset, value in enumerate(values):
                if value in (None, "") or isinstance(value, str):
                    continue
                fmt = sheet.cell(first_row + offset, column).number_format
                if isinstance(value, datetime.time) and fmt == "General":
                    fmt = "h:mm"
                if fmt != "General":
                    cell_formats[(first_row + offset, column)] = fmt
    return {
        "name": sheet.title,
        "first_row": first_row,
        "last_row": last_row,
        "blocks": blocks,
        "text_columns": sorted(text_columns),
        "date_columns": sorted(c for c in date_columns if c in owned_columns),
        "cell_formats": cell_formats,
        "manual_columns": sorted(c for c in manual_columns if c in owned_columns),
        "lccs_columns": sorted(c for c in owned_columns if c not in manual_columns),
        "data_rows": data_rows,
        "loose_rows": loose_rows,
    }


def _column_letter(number):
    letter = ""
    while number:
        number, remainder = divmod(number - 1, 26)
        letter = chr(65 + remainder) + letter
    return letter


def _range(sheet, first_row, first_column, last_row, last_column):
    return sheet.Range(f"{_column_letter(first_column)}{first_row}:{_column_letter(last_column)}{last_row}")


def _protection_options(sheet):
    protection = sheet.Protection
    return {
        "DrawingObjects": bool(sheet.ProtectDrawingObjects),
        "Contents": True,
        "Scenarios": bool(sheet.ProtectScenarios),
        "AllowFormattingCells": bool(protection.AllowFormattingCells),
        "AllowFormattingColumns": bool(protection.AllowFormattingColumns),
        "AllowFormattingRows": bool(protection.AllowFormattingRows),
        "AllowInsertingColumns": bool(protection.AllowInsertingColumns),
        "AllowInsertingRows": bool(protection.AllowInsertingRows),
        "AllowInsertingHyperlinks": bool(protection.AllowInsertingHyperlinks),
        "AllowDeletingColumns": bool(protection.AllowDeletingColumns),
        "AllowDeletingRows": bool(protection.AllowDeletingRows),
        "AllowSorting": bool(protection.AllowSorting),
        "AllowFiltering": bool(protection.AllowFiltering),
        "AllowUsingPivotTables": bool(protection.AllowUsingPivotTables),
    }


def _saved_filters(sheet):
    """The sheet's active filter criteria, so they can be put back after writing."""
    if not sheet.AutoFilterMode:
        return []
    saved = []
    filters = sheet.AutoFilter.Filters
    for field in range(1, filters.Count + 1):
        item = filters(field)
        if not item.On:
            continue
        entry = {"Field": field, "Operator": item.Operator}
        try:
            entry["Criteria1"] = item.Criteria1
        except Exception:
            pass
        try:
            entry["Criteria2"] = item.Criteria2
        except Exception:
            pass
        saved.append(entry)
    return saved


def _restore_filters(sheet, saved):
    """Re-apply saved filters; one that no longer applies (e.g. old text dates) is skipped."""
    if not saved or not sheet.AutoFilterMode:
        return
    target = sheet.AutoFilter.Range
    for entry in saved:
        try:
            target.AutoFilter(**entry)
        except Exception:
            pass


def _write_sheet(sheet, plan):
    first_row, last_row = plan["first_row"], plan["last_row"]
    # On a filtered sheet Excel writes arrays only into visible cells, so show every row first.
    filters = _saved_filters(sheet)
    if sheet.FilterMode:
        sheet.ShowAllData()
    _write_cells(sheet, plan)
    _restore_filters(sheet, filters)


def _write_cells(sheet, plan):
    first_row, last_row = plan["first_row"], plan["last_row"]
    for column in plan["text_columns"]:
        _range(sheet, first_row, column, last_row, column).NumberFormat = "@"
    for column in plan["date_columns"]:
        _range(sheet, first_row, column, last_row, column).NumberFormat = "dd-mm-yyyy"
    # Excel silently ignores very large array writes, so write in slices.
    for first, last, rows in plan["blocks"]:
        for start in range(0, len(rows), WRITE_CHUNK_ROWS):
            chunk = rows[start:start + WRITE_CHUNK_ROWS]
            _range(sheet, first_row + start, first, first_row + start + len(chunk) - 1, last).Formula = chunk
    # Text that Excel still converted (e.g. "07:15" in a mixed column) is entered as typed text.
    text_set = set(plan["text_columns"])
    for first, last, rows in plan["blocks"]:
        written = _range(sheet, first_row, first, last_row, last).Value2
        for r, (wanted_row, got_row) in enumerate(zip(rows, written)):
            for c, (wanted, got) in enumerate(zip(wanted_row, got_row)):
                column = first + c
                if (isinstance(wanted, str) and wanted and not wanted.startswith("=")
                        and column not in text_set and not isinstance(got, str)):
                    sheet.Cells(first_row + r, column).Value2 = "'" + wanted
    for (row, column), fmt in plan["cell_formats"].items():
        sheet.Cells(row, column).NumberFormat = fmt
    data_end = first_row + plan["data_rows"] - 1
    if plan["data_rows"]:
        for first, last in _runs(plan["lccs_columns"]):
            _range(sheet, first_row, first, data_end, last).Locked = True
        for first, last in _runs(plan["manual_columns"]):
            _range(sheet, first_row, first, data_end, last).Locked = False
    if plan["loose_rows"]:
        for first, last in _runs(plan["lccs_columns"] + plan["manual_columns"]):
            _range(sheet, data_end + 1, first, data_end + plan["loose_rows"], last).Locked = False


def write_with_excel(original_bytes, plans, password=None, work_directory=None):
    """Apply the sheet plans to a copy of the workbook in a private Excel; return the new bytes."""
    import pythoncom
    import win32com.client
    import win32process

    work_directory = Path(work_directory or tempfile.gettempdir())
    work_directory.mkdir(parents=True, exist_ok=True)
    folder = Path(tempfile.mkdtemp(prefix="tracker-excel-", dir=work_directory))
    path = folder / "tracker.xlsx"
    path.write_bytes(original_bytes)
    pythoncom.CoInitialize()
    excel = None
    pid = None
    try:
        excel = win32com.client.DispatchEx("Excel.Application")  # never the user's own Excel
        try:
            pid = win32process.GetWindowThreadProcessId(excel.Hwnd)[1]
        except Exception:
            pid = None
        excel.Visible = False
        excel.DisplayAlerts = False
        excel.ScreenUpdating = False
        excel.EnableEvents = False
        excel.AskToUpdateLinks = False
        workbook = excel.Workbooks.Open(str(path), UpdateLinks=0, ReadOnly=False,
                                        IgnoreReadOnlyRecommended=True, AddToMru=False)
        try:
            excel.Calculation = XL_CALCULATION_MANUAL
            for plan in plans:
                sheet = workbook.Worksheets(plan["name"])
                protected = bool(sheet.ProtectContents)
                options = _protection_options(sheet) if protected else None
                if protected:
                    sheet.Unprotect(password or "")
                _write_sheet(sheet, plan)
                if protected:
                    sheet.Protect(password or "", **options)
            excel.Calculation = XL_CALCULATION_AUTOMATIC
            excel.CalculateFull()
            workbook.Save()
        finally:
            workbook.Close(SaveChanges=False)
        return path.read_bytes()
    except Exception as exc:
        raise ExcelWriterError(f"Excel could not write the tracker: {exc}") from exc
    finally:
        if excel is not None:
            try:
                excel.Quit()
            except Exception:
                pass
            excel = None
        pythoncom.CoUninitialize()
        if pid:
            _stop_if_running(pid)
        shutil.rmtree(folder, ignore_errors=True)


def _stop_if_running(pid):
    """End the hidden Excel this module started if Quit left it behind (never the user's)."""
    import pywintypes
    import win32api
    import win32con
    import win32event

    try:
        handle = win32api.OpenProcess(win32con.SYNCHRONIZE | win32con.PROCESS_TERMINATE, False, pid)
    except pywintypes.error:
        return  # already gone
    try:
        if win32event.WaitForSingleObject(handle, 10_000) == win32event.WAIT_TIMEOUT:
            win32api.TerminateProcess(handle, 1)
    finally:
        win32api.CloseHandle(handle)
