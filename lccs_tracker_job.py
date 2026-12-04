"""Refresh the LH Performance Tracker workbook from the LCCS database.

LCCS columns are refreshed on every run. Columns the team fills in (offload
details, NDC remarks, LH pickup, Status) are read back from the workbook first
and preserved. The tracker keeps every MAWB departing on or after
TRACKER_START_DATE (16 Nov 2026); each run re-reads that date to today.
"""
import argparse
import io
import json
import os
import re
import subprocess
import sys
import time
import warnings
from datetime import date, datetime, timedelta
from pathlib import Path

import openpyxl
from openpyxl.styles import Protection
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

from env_file import env_value
from excel_writer import ExcelWriterError, excel_available, fragile_features, sheet_plan, write_with_excel

from lccs_connection import CONFIG_DIRECTORY, LccsConfigError, connect
from lccs_tracker import (
    DEST_REGION_INDEX,
    LCCS_TRACKER_QUERY,
    NDC_REMARK_OPTIONS,
    TESTING_CLIENT_CODE,
    TRACKER_COLUMNS,
    TrackerDataError,
    map_lccs_rows,
)


DEFAULT_WORKBOOK = Path(__file__).resolve().parent / "LH Performance Tracker.xlsx"
JOB_CONFIG_PATH = CONFIG_DIRECTORY / "lccs-tracker.json"
LOG_PATH = CONFIG_DIRECTORY / "lccs-tracker.log"
TASK_NAME = "LHPerformanceTrackerRefresh"
SHEET_NAME = "LH Performance Tracker"  # original single-sheet layout; migrated to region sheets
REGION_SHEETS = ("North", "West", "East", "South")
UNASSIGNED_SHEET = "Unassigned"  # only created if LCCS returns a hub outside the four regions
TRACKER_SHEETS = (SHEET_NAME,) + REGION_SHEETS + (UNASSIGNED_SHEET,)
HEADER_ROW = 4
FIRST_DATA_ROW = 5
FIRST_COLUMN = 4  # D
ID_COLUMN = 3  # C, hidden
ID_HEADER = "LCCS_ID"
REGION_COLUMN = 2  # B, hidden
REGION_HEADER = "Sheet_Region"  # destination hub's zone; picks the region sheet
MIN_DROPDOWN_ROWS = 5000
TRACKER_START_DATE = date(2026, 11, 16)  # first departure date the tracker holds
SHEET_PASSWORD_ENV = "TRACKER_SHEET_PASSWORD"  # optional, in .env
STATUS_OPTIONS = ("Ontime", "Delayed")
STATUS_FORMULA = '"' + ",".join(STATUS_OPTIONS) + '"'
# Date columns are stored as real Excel dates shown day-month-year; inside the job
# they stay ISO text (YYYY-MM-DD) so comparing and sorting are unchanged.
DATE_INDEXES = frozenset(TRACKER_COLUMNS.index(name) for name in ("Departure_Date", "LH_Pickup_date"))
DATE_NUMBER_FORMAT = "dd-mm-yyyy"
ISO_DATE = re.compile(r"\d{4}-\d{2}-\d{2}")


def _iso_date(value):
    """A date read from the sheet as ISO text; other values unchanged."""
    if isinstance(value, datetime):
        return value.date().isoformat()
    if isinstance(value, date):
        return value.isoformat()
    return value


def _write_value(sheet, row, column, index, value):
    cell = sheet.cell(row, column)
    if value in ("", None):
        cell.value = None
        return
    if index in DATE_INDEXES and isinstance(value, str) and ISO_DATE.fullmatch(value.strip()):
        cell.value = date.fromisoformat(value.strip())
        cell.number_format = DATE_NUMBER_FORMAT
        return
    cell.value = _formula_for_row(value, row)

# Tracker column index (0-based within D:AA) -> manual key understood by map_lccs_row.
# ETA (XAWSARVTIME), Total Cons (docket count) and LH pickup date/time (latest
# linehaul pickup scan) come from LCCS on every refresh.
MANUAL_COLUMNS = {
    15: "offloaded_bags",
    16: "impacted_cons",
    17: "next_flight",
    18: "revised_etd",
    19: "revised_eta",
    20: "ndc_remarks",
    23: "status",
}


class TrackerJobError(RuntimeError):
    pass


class WorkbookLockedError(TrackerJobError):
    """The workbook is open in desktop Excel (or mid-sync), so it cannot be read or replaced."""


# The hourly task is stopped after 30 minutes, so retry for at most 25.
LOCK_RETRY_SECONDS = 300
LOCK_RETRY_ATTEMPTS = 6
CONNECT_RETRY_SECONDS = 120
RETRY_BUDGET_SECONDS = 25 * 60
LCCS_UNREACHABLE_CODES = (2003, 2013)


def mysql_query(query):
    """Convert the :name placeholders used in LCCS_TRACKER_QUERY to PyMySQL style."""
    return re.sub(r"(?<!:):([a-z_]+)", r"%(\1)s", query.replace("%", "%%"))


def fetch_lccs_rows(from_date, to_date, hub_code=None, connection=None):
    owns_connection = connection is None
    connection = connection or connect()
    try:
        with connection.cursor() as cursor:
            cursor.execute(mysql_query(LCCS_TRACKER_QUERY), {
                "from_date": from_date.isoformat(),
                "to_date": to_date.isoformat(),
                "hub_code": hub_code,
                "testing_client_code": TESTING_CLIENT_CODE,
            })
            return list(cursor.fetchall())
    finally:
        if owns_connection:
            connection.close()


HEADER_SEARCH_ROWS = 10


OPTIONAL_COLUMNS = {DEST_REGION_INDEX}  # added later; inserted after "Dest" if missing


# Headers the team renamed in the workbook, read as the original column.
HEADER_ALIASES = {"estimatedimpactcons": "impactedcons"}


def _header_key(value):
    key = re.sub(r"[^a-z0-9]", "", str(value or "").lower())
    return HEADER_ALIASES.get(key, key)


def layout(sheet):
    """Return (header_row, columns): the sheet column of each TRACKER_COLUMNS entry.

    Columns are matched by header name (case, spaces and punctuation ignored), so
    editors may move columns or rows above the headers. Repeated names (ETD, ETA)
    are matched in left-to-right order. Optional columns may be None.
    """
    wanted = [_header_key(name) for name in TRACKER_COLUMNS]
    for row in range(1, HEADER_SEARCH_ROWS + 1):
        cells = [(column, _header_key(sheet.cell(row, column).value))
                 for column in range(FIRST_COLUMN, sheet.max_column + 1)]
        used = set()
        columns = []
        for key in wanted:
            match = next((c for c, k in cells if k == key and c not in used), None)
            columns.append(match)
            if match:
                used.add(match)
        if all(c for i, c in enumerate(columns) if i not in OPTIONAL_COLUMNS):
            return row, columns
    raise TrackerJobError(
        f"'{sheet.title}' has no row with the tracker headers (Departure_Date ... Status) "
        f"within the first {HEADER_SEARCH_ROWS} rows."
    )


def header_row(sheet):
    return layout(sheet)[0]


def ensure_columns(sheet):
    """Insert Dest_Region right after Dest on sheets that do not have it yet."""
    row, columns = layout(sheet)
    if columns[DEST_REGION_INDEX] is None:
        position = columns[TRACKER_COLUMNS.index("Dest")] + 1
        sheet.insert_cols(position)
        sheet.cell(row, position).value = TRACKER_COLUMNS[DEST_REGION_INDEX]
        source = sheet.cell(row, position - 1)
        sheet.cell(row, position)._style = source._style


def _check_headers(sheet):
    layout(sheet)
    return sheet


def tracker_sheets(workbook):
    """Every tracker sheet present: the original single sheet and/or the region sheets."""
    sheets = [_check_headers(workbook[name]) for name in TRACKER_SHEETS if name in workbook.sheetnames]
    if not sheets:
        raise TrackerJobError(
            f"Workbook has no tracker sheet ({', '.join(REGION_SHEETS)} or '{SHEET_NAME}')."
        )
    return sheets


def region_sheet_name(region):
    region = str(region or "").strip().title()
    return region if region in REGION_SHEETS else UNASSIGNED_SHEET


def _text_id(source_row):
    value = source_row.get("XAWBID")
    return "" if value is None else str(value).strip()


ROW_TOKEN = "{row}"


def _is_formula(value):
    return isinstance(value, str) and value.startswith("=")


def _formula_template(value, row):
    """Turn same-row references (C56, $U56) into {row} so the formula can move with its row."""
    return re.sub(rf"(\$?[A-Z]{{1,3}}\$?){row}(?!\d)", rf"\g<1>{ROW_TOKEN}", value)


def _formula_for_row(value, row):
    return value.replace(ROW_TOKEN, str(row)) if _is_formula(value) else value


def read_existing(sheet, existing=None, loose=None):
    """Return {shipment_id: (region, values)} for rows that carry an LCCS_ID.

    Rows typed without an LCCS_ID are appended to `loose` as (sheet title, row, values)
    so the refresh can keep them as entered; with no `loose` list they stop the refresh.
    """
    existing = {} if existing is None else existing
    default_region = sheet.title if sheet.title in REGION_SHEETS else ""
    header, columns = layout(sheet)
    for row in range(header + 1, sheet.max_row + 1):
        shipment_id = sheet.cell(row, ID_COLUMN).value
        values = [sheet.cell(row, column).value if column else None for column in columns]
        values = [_formula_template(v, row) if _is_formula(v) else v for v in values]
        values = [_iso_date(v) if index in DATE_INDEXES else v for index, v in enumerate(values)]
        if shipment_id in (None, ""):
            # Formulas filled down below the data (e.g. Status) are not typed rows.
            if any(value not in (None, "") and not _is_formula(value) for value in values):
                if loose is not None:
                    loose.append((sheet.title, row, values))
                    continue
                raise TrackerJobError(
                    f"'{sheet.title}' row {row} has data but no {ID_HEADER}; "
                    "add rows only through the refresh job."
                )
            continue
        shipment_id = str(shipment_id)
        if shipment_id in existing:
            raise TrackerJobError(
                f"{ID_HEADER} {shipment_id} appears more than once ('{sheet.title}' row {row}); "
                "delete the duplicate row before refreshing."
            )
        existing[shipment_id] = (sheet.cell(row, REGION_COLUMN).value or default_region, values)
    return existing


def manual_values(values):
    manual = {}
    for index, key in MANUAL_COLUMNS.items():
        value = values[index]
        if value not in (None, ""):
            manual[key] = value
    return manual


def remark_options(workbook):
    """The NDC_Remarks dropdown choices as the team keeps them in the workbook.

    The dropdown reads the NDC_Remarks_Options named range (the NDC_List sheet), which
    the team may edit, so the list is read again on every refresh. The built-in list is
    used only if that range is missing or empty.
    """
    defined = workbook.defined_names.get(NDC_FORMULA)
    options = []
    if defined is not None:
        for sheet_name, reference in defined.destinations:
            if sheet_name not in workbook.sheetnames:
                continue
            cells = workbook[sheet_name][reference.replace("$", "")]
            if not isinstance(cells, tuple):
                cells = ((cells,),)
            elif cells and not isinstance(cells[0], tuple):
                cells = (cells,)
            options.extend(str(cell.value).strip() for row in cells for cell in row
                           if cell.value not in (None, ""))
    return tuple(options) or NDC_REMARK_OPTIONS


def merge(existing, source_rows, options=NDC_REMARK_OPTIONS):
    manual_by_id = {shipment_id: manual_values(values) for shipment_id, (_, values) in existing.items()}
    # A remark that is not in the current list (e.g. chosen before an option was
    # reworded) is kept as the team entered it and reported, rather than stopping
    # the refresh.
    unlisted = sorted({manual["ndc_remarks"] for manual in manual_by_id.values()
                       if manual.get("ndc_remarks") and manual["ndc_remarks"] not in options})
    options = tuple(options) + tuple(unlisted)
    merged = dict(existing)
    added = updated = 0
    for record in map_lccs_rows(source_rows, manual_by_id, options):
        if record["shipment_id"] in merged:
            updated += 1
        else:
            added += 1
        # LCCS decides the sheet every refresh; no zone means the "Unassigned" sheet.
        merged[record["shipment_id"]] = (record.get("region") or "", record["values"])
    return merged, added, updated, unlisted


def _sort_key(item):
    shipment_id, (_, values) = item
    return (str(values[0] or ""), str(values[9] or ""), str(values[4] or ""), shipment_id)


NDC_FORMULA = "NDC_Remarks_Options"
NDC_INDEX = TRACKER_COLUMNS.index("NDC_Remarks")
STATUS_INDEX = TRACKER_COLUMNS.index("Status")


def _set_dropdown(sheet, formula, column, first_row, last_row):
    """Point the list dropdown with this formula at one column, creating it if missing."""
    matches = [v for v in sheet.data_validations.dataValidation
               if str(v.formula1 or "").lstrip("=") == formula.lstrip("=")]
    validation = matches[0] if matches else None
    for extra in matches[1:]:
        sheet.data_validations.dataValidation.remove(extra)
    if validation is None:
        validation = DataValidation(type="list", formula1=formula, allow_blank=True)
        sheet.add_data_validation(validation)
    letter = get_column_letter(column)
    validation.sqref = openpyxl.worksheet.cell_range.MultiCellRange(f"{letter}{first_row}:{letter}{last_row}")


def write_rows(sheet, rows, loose_rows=()):
    """Write LCCS rows in order, then any rows typed without an LCCS_ID below them."""
    header, columns = layout(sheet)
    first_data_row = header + 1
    last_row = max(sheet.max_row, first_data_row)
    # Clear only the tracker columns (and hidden B:C); other columns are left alone.
    owned = [REGION_COLUMN, ID_COLUMN] + [column for column in columns if column]
    for row in range(first_data_row, last_row + 1):
        for column in owned:
            sheet.cell(row, column).value = None
    for offset, (shipment_id, (region, values)) in enumerate(sorted(rows.items(), key=_sort_key)):
        row = first_data_row + offset
        sheet.cell(row, REGION_COLUMN).value = region or None
        sheet.cell(row, ID_COLUMN).value = shipment_id
        for index, (column, value) in enumerate(zip(columns, values)):
            if column:
                _write_value(sheet, row, column, index, value)
    loose_start = first_data_row + len(rows)
    for offset, values in enumerate(loose_rows):
        row = loose_start + offset
        for index, (column, value) in enumerate(zip(columns, values)):
            if column:
                _write_value(sheet, row, column, index, value)

    sheet.cell(header, REGION_COLUMN).value = REGION_HEADER
    sheet.cell(header, ID_COLUMN).value = ID_HEADER
    sheet.column_dimensions["B"].hidden = True
    sheet.column_dimensions["C"].hidden = True
    end_row = max(MIN_DROPDOWN_ROWS, loose_start + len(loose_rows) + 500)
    # Dates typed in the 500 rows below the data also show day-month-year.
    for index in DATE_INDEXES:
        if columns[index]:
            for row in range(first_data_row, loose_start + len(loose_rows) + 500):
                sheet.cell(row, columns[index]).number_format = DATE_NUMBER_FORMAT
    _set_dropdown(sheet, "=" + NDC_FORMULA, columns[NDC_INDEX], first_data_row, end_row)
    _set_dropdown(sheet, STATUS_FORMULA, columns[STATUS_INDEX], first_data_row, end_row)
    present = [column for column in columns if column]
    sheet.auto_filter.ref = (
        f"{get_column_letter(min(present))}{header}:{get_column_letter(max(present))}{end_row}"
    )
    protect_sheet(sheet, len(rows))
    # Typed rows stay fully editable so the team can correct or clear them.
    for row in range(loose_start, loose_start + len(loose_rows)):
        for column in present:
            sheet.cell(row, column).protection = Protection(locked=False)


def protect_sheet(sheet, row_count):
    """Editors may type only in the team columns; LCCS columns and rows cannot be deleted."""
    header, columns = layout(sheet)
    first_data_row = header + 1
    unlocked = Protection(locked=False)
    for index in MANUAL_COLUMNS:
        column = columns[index]
        sheet.column_dimensions[get_column_letter(column)].protection = unlocked  # empty cells below the data
        for row in range(first_data_row, first_data_row + row_count):
            sheet.cell(row, column).protection = unlocked
    protection = sheet.protection
    protection.sheet = True
    protection.autoFilter = False  # False = allowed
    protection.sort = False
    protection.formatColumns = False
    protection.formatRows = False
    protection.deleteRows = True
    protection.insertRows = True
    protection.deleteColumns = True
    protection.insertColumns = True
    password = env_value(SHEET_PASSWORD_ENV)
    if password:
        protection.password = password


def _new_region_sheet(workbook, title, template):
    """Copy the template layout (title, headers, widths, styles) into an empty sheet."""
    sheet = workbook.copy_worksheet(template)
    sheet.title = title
    header = header_row(template)
    for row in range(header + 1, sheet.max_row + 1):
        for column in range(1, sheet.max_column + 1):
            sheet.cell(row, column).value = None
    return sheet  # dropdowns, filter and protection are applied by write_rows


def remove_title_rows(sheet):
    """Delete everything above the header row so the headers sit in row 1."""
    header = header_row(sheet)
    if header == 1:
        return
    for merged in list(sheet.merged_cells.ranges):
        if merged.min_row < header:
            sheet.unmerge_cells(str(merged))
    sheet.delete_rows(1, header - 1)


def write_region_sheets(workbook, rows, sheets, loose=()):
    """Split rows into North/West/East/South sheets and retire the single-sheet layout.

    Rows typed without an LCCS_ID stay on the sheet they were typed on.
    """
    template = sheets[0]
    by_sheet = {name: {} for name in REGION_SHEETS}
    for shipment_id, (region, values) in rows.items():
        by_sheet.setdefault(region_sheet_name(region), {})[shipment_id] = (region, values)
    loose_by_sheet = {}
    for title, _row, values in loose:
        loose_by_sheet.setdefault(region_sheet_name(title), []).append(values)
        by_sheet.setdefault(region_sheet_name(title), {})
    for name, sheet_rows in by_sheet.items():
        if name == UNASSIGNED_SHEET and not sheet_rows and not loose_by_sheet.get(name) \
                and name not in workbook.sheetnames:
            continue
        if name not in workbook.sheetnames:
            _new_region_sheet(workbook, name, template)
        ensure_columns(workbook[name])
        remove_title_rows(workbook[name])
        workbook[name].freeze_panes = "D2"  # headers and hidden B:C stay in view
        write_rows(workbook[name], sheet_rows, loose_by_sheet.get(name, ()))
    for name in (SHEET_NAME, UNASSIGNED_SHEET):
        if name in workbook.sheetnames and not (
                name == UNASSIGNED_SHEET and (by_sheet.get(name) or loose_by_sheet.get(name))):
            workbook.remove(workbook[name])
    order = [workbook[name] for name in REGION_SHEETS + (UNASSIGNED_SHEET,) if name in workbook.sheetnames]
    workbook._sheets = order + [sheet for sheet in workbook.worksheets if sheet not in order]
    workbook.active = 0
    for sheet in workbook.worksheets:
        sheet.sheet_view.tabSelected = sheet is order[0]


def save_in_place(workbook, path):
    """Overwrite the workbook's contents without replacing the file itself.

    Replacing the file (write a copy, then rename it over the original) can make
    OneDrive see a deleted file plus a new one, which breaks existing sharing links.
    Writing into the same file keeps its OneDrive identity, so links keep working.
    """
    buffer = io.BytesIO()
    workbook.save(buffer)
    write_bytes_in_place(buffer.getvalue(), path)


def write_bytes_in_place(data, path):
    """Overwrite the file's contents with `data`, keeping the same file (see save_in_place)."""
    path = Path(path)
    try:
        handle = open(path, "r+b")
    except PermissionError as exc:
        raise WorkbookLockedError(
            f"Could not write {path.name}; it is open in desktop Excel. Close it, or use Excel for the web."
        ) from exc
    with handle:
        original = handle.read()
        try:
            handle.seek(0)
            handle.write(data)
            handle.truncate()
            handle.flush()
            os.fsync(handle.fileno())
        except OSError:
            handle.seek(0)
            handle.write(original)
            handle.truncate()
            handle.flush()
            raise


def _last_data_row(sheet):
    """Last row with a value in the columns the refresh owns (0 if none)."""
    header, columns = layout(sheet)
    owned = [REGION_COLUMN, ID_COLUMN] + [c for c in columns if c]
    last = 0
    for row in range(header + 1, sheet.max_row + 1):
        if any(sheet.cell(row, column).value not in (None, "") for column in owned):
            last = row
    return last


def _save_through_excel(workbook, original_bytes, original_layout, original_extent,
                        kept, loose, fragile, workbook_path):
    """Write the prepared region sheets into the original file through Excel.

    `workbook` holds the region sheets exactly as the refresh wants them; only their
    tracker columns are copied into the original file, so every other sheet and
    feature the team added is kept by Excel as it was.
    """
    what = ", ".join(sorted(set(fragile)))
    staged = {sheet.title: sheet for sheet in workbook.worksheets
              if sheet.title in REGION_SHEETS + (UNASSIGNED_SHEET,)}
    if set(staged) != set(original_layout) or any(
            layout(staged[name]) != original_layout[name] for name in staged):
        raise TrackerJobError(
            "The region sheets need a structural change (a new sheet or column), but the "
            f"workbook has features only Excel keeps ({what}). Ask for the change to be made by hand."
        )
    if not excel_available():
        raise TrackerJobError(f"The workbook has features only Excel keeps ({what}); Excel is not available here.")
    data_rows = {}
    for region, _values in kept.values():
        name = region_sheet_name(region)
        data_rows[name] = data_rows.get(name, 0) + 1
    loose_rows = {}
    for title, _row, _values in loose:
        name = region_sheet_name(title)
        loose_rows[name] = loose_rows.get(name, 0) + 1
    plans = []
    for name, sheet in staged.items():
        header, columns = layout(sheet)
        owned = [REGION_COLUMN, ID_COLUMN] + [c for c in columns if c]
        plans.append(sheet_plan(
            sheet, owned, header + 1,
            date_columns=[columns[i] for i in DATE_INDEXES if columns[i]],
            manual_columns=[columns[i] for i in MANUAL_COLUMNS if columns[i]],
            data_rows=data_rows.get(name, 0), loose_rows=loose_rows.get(name, 0),
            clear_to=original_extent.get(name, 0),
        ))
    try:
        data = write_with_excel(original_bytes, plans, password=env_value(SHEET_PASSWORD_ENV),
                                work_directory=CONFIG_DIRECTORY / "excel-work")
    except ExcelWriterError as exc:
        raise TrackerJobError(str(exc)) from exc
    # Check Excel's result before it replaces the shared workbook.
    with warnings.catch_warnings():
        warnings.simplefilter("ignore", UserWarning)
        check = openpyxl.load_workbook(io.BytesIO(data), read_only=True)
    found = 0
    for name in staged:
        rows = check[name].iter_rows(min_row=original_layout[name][0] + 1, min_col=ID_COLUMN,
                                     max_col=ID_COLUMN, values_only=True)
        found += sum(1 for (value,) in rows if value not in (None, ""))
    if found != len(kept):
        raise TrackerJobError(f"Excel wrote {found} shipment rows instead of {len(kept)}; the workbook was not changed.")
    write_bytes_in_place(data, workbook_path)


SNAPSHOT_PATH = CONFIG_DIRECTORY / "tracker-latest.xlsx"  # read by the dashboard upload


def grid_layout(grid):
    """layout() for a sheet read from Excel: {row: tuple of values} -> (header_row, columns)."""
    wanted = [_header_key(name) for name in TRACKER_COLUMNS]
    for row in range(1, HEADER_SEARCH_ROWS + 1):
        cells = grid.get(row)
        if not cells:
            continue
        keyed = [(column, _header_key(cells[column - 1])) for column in range(FIRST_COLUMN, len(cells) + 1)]
        used = set()
        columns = []
        for key in wanted:
            match = next((c for c, k in keyed if k == key and c not in used), None)
            columns.append(match)
            if match:
                used.add(match)
        if all(c for i, c in enumerate(columns) if i not in OPTIONAL_COLUMNS):
            return row, columns
    raise TrackerJobError(
        f"has no row with the tracker headers (Departure_Date ... Status) within the first {HEADER_SEARCH_ROWS} rows."
    )


def _online_remark_options(workbook):
    try:
        cells = workbook.Names(NDC_FORMULA).RefersToRange.Value2
    except Exception:
        return NDC_REMARK_OPTIONS
    if not isinstance(cells, tuple):
        cells = ((cells,),)
    options = tuple(str(v).strip() for row in cells for v in row if v not in (None, ""))
    return options or NDC_REMARK_OPTIONS


def coauthor_refresh(workbook_url, from_date, to_date, hub_code=None, source_rows=None,
                     snapshot_path=SNAPSHOT_PATH):
    """Refresh the online workbook as a co-author (see coauthor_refresh.py)."""
    from coauthor_refresh import (CoauthorError, OnlineWorkbook, WorkbookBusyError, apply_writes,
                                  excel_value, read_sheet, same_value, serial_to_iso, text_id)

    if source_rows is None:
        source_rows = fetch_lccs_rows(from_date, to_date, hub_code)  # before Excel opens
    start = TRACKER_START_DATE.isoformat()
    window = (from_date.isoformat(), to_date.isoformat())
    returned = {str(_text_id(row)) for row in source_rows}
    manual_indexes = set(MANUAL_COLUMNS)
    try:
        with OnlineWorkbook(workbook_url) as online:
            workbook = online.workbook
            names = [sheet.Name for sheet in workbook.Worksheets]
            sheets = {}
            for name in REGION_SHEETS + (UNASSIGNED_SHEET,):
                if name in names:
                    try:
                        sheets[name] = read_sheet(workbook.Worksheets(name), grid_layout)
                    except TrackerJobError as exc:
                        raise TrackerJobError(f"'{name}' {exc}") from exc
            if not sheets:
                raise TrackerJobError("The online workbook has no North/West/East/South sheets.")

            existing = {}
            loose = {}
            status_template = None
            for sheet in sheets.values():
                owned = [REGION_COLUMN, ID_COLUMN] + [c for c in sheet.columns if c]
                last_used = sheet.header_row
                for row in range(sheet.header_row + 1, max(sheet.grid) + 1):
                    has_data = any(sheet.value(row, c) not in (None, "") for c in owned)
                    if has_data:
                        last_used = row
                    shipment_id = text_id(sheet.value(row, ID_COLUMN))
                    if not shipment_id:
                        if has_data and any(sheet.value(row, c) not in (None, "") and not _is_formula(sheet.formula(row, c))
                                            for c in owned):
                            loose[sheet.name] = loose.get(sheet.name, 0) + 1
                        continue
                    if shipment_id in existing:
                        raise TrackerJobError(
                            f"{ID_HEADER} {shipment_id} appears more than once ('{sheet.name}' row {row}); "
                            "delete the duplicate row before refreshing."
                        )
                    values = []
                    for index, column in enumerate(sheet.columns):
                        if not column:
                            values.append(None)
                            continue
                        formula = sheet.formula(row, column)
                        if _is_formula(formula):
                            values.append(_formula_template(formula, row))
                        elif index in DATE_INDEXES:
                            values.append(serial_to_iso(sheet.value(row, column)))
                        else:
                            values.append(sheet.value(row, column))
                    if status_template is None and _is_formula(values[STATUS_INDEX]):
                        status_template = values[STATUS_INDEX]
                    existing[shipment_id] = (sheet, row, values)
                sheet.next_row = last_used + 1

            options = _online_remark_options(workbook)
            manual_by_id = {sid: manual_values(values) for sid, (_s, _r, values) in existing.items()}
            unlisted = sorted({m["ndc_remarks"] for m in manual_by_id.values()
                               if m.get("ndc_remarks") and m["ndc_remarks"] not in options})
            records = map_lccs_rows(source_rows, manual_by_id, tuple(options) + tuple(unlisted))

            counts = {"added": 0, "updated": 0, "moved": 0, "removed": 0, "cells": 0}

            def set_cell(sheet, row, column, wanted, is_date=False, force=False):
                if not force:
                    current_formula = sheet.formula(row, column)
                    if _is_formula(wanted):
                        if current_formula == _formula_for_row(wanted, row):
                            return
                    elif not _is_formula(current_formula) and same_value(sheet.value(row, column), wanted, is_date):
                        return
                if _is_formula(wanted):
                    wanted = _formula_for_row(wanted, row)
                value, number_format = excel_value(wanted, is_date)
                sheet.writes.append((row, column, value, number_format))
                counts["cells"] += 1

            def write_new_row(sheet, shipment_id, region, values):
                row = sheet.next_row
                sheet.next_row += 1
                set_cell(sheet, row, REGION_COLUMN, region or None, force=True)
                set_cell(sheet, row, ID_COLUMN, shipment_id, force=True)
                for index, column in enumerate(sheet.columns):
                    if column and values[index] not in (None, ""):
                        set_cell(sheet, row, column, values[index], index in DATE_INDEXES, force=True)
                lccs = [REGION_COLUMN, ID_COLUMN] + [c for i, c in enumerate(sheet.columns) if c and i not in manual_indexes]
                team = [c for i, c in enumerate(sheet.columns) if c and i in manual_indexes]
                sheet.locks.append((row, lccs, team))

            def clear_row(sheet, row):
                for column in [REGION_COLUMN, ID_COLUMN] + [c for c in sheet.columns if c]:
                    if sheet.value(row, column) not in (None, "") or _is_formula(sheet.formula(row, column)):
                        sheet.writes.append((row, column, None, None))
                        counts["cells"] += 1

            seen = set()
            for record in records:
                shipment_id = record["shipment_id"]
                values = list(record["values"])
                if str(values[0] or "")[:10] < start:
                    continue
                seen.add(shipment_id)
                region = record.get("region") or ""
                target = sheets.get(region_sheet_name(region))
                if target is None:
                    raise TrackerJobError(f"Shipment {shipment_id} needs a '{region_sheet_name(region)}' sheet.")
                if shipment_id in existing:
                    sheet, row, old = existing[shipment_id]
                    if sheet is target:
                        counts["updated"] += 1
                        set_cell(sheet, row, REGION_COLUMN, region or None)
                        for index, column in enumerate(sheet.columns):
                            if column and index not in manual_indexes:
                                set_cell(sheet, row, column, values[index], index in DATE_INDEXES)
                        continue
                    counts["moved"] += 1  # destination region changed: carry the team's entries
                    for index in manual_indexes:
                        values[index] = old[index]
                    write_new_row(target, shipment_id, region, values)
                    clear_row(sheet, row)
                    continue
                counts["added"] += 1
                if status_template and values[STATUS_INDEX] in (None, ""):
                    values[STATUS_INDEX] = status_template
                write_new_row(target, shipment_id, region, values)

            for shipment_id, (sheet, row, old) in existing.items():
                if shipment_id in seen:
                    continue
                day = str(old[0] or "")[:10]
                drop = day < start or (window[0] <= day <= window[1] and hub_code is None and returned)
                if drop:
                    counts["removed"] += 1
                    clear_row(sheet, row)

            for sheet in sheets.values():
                if sheet.writes or sheet.locks:
                    owned = [REGION_COLUMN, ID_COLUMN] + [c for c in sheet.columns if c]
                    apply_writes(sheet, owned)

            # Check before anything is saved: every shipment exactly once.
            expected = len(existing) + counts["added"] - counts["removed"]
            found = []
            for sheet in sheets.values():
                last = max(sheet.next_row, max(sheet.grid))
                cells = sheet.com.Range(f"C{sheet.header_row + 1}:C{last}").Value2
                found.extend(text_id(v) for (v,) in cells if text_id(v))
            if len(found) != expected or len(set(found)) != len(found):
                raise TrackerJobError(
                    f"Check failed: {len(found)} shipment rows ({len(set(found))} distinct) instead of {expected}; "
                    "the online workbook was not saved."
                )
            if snapshot_path:
                snapshot_path = Path(snapshot_path)
                snapshot_path.parent.mkdir(parents=True, exist_ok=True)
                temporary = snapshot_path.with_suffix(".tmp.xlsx")
                workbook.SaveCopyAs(str(temporary))
                os.replace(temporary, snapshot_path)
            online.save = True
    except WorkbookBusyError as exc:
        raise WorkbookLockedError(str(exc)) from exc  # retried every 5 minutes
    except CoauthorError as exc:
        raise TrackerJobError(str(exc)) from exc
    result = {"added": counts["added"], "updated": counts["updated"], "removed": counts["removed"],
              "total": expected, "moved": counts["moved"], "cells": counts["cells"]}
    if unlisted:
        result["unlisted_remarks"] = unlisted
    if loose:
        result["rows_without_id"] = loose
    return result


def refresh(workbook_path, from_date, to_date, hub_code=None, source_rows=None):
    workbook_path = Path(workbook_path)
    if not workbook_path.is_file():
        raise TrackerJobError(f"Tracker workbook not found: {workbook_path}")
    try:
        original_bytes = workbook_path.read_bytes()
    except PermissionError as exc:
        raise WorkbookLockedError(
            f"Could not open {workbook_path.name}; it is open in desktop Excel. Close it, or use Excel for the web."
        ) from exc
    with warnings.catch_warnings():
        warnings.simplefilter("ignore", UserWarning)  # "extension is not supported": kept by the Excel writer
        workbook = openpyxl.load_workbook(io.BytesIO(original_bytes))
    sheets = tracker_sheets(workbook)
    original_layout = {sheet.title: layout(sheet) for sheet in sheets}
    original_extent = {sheet.title: _last_data_row(sheet) for sheet in sheets}
    existing = {}
    loose = []
    for sheet in sheets:
        read_existing(sheet, existing, loose)
    if source_rows is None:
        source_rows = fetch_lccs_rows(from_date, to_date, hub_code)
    merged, added, updated, unlisted = merge(existing, source_rows, remark_options(workbook))
    # If the team uses a Status formula, give new rows the same formula.
    status_formula = next((values[STATUS_INDEX] for _, values in existing.values()
                           if _is_formula(values[STATUS_INDEX])), None)
    if status_formula:
        for _, values in merged.values():
            if values[STATUS_INDEX] in (None, ""):
                values[STATUS_INDEX] = status_formula
    # The tracker keeps every MAWB departing on or after TRACKER_START_DATE. Within
    # the refreshed dates, a full (all-hub) refresh also drops MAWBs LCCS no longer
    # returns (e.g. changed to surface, deleted). Days outside the refreshed dates
    # are left as they are.
    start = TRACKER_START_DATE.isoformat()
    window = (from_date.isoformat(), to_date.isoformat())
    returned = {str(_text_id(row)) for row in source_rows}

    def keep(shipment_id, row):
        day = str(row[1][0] or "")[:10]
        if day < start:
            return False
        if window[0] <= day <= window[1] and hub_code is None and returned:
            return shipment_id in returned  # an empty LCCS result is a fault: keep everything
        return True

    kept = {shipment_id: row for shipment_id, row in merged.items() if keep(shipment_id, row)}
    write_region_sheets(workbook, kept, sheets, loose)
    fragile = fragile_features(original_bytes)
    if fragile:
        _save_through_excel(workbook, original_bytes, original_layout, original_extent,
                            kept, loose, fragile, workbook_path)
    else:
        save_in_place(workbook, workbook_path)
    result = {"added": added, "updated": updated, "removed": len(merged) - len(kept), "total": len(kept)}
    if unlisted:
        result["unlisted_remarks"] = unlisted
    if loose:
        counts = {}
        for title, _row, _values in loose:
            counts[title] = counts.get(title, 0) + 1
        result["rows_without_id"] = counts
    return result


def is_lccs_unreachable(exc):
    """MySQL 2003/2013: no route to LCCS yet, e.g. VPN still connecting after start-up."""
    return (type(exc).__name__ == "OperationalError" and bool(exc.args)
            and exc.args[0] in LCCS_UNREACHABLE_CODES)


def refresh_with_retry(workbook_path, from_date, to_date, hub_code=None,
                       attempts=LOCK_RETRY_ATTEMPTS, wait_seconds=LOCK_RETRY_SECONDS, sleep=time.sleep,
                       connect_wait_seconds=CONNECT_RETRY_SECONDS, retry_budget_seconds=RETRY_BUDGET_SECONDS,
                       runner=None):
    """Refresh, retrying while the workbook is open in desktop Excel or LCCS is unreachable."""
    waited = 0
    lock_attempt = 0
    while True:
        try:
            return (runner or refresh)(workbook_path, from_date, to_date, hub_code)
        except WorkbookLockedError as exc:
            lock_attempt += 1
            if lock_attempt == attempts or waited + wait_seconds > retry_budget_seconds:
                raise
            _log(f"Workbook is locked (attempt {lock_attempt} of {attempts}); retrying in "
                 f"{wait_seconds // 60} minutes. {exc}")
            sleep(wait_seconds)
            waited += wait_seconds
        except Exception as exc:
            if not is_lccs_unreachable(exc) or waited + connect_wait_seconds > retry_budget_seconds:
                raise
            _log(f"LCCS not reachable yet (office network/VPN?); retrying in "
                 f"{connect_wait_seconds // 60} minutes.")
            sleep(connect_wait_seconds)
            waited += connect_wait_seconds


WRITE_MODES = ("local", "coauthor")


def _job_config():
    try:
        return json.loads(JOB_CONFIG_PATH.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return {}


def _save_job_config(**changes):
    config = _job_config()
    config.update(changes)
    CONFIG_DIRECTORY.mkdir(parents=True, exist_ok=True)
    JOB_CONFIG_PATH.write_text(json.dumps(config, indent=2), encoding="utf-8")


def saved_workbook():
    path = _job_config().get("workbookPath")
    return Path(path) if path else None


def saved_write_mode():
    """'coauthor': edit the online workbook through Excel; 'local': rewrite the OneDrive file."""
    mode = _job_config().get("writeMode", "local")
    return mode if mode in WRITE_MODES else "local"


def set_workbook(path):
    path = Path(path).expanduser().resolve()
    if not path.is_file():
        raise TrackerJobError(f"Tracker workbook not found: {path}")
    tracker_sheets(openpyxl.load_workbook(path))
    _save_job_config(workbookPath=str(path))
    print(f"Tracker workbook saved: {path}")


def set_write_mode(mode):
    if mode not in WRITE_MODES:
        raise TrackerJobError(f"Write mode must be one of: {', '.join(WRITE_MODES)}.")
    _save_job_config(writeMode=mode)
    print(f"Tracker write mode: {mode}")


def allow_task_on_battery(task_name):
    """schtasks cannot set power options; new tasks otherwise skip runs on battery."""
    script = (
        f"$t = Get-ScheduledTask -TaskName '{task_name}'; "
        "$t.Settings.DisallowStartIfOnBatteries = $false; "
        "$t.Settings.StopIfGoingOnBatteries = $false; "
        "$t.Settings.StartWhenAvailable = $true; "
        "$t.Settings.ExecutionTimeLimit = 'PT30M'; "
        "Set-ScheduledTask -InputObject $t | Out-Null"
    )
    subprocess.run(
        ["powershell.exe", "-NoProfile", "-NonInteractive", "-Command", script],
        check=True, capture_output=True, text=True,
    )


def install_task():
    if saved_workbook() is None:
        raise TrackerJobError("Run --set-workbook first.")
    interpreter = Path(sys.executable)
    windowless = interpreter.with_name("pythonw.exe")
    if windowless.is_file():
        interpreter = windowless
    action = f'"{interpreter}" "{Path(__file__).resolve()}"'
    if len(action) > 261:
        raise TrackerJobError("The scheduled task command is too long for Windows Task Scheduler.")
    subprocess.run(
        ["schtasks.exe", "/Create", "/SC", "HOURLY", "/MO", "1", "/TN", TASK_NAME,
         "/TR", action, "/F", "/IT", "/RL", "LIMITED"],
        check=True, capture_output=True, text=True,
    )
    allow_task_on_battery(TASK_NAME)
    add_start_up_triggers(TASK_NAME)
    print(f"Scheduled '{TASK_NAME}' every hour, at sign-in and on wake. Log: {LOG_PATH}")


def add_start_up_triggers(task_name):
    """Also refresh 1 minute after sign-in and after the laptop wakes from sleep."""
    script = (
        f"$t = Get-ScheduledTask -TaskName '{task_name}'; "
        "$hourly = @($t.Triggers | Where-Object { $_.CimClass.CimClassName -eq 'MSFT_TaskTimeTrigger' }); "
        "$logon = New-ScheduledTaskTrigger -AtLogOn -User \"$env:USERDOMAIN\\$env:USERNAME\"; "
        "$logon.Delay = 'PT1M'; "
        "$class = Get-CimClass -Namespace Root/Microsoft/Windows/TaskScheduler -ClassName MSFT_TaskEventTrigger; "
        "$wake = New-CimInstance -CimClass $class -ClientOnly; "
        "$wake.Enabled = $true; $wake.Delay = 'PT1M'; "
        "$wake.Subscription = '<QueryList><Query Id=\"0\" Path=\"System\"><Select Path=\"System\">"
        "*[System[Provider[@Name=''Microsoft-Windows-Power-Troubleshooter''] and EventID=1]]"
        "</Select></Query></QueryList>'; "
        "Set-ScheduledTask -TaskName $t.TaskName -Trigger ($hourly + $logon + $wake) | Out-Null"
    )
    subprocess.run(
        ["powershell.exe", "-NoProfile", "-NonInteractive", "-Command", script],
        check=True, capture_output=True, text=True,
    )


def remove_task():
    subprocess.run(["schtasks.exe", "/Delete", "/TN", TASK_NAME, "/F"],
                   check=True, capture_output=True, text=True)
    print(f"Scheduled task '{TASK_NAME}' removed.")


def _log(message):
    try:
        CONFIG_DIRECTORY.mkdir(parents=True, exist_ok=True)
        with LOG_PATH.open("a", encoding="utf-8") as log:
            log.write(f"{datetime.now():%Y-%m-%d %H:%M:%S} {message}\n")
    except OSError:
        pass


def _report(message, error=False):
    _log(("ERROR " if error else "") + message)
    if sys.stdout is not None:
        print(message, file=sys.stderr if error else sys.stdout)


def main():
    parser = argparse.ArgumentParser(description="Refresh the LH Performance Tracker from LCCS.")
    parser.add_argument("--workbook", help="Tracker workbook to update (default: the saved one).")
    parser.add_argument("--from-date", type=date.fromisoformat,
                        help=f"YYYY-MM-DD (default: {TRACKER_START_DATE}, the tracker start date).")
    parser.add_argument("--to-date", type=date.fromisoformat, help="YYYY-MM-DD (default: today).")
    parser.add_argument("--hub", help="Optional origin hub code; default is all hubs.")
    mode = parser.add_mutually_exclusive_group()
    mode.add_argument("--set-workbook", metavar="PATH", help="Save the shared tracker workbook location.")
    mode.add_argument("--set-write-mode", choices=WRITE_MODES,
                      help="coauthor: edit the online workbook through Excel; local: rewrite the OneDrive file.")
    mode.add_argument("--install-task", action="store_true", help="Refresh automatically every hour.")
    mode.add_argument("--remove-task", action="store_true", help="Stop the hourly refresh.")
    args = parser.parse_args()
    try:
        if args.set_workbook:
            set_workbook(args.set_workbook)
            return 0
        if args.set_write_mode:
            set_write_mode(args.set_write_mode)
            return 0
        if args.install_task:
            install_task()
            return 0
        if args.remove_task:
            remove_task()
            return 0
    except (OSError, subprocess.CalledProcessError, TrackerJobError) as exc:
        _report(f"Tracker setup failed: {exc}", error=True)
        return 1

    to_date = args.to_date or date.today()
    from_date = args.from_date or TRACKER_START_DATE
    if from_date > to_date:
        parser.error("--from-date must be on or before --to-date")
    workbook = args.workbook or saved_workbook() or DEFAULT_WORKBOOK
    runner = None
    coauthor = saved_write_mode() == "coauthor" and not args.workbook
    try:
        if coauthor:
            from coauthor_refresh import CoauthorError, workbook_url
            try:
                url = _job_config().get("workbookUrl") or workbook_url(workbook)
            except CoauthorError as exc:
                raise TrackerJobError(str(exc)) from exc

            def runner(_path, start, end, hub):
                return coauthor_refresh(url, start, end, hub)
        result = refresh_with_retry(workbook, from_date, to_date, args.hub, runner=runner)
    except (OSError, LccsConfigError, TrackerDataError, TrackerJobError) as exc:
        _report(f"Tracker refresh failed: {exc}", error=True)
        return 1
    except Exception as exc:  # database driver errors
        _report(f"Tracker refresh failed: {type(exc).__name__}: {exc}", error=True)
        return 1
    if coauthor:
        _report(
            f"Tracker updated online (co-authoring) for {from_date} to {to_date}: "
            f"{result['added']} added, {result['cells']} cells changed, {result['moved']} moved, "
            f"{result['removed']} rows emptied, {result['total']} rows total."
        )
    else:
        _report(
            f"Tracker updated for {from_date} to {to_date}: "
            f"{result['added']} added, {result['updated']} refreshed, "
            f"{result['removed']} rows removed, {result['total']} rows total."
        )
    for remark in result.get("unlisted_remarks", ()):
        _report(f"Note: NDC_Remarks not in the NDC_List dropdown (kept as entered): {remark}")
    for title, count in result.get("rows_without_id", {}).items():
        _report(f"Note: '{title}' has {count} row(s) typed without an {ID_HEADER} "
                "(kept as entered, below the LCCS rows).")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
