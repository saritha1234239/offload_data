"""Refresh the tracker by co-authoring the online workbook in a hidden Excel.

Teammates edit the shared workbook live (Excel for the web or the Excel app).
Replacing the whole file from the laptop collides with their edits, so this
refresh joins the online workbook as one more co-author instead:

* it opens the workbook by its web address in a private, hidden Excel;
* reads the region sheets as they are online right now;
* updates only the LCCS cells whose value changed, in place, found by LCCS_ID;
* adds new shipments below the last used row (rows are never re-sorted);
* empties rows LCCS no longer returns instead of deleting them, so no row
  moves under a teammate who is typing;
* never writes the team's columns, except to carry them along when a
  shipment moves to another region sheet.

AutoSave is off for this session, so nothing reaches the online workbook until
the result has been checked; on a failed check Excel closes without saving.
"""
import re
import winreg
from datetime import date
from pathlib import Path
from urllib.parse import quote

from excel_writer import (XL_CALCULATION_AUTOMATIC, XL_CALCULATION_MANUAL, _column_letter,
                          _protection_options, _runs, _stop_if_running)

EXCEL_EPOCH_ORDINAL = date(1899, 12, 30).toordinal()
# Text Excel would turn into a number, date or time when written (e.g. an LCCS_ID or "07:15:00").
COERCIBLE_TEXT = re.compile(r"^\s*[-+]?[\d\s:./,%()eE+-]+\s*$|^\s*(true|false)\s*$", re.IGNORECASE)


class CoauthorError(Exception):
    pass


class WorkbookBusyError(CoauthorError):
    """The workbook is open in the Excel app on this laptop under the same account, so a
    second Excel cannot open it (they share Office's local cache). Worth retrying later."""


def workbook_url(local_path):
    """The web address of a file in the OneDrive folder, from OneDrive's own settings."""
    local_path = Path(local_path).resolve()
    best = None
    root = r"Software\SyncEngines\Providers\OneDrive"
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, root) as providers:
            for index in range(winreg.QueryInfoKey(providers)[0]):
                with winreg.OpenKey(providers, winreg.EnumKey(providers, index)) as key:
                    try:
                        mount = Path(winreg.QueryValueEx(key, "MountPoint")[0]).resolve()
                        namespace = winreg.QueryValueEx(key, "UrlNamespace")[0]
                    except OSError:
                        continue
                try:
                    relative = local_path.relative_to(mount)
                except ValueError:
                    continue
                if best is None or len(str(mount)) > len(str(best[0])):
                    best = (mount, namespace, relative)
    except OSError as exc:
        raise CoauthorError("OneDrive settings were not found on this computer.") from exc
    if best is None:
        raise CoauthorError(f"{local_path} is not in a OneDrive folder.")
    _mount, namespace, relative = best
    return namespace.rstrip("/") + "/" + quote(relative.as_posix())


def serial_to_iso(value):
    if isinstance(value, (int, float)) and 1000 <= value <= 2958465:
        return date.fromordinal(EXCEL_EPOCH_ORDINAL + int(value)).isoformat()
    return value


def iso_to_serial(value):
    return float(date.fromisoformat(value.strip()).toordinal() - EXCEL_EPOCH_ORDINAL)


def text_id(value):
    """LCCS_ID as text whether Excel holds it as text or as a number."""
    if value in (None, ""):
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def same_value(current, wanted, is_date=False):
    """Is the cell's current value (Excel Value2) already what the refresh would write?"""
    if wanted in (None, "") or (isinstance(wanted, str) and not wanted.strip()):
        return current in (None, "") or (isinstance(current, str) and not current.strip())
    if current in (None, ""):
        return False
    if is_date and isinstance(wanted, str) and re.fullmatch(r"\d{4}-\d{2}-\d{2}", wanted.strip()):
        return isinstance(current, (int, float)) and float(current) == iso_to_serial(wanted)
    try:
        return float(current) == float(wanted)
    except (TypeError, ValueError):
        return str(current).strip() == str(wanted).strip()


def excel_value(wanted, is_date=False):
    """(value for Excel, number format to set first or None)."""
    if wanted in (None, ""):
        return None, None
    if is_date and isinstance(wanted, str) and re.fullmatch(r"\d{4}-\d{2}-\d{2}", wanted.strip()):
        return iso_to_serial(wanted), "dd-mm-yyyy"
    if isinstance(wanted, bool):
        return wanted, None
    if isinstance(wanted, (int, float)):
        return wanted, None
    if not isinstance(wanted, str):
        try:
            return float(wanted), None  # Decimal from MySQL
        except (TypeError, ValueError):
            return str(wanted), None
    if wanted.startswith("="):
        return wanted, None
    if COERCIBLE_TEXT.match(wanted) or wanted[:1] in "+-@":
        return wanted, "@"  # keep as text, e.g. LCCS_ID, "07:15:00" or "-"
    return wanted, None


class Sheet:
    """A region sheet read from the live workbook: values, formulas and positions."""

    def __init__(self, com_sheet, grid, formulas, header_row, columns):
        self.com = com_sheet
        self.name = com_sheet.Name
        self.grid = grid            # 1-based rows -> tuple of Value2 (index 0 = column A)
        self.formulas = formulas    # same shape, .Formula strings
        self.header_row = header_row
        self.columns = columns      # TRACKER_COLUMNS index -> sheet column (1-based) or None
        self.next_row = None
        self.writes = []            # (row, column, value, number_format)
        self.locks = []             # (row, locked_columns, unlocked_columns)

    def value(self, row, column):
        cells = self.grid.get(row)
        return cells[column - 1] if cells and column - 1 < len(cells) else None

    def formula(self, row, column):
        cells = self.formulas.get(row)
        return cells[column - 1] if cells and column - 1 < len(cells) else None


def read_sheet(com_sheet, find_layout):
    used = com_sheet.UsedRange
    last_row = max(used.Row + used.Rows.Count - 1, 2)
    last_column = max(used.Column + used.Columns.Count - 1, 2)
    block = com_sheet.Range(f"A1:{_column_letter(last_column)}{last_row}")
    values = block.Value2
    formulas = block.Formula
    grid = {index + 1: tuple(row) for index, row in enumerate(values)}
    formula_grid = {index + 1: tuple(row) for index, row in enumerate(formulas)}
    header_row, columns = find_layout(grid)
    return Sheet(com_sheet, grid, formula_grid, header_row, columns)


def apply_writes(sheet, owned_columns):
    """Write the collected cell changes into the live sheet, one cell at a time.

    Single-cell writes are used on purpose: a multi-cell write on a filtered sheet
    lands only in visible cells, and filters are shared with the team, so they stay on.
    """
    com = sheet.com
    protected = bool(com.ProtectContents)
    options = _protection_options(com) if protected else None
    if protected:
        com.Unprotect("")
    try:
        for row, column, value, number_format in sheet.writes:
            cell = com.Cells(row, column)
            if number_format:
                cell.NumberFormat = number_format
            if isinstance(value, str) and value.startswith("="):
                cell.Formula = value
            else:
                cell.Value2 = value
        for row, locked, unlocked in sheet.locks:
            for first, last in _runs(locked):
                com.Range(f"{_column_letter(first)}{row}:{_column_letter(last)}{row}").Locked = True
            for first, last in _runs(unlocked):
                com.Range(f"{_column_letter(first)}{row}:{_column_letter(last)}{row}").Locked = False
    finally:
        if protected:
            com.Protect("", **options)


class OnlineWorkbook:
    """Context manager: the online workbook open in a private hidden Excel, AutoSave off."""

    def __init__(self, url):
        self.url = url
        self.excel = None
        self.workbook = None
        self.pid = None
        self.save = False

    def __enter__(self):
        import pythoncom
        import win32com.client
        import win32process

        pythoncom.CoInitialize()
        try:
            self.excel = win32com.client.DispatchEx("Excel.Application")
            try:
                self.pid = win32process.GetWindowThreadProcessId(self.excel.Hwnd)[1]
            except Exception:
                self.pid = None
            self.excel.Visible = False
            self.excel.DisplayAlerts = False
            self.excel.ScreenUpdating = False
            self.excel.EnableEvents = False
            self.excel.AskToUpdateLinks = False
            self.workbook = self.excel.Workbooks.Open(self.url, UpdateLinks=0, AddToMru=False)
            if self.workbook.ReadOnly:
                raise CoauthorError("Excel opened the online workbook read-only; check the account signed in to Office.")
            if not str(self.workbook.FullName).lower().startswith("http"):
                raise CoauthorError("Excel opened a local copy instead of the online workbook.")
            self.workbook.AutoSaveOn = False
            # Recalculate once at the end, not after every cell (Calc has ~20,000 formula rows).
            self.excel.Calculation = XL_CALCULATION_MANUAL
        except CoauthorError:
            self.__exit__(None, None, None)
            raise
        except Exception as exc:
            self.__exit__(None, None, None)
            if "cannot access" in str(exc).lower() or "being used" in str(exc).lower():
                raise WorkbookBusyError(
                    "The workbook is open in the Excel app on this laptop, so the refresh cannot open it. "
                    "Close it there (or use Excel for the web)."
                ) from exc
            raise CoauthorError(f"Excel could not open the online workbook: {exc}") from exc
        return self

    def __exit__(self, exc_type, exc, tb):
        import pythoncom

        try:
            if self.workbook is not None:
                if self.save and exc_type is None:
                    self.excel.Calculation = XL_CALCULATION_AUTOMATIC
                    self.workbook.Save()
                self.workbook.Close(SaveChanges=bool(self.save and exc_type is None))
        except Exception as close_error:
            if exc_type is None:
                raise CoauthorError(f"Excel could not save the online workbook: {close_error}") from close_error
        finally:
            self.workbook = None
            if self.excel is not None:
                try:
                    self.excel.Quit()
                except Exception:
                    pass
                self.excel = None
            pythoncom.CoUninitialize()
            if self.pid:
                _stop_if_running(self.pid)
        return False
