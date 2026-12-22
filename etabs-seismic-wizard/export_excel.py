"""
export_excel.py - write the step results to an Excel workbook.

Used by: window.py ("Export Excel" button) and main.py --batch.
ETABS tables read: none (it only prints StepResults).
`shared` keys: none.

The workbook has:
    "Summary"       one row per step: step, status, key message; below it an "Inputs" block
                    with every value of shared["user_inputs"] (if given)
    one sheet per step: the result lines, the messages, then every detail table

    export_results_excel(results, "My model", "output/checks.xlsx", user_inputs)
"""

import datetime
import os

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from log_file import log
from wizard_runner import key_message, overall_status

# Fill colour (hex RGB) for each status cell.
STATUS_COLORS = {
    "PASS": "C6EFCE",      # green
    "NOTE": "DDEBF7",      # blue
    "WARN": "FFE699",      # amber
    "FAIL": "FFC7CE",      # red
    "BLOCK": "C00000",     # dark red (white text)
}

BOLD = Font(bold=True)
TITLE_FONT = Font(bold=True, size=14)
HEADER_FILL = PatternFill("solid", fgColor="D9D9D9")
MAX_COLUMN_WIDTH = 60

# Characters Excel does not allow in a sheet name.
ILLEGAL_SHEET_CHARACTERS = "[]:*?/\\"


# ============================================================================= main function
def export_results_excel(results, model_name, path, user_inputs=None):
    """Write all results (list of StepResult, None entries are skipped) to `path`.
    user_inputs: shared["user_inputs"], written in an "Inputs" block (None = left out)."""
    finished = _only_finished(results)
    workbook = openpyxl.Workbook()
    summary_sheet = workbook.active
    summary_sheet.title = "Summary"
    next_row = _write_summary_sheet(summary_sheet, finished, model_name)
    _write_inputs(summary_sheet, user_inputs, next_row + 1)
    set_column_widths(summary_sheet)

    used_sheet_names = ["Summary"]
    for result in finished:
        sheet_name = safe_sheet_name(result.title, used_sheet_names)
        used_sheet_names.append(sheet_name)
        step_sheet = workbook.create_sheet(sheet_name)
        _write_step_sheet(step_sheet, result)

    _make_folder_for(path)
    workbook.save(path)
    log(f"Excel report written: {path}", show=True)
    return path


def _only_finished(results):
    """Leave out the steps that have not run (None)."""
    finished = []
    for result in results:
        if result is not None:
            finished.append(result)
    return finished


def _make_folder_for(path):
    folder = os.path.dirname(os.path.abspath(path))
    os.makedirs(folder, exist_ok=True)


# ============================================================================= sheet names
def safe_sheet_name(title, used_names):
    """
    Excel sheet names: at most 31 characters, none of [ ] : * ? / \\ and no duplicates.
    "2 - Modal Results" stays "2 - Modal Results".
    """
    clean = ""
    for character in title:
        if character in ILLEGAL_SHEET_CHARACTERS:
            clean += "-"
        else:
            clean += character
    clean = clean.strip().strip("'")[:31] or "Step"

    name = clean
    number = 2
    while _name_is_used(name, used_names):
        ending = f" ({number})"
        name = clean[:31 - len(ending)] + ending
        number += 1
    return name


def _name_is_used(name, used_names):
    """Excel treats sheet names without caring about upper/lower case."""
    for used in used_names:
        if used.lower() == name.lower():
            return True
    return False


# ============================================================================= Summary sheet
def _write_summary_sheet(sheet, results, model_name):
    sheet["A1"] = "ETABS Helper for NSCP 2015 – Seismic"
    sheet["A1"].font = TITLE_FONT
    sheet["A2"] = f"Model: {model_name}"
    sheet["A3"] = f"Exported: {datetime.datetime.now():%Y-%m-%d %H:%M}"
    sheet["A4"] = "Overall status:"
    sheet["B4"] = overall_status(results)
    color_status_cell(sheet["B4"])

    header_row = 6
    _write_header_row(sheet, header_row, ["Step", "Status", "Key message"])
    row_number = header_row + 1
    for result in results:
        sheet.cell(row=row_number, column=1, value=result.title)
        status_cell = sheet.cell(row=row_number, column=2, value=result.status)
        color_status_cell(status_cell)
        sheet.cell(row=row_number, column=3, value=key_message(result))
        row_number += 1

    sheet.freeze_panes = sheet.cell(row=header_row + 1, column=1)
    return row_number


def _write_inputs(sheet, user_inputs, row_number):
    """The "Inputs" block: one row per user input (name, value). Nothing if user_inputs is None."""
    if user_inputs is None:
        return row_number
    sheet.cell(row=row_number, column=1, value="Inputs").font = BOLD
    row_number += 1
    _write_header_row(sheet, row_number, ["Input", "Value"])
    row_number += 1
    for name, value in user_inputs.items():
        sheet.cell(row=row_number, column=1, value=name)
        sheet.cell(row=row_number, column=2, value=excel_value(value))
        row_number += 1
    return row_number


# ============================================================================= one sheet per step
def _write_step_sheet(sheet, result):
    sheet["A1"] = result.title
    sheet["A1"].font = TITLE_FONT
    sheet["A2"] = "Status:"
    sheet["B2"] = result.status
    color_status_cell(sheet["B2"])

    row_number = 4
    row_number = _write_lines(sheet, result.lines, row_number)
    row_number = _write_messages(sheet, result.messages, row_number + 1)
    for table in result.tables:
        row_number = _write_detail_table(sheet, table, row_number + 1)
    if result.tables_used:
        sheet.cell(row=row_number + 1, column=1, value="ETABS tables used:").font = BOLD
        sheet.cell(row=row_number + 1, column=2, value=", ".join(result.tables_used))

    sheet.freeze_panes = "A4"
    set_column_widths(sheet)


def _write_lines(sheet, lines, row_number):
    """The key results table. Returns the next free row."""
    headers = ["Item", "Value", "Unit", "Limit", "Status"]
    _write_header_row(sheet, row_number, headers)
    row_number += 1
    for line in lines:
        sheet.cell(row=row_number, column=1, value=line["label"])
        sheet.cell(row=row_number, column=2, value=excel_value(line["value"]))
        sheet.cell(row=row_number, column=3, value=line["unit"])
        sheet.cell(row=row_number, column=4, value=excel_value(line["limit"]))
        status_cell = sheet.cell(row=row_number, column=5, value=line["status"])
        color_status_cell(status_cell)
        row_number += 1
    return row_number


def _write_messages(sheet, messages, row_number):
    """Messages: status in column A, sentence in column B. Returns the next free row."""
    if not messages:
        return row_number
    sheet.cell(row=row_number, column=1, value="Messages").font = BOLD
    row_number += 1
    for message in messages:
        status_cell = sheet.cell(row=row_number, column=1, value=message["status"])
        color_status_cell(status_cell)
        text_cell = sheet.cell(row=row_number, column=2, value=message["text"])
        text_cell.alignment = Alignment(wrap_text=False)
        row_number += 1
    return row_number


def _write_detail_table(sheet, table, row_number):
    """A detail table with its title above it. Returns the next free row."""
    sheet.cell(row=row_number, column=1, value=table["title"]).font = BOLD
    row_number += 1
    _write_header_row(sheet, row_number, table["headers"])
    row_number += 1
    for row in table["rows"]:
        for column_number, value in enumerate(row, start=1):
            cell = sheet.cell(row=row_number, column=column_number, value=excel_value(value))
            if isinstance(value, str) and value in STATUS_COLORS:
                color_status_cell(cell)
        row_number += 1
    return row_number


# ============================================================================= small formatting helpers
def _write_header_row(sheet, row_number, headers):
    for column_number, header in enumerate(headers, start=1):
        cell = sheet.cell(row=row_number, column=column_number, value=str(header))
        cell.font = BOLD
        cell.fill = HEADER_FILL


def excel_value(value):
    """Numbers stay numbers (so Excel can calculate with them); True/False become Yes/No."""
    if value is None:
        return None
    if isinstance(value, bool):
        return "Yes" if value else "No"
    if isinstance(value, (int, float)):
        return value
    return str(value)


def color_status_cell(cell):
    """Colour a cell that contains PASS / NOTE / WARN / FAIL / BLOCK."""
    color = STATUS_COLORS.get(str(cell.value))
    if color is None:
        return
    cell.fill = PatternFill("solid", fgColor=color)
    if cell.value == "BLOCK":
        cell.font = Font(bold=True, color="FFFFFF")
    else:
        cell.font = BOLD


def set_column_widths(sheet):
    """Make each column as wide as its longest text (but not wider than MAX_COLUMN_WIDTH)."""
    widths = {}
    for row in sheet.iter_rows():
        for cell in row:
            if cell.value is None or cell.row == 1:
                continue                      # the big title in row 1 may spill over
            length = len(str(cell.value))
            if length > widths.get(cell.column, 0):
                widths[cell.column] = length
    for column_number, width in widths.items():
        letter = get_column_letter(column_number)
        sheet.column_dimensions[letter].width = min(width + 2, MAX_COLUMN_WIDTH)
