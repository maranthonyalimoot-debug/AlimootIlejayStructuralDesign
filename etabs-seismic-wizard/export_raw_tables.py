"""
export_raw_tables.py - save the ETABS tables the steps used, exactly as ETABS gave them.

Used by: window.py ("Export ETABS tables used" button) and main.py --batch.
ETABS tables read: every table named in result.tables_used (read again with etabs_tables.read_table).
`shared` keys: none.

Each table goes on its own sheet in the same layout as ETABS "Export to Excel":
    row 1:  TABLE:  Story Drifts
    row 2:  column names
    row 3:  units (left blank here - everything is kN, m, s)
    row 4+: data
So the file can be opened again with:   python main.py --offline that_file.xlsx

Why it is useful: anyone who checks your report can see the raw numbers behind it.
"""

import os

import openpyxl
from openpyxl.styles import Font

from etabs_tables import read_table
from export_excel import safe_sheet_name, set_column_widths
from log_file import log


def export_raw_tables(model, results, path):
    """Re-read every table the steps used and write them to `path`. Returns the list of table names."""
    table_names = tables_used_by(results)
    workbook = openpyxl.Workbook()
    workbook.remove(workbook.active)                 # start with no sheets

    used_sheet_names = []
    for table_name in table_names:
        rows = read_table(model, table_name, required=False)
        sheet_name = safe_sheet_name(table_name, used_sheet_names)
        used_sheet_names.append(sheet_name)
        _write_table_sheet(workbook.create_sheet(sheet_name), table_name, rows)

    if not table_names:
        sheet = workbook.create_sheet("No tables")
        sheet["A1"] = "No step has been run yet, so no ETABS tables were used."

    folder = os.path.dirname(os.path.abspath(path))
    os.makedirs(folder, exist_ok=True)
    workbook.save(path)
    log(f"Raw ETABS tables written: {path} ({len(table_names)} tables)", show=True)
    return table_names


def tables_used_by(results):
    """All table names in result.tables_used of every result, each name once, in order."""
    names = []
    for result in results:
        if result is None:
            continue
        for table_name in result.tables_used:
            if table_name not in names:
                names.append(table_name)
    return names


def column_names_of(rows):
    """The column names, in the order they first appear in the rows."""
    names = []
    for row in rows:
        for column in row:
            if column not in names:
                names.append(column)
    return names


def _write_table_sheet(sheet, table_name, rows):
    """One table in ETABS export layout (title, column names, units, data)."""
    columns = column_names_of(rows)
    sheet.cell(row=1, column=1, value=f"TABLE:  {table_name}").font = Font(bold=True)
    for column_number, column in enumerate(columns, start=1):
        sheet.cell(row=2, column=column_number, value=column).font = Font(bold=True)
    if not columns:
        # An empty row 2 would make the file unreadable for --offline, so write a note there.
        sheet.cell(row=2, column=1, value="(ETABS returned no rows for this table)")
    # row 3 = units, left blank on purpose
    row_number = 4
    for row in rows:
        for column_number, column in enumerate(columns, start=1):
            sheet.cell(row=row_number, column=column_number, value=row.get(column))
        row_number += 1
    sheet.freeze_panes = "A4"
    set_column_widths(sheet)
