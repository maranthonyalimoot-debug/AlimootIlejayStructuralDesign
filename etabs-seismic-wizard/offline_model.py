"""
offline_model.py - pretend to be ETABS, using tables exported to Excel.

Used by: main.py --offline, and the tests.
ETABS tables read: every "TABLE: ..." sheet in the Excel file(s).  `shared` keys: none.

Why: you can run and debug every step at home, without ETABS open (or without a license).

How to make the Excel file in ETABS:
    File > Export > ETABS Tables to Excel  (select the tables, keep "kN, m" units)
ETABS writes one sheet per table:
    row 1:  TABLE:  Story Drifts       <- the table name
    row 2:  column names
    row 3:  units
    row 4+: data
You can pass one .xlsx file, or a folder with several .xlsx files.

The OfflineModel has the same methods as EtabsModel, so the steps cannot tell the difference.
"""

import os

import openpyxl

from log_file import log


class OfflineModel:
    """Tables read from ETABS Excel exports instead of the running program."""

    def __init__(self, path):
        self.name = os.path.basename(path.rstrip("/\\")) + " (offline)"
        self._tables = {}                     # lower-case table name -> list of row dicts
        self._display_names = {}              # lower-case table name -> name as written
        for file_path in self._excel_files(path):
            self._load_workbook(file_path)
        log(f"Offline model: {path} ({len(self._tables)} tables)")

    def _excel_files(self, path):
        if os.path.isdir(path):
            names = sorted(os.listdir(path))
            files = []
            for name in names:
                if name.lower().endswith(".xlsx") and not name.startswith("~$"):   # "~$" = Excel lock file
                    files.append(os.path.join(path, name))
            return files
        if os.path.isfile(path):
            return [path]
        raise RuntimeError(f"Offline tables not found: {path}")

    def _load_workbook(self, file_path):
        workbook = openpyxl.load_workbook(file_path, read_only=True, data_only=True)
        for sheet in workbook.worksheets:
            rows = list(sheet.iter_rows(values_only=True))
            if not rows or not str(rows[0][0] or "").startswith("TABLE:"):
                continue                                     # not an ETABS table sheet
            table_name = str(rows[0][0]).replace("TABLE:", "").strip()
            column_names = []
            for name in rows[1]:
                column_names.append("" if name is None else str(name))
            data_rows = rows[3:]                             # skip title, column names, units
            table = []
            for row in data_rows:
                if all(value is None for value in row):
                    continue
                table.append(dict(zip(column_names, row)))
            self._tables[table_name.lower()] = table
            self._display_names[table_name.lower()] = table_name
        workbook.close()

    # ------------------------------------------------------------------ same methods as EtabsModel
    def available_table_names(self):
        return list(self._display_names.values())

    def read_raw(self, table_name):
        return self._tables.get(table_name.lower())

    def show_combos(self, combo_names):
        pass          # an export already contains whatever combinations were selected

    def combo_names(self):
        rows = self.read_raw("Load Combination Definitions") or []
        names = []
        for row in rows:
            name = row.get("Name")
            if name and name not in names:
                names.append(name)
        return names

    def analysis_has_run(self):
        return self.read_raw("Base Reactions") is not None

    def close(self):
        pass
