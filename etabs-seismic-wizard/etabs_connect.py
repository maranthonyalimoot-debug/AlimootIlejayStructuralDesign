"""
etabs_connect.py - talk to the ETABS program that is open on your computer.

Used by: main.py (creates an EtabsModel), etabs_tables.py (reads tables through it).
ETABS tables read: any table a step asks for (read_raw).  `shared` keys: none.

Most of the low-level code here is taken from the previous working script (etabs-lateral-checks.py),
cleaned up and commented. ETABS v23, through the "comtypes" package (Windows only).

What the EtabsModel can do:
    model = EtabsModel()                  attach to the running ETABS, switch units to kN-m
    rows  = model.read_raw("Story Drifts") a list of rows, each row a dict {column name: value}
    model.show_combos(["_SCALED_SPECX"])   ADD load combinations to the result tables
    model.close()                          put your own ETABS units back

The wizard only READS the model. The only things it changes are the display units (restored on
close) and which cases/combinations are selected for display in the tables.
"""

import os
import tempfile

import settings
from log_file import log


# ============================================================================= low-level helpers
def split_com_output(result):
    """
    comtypes gives back ETABS output as one tuple: (array, array, ..., number, ..., return_code).
    This splits it into: arrays (lists), single values, and the return code (always last).
    Return code 0 means ETABS says "OK".
        split_com_output((["A", "B"], 2, 0))  -> ([["A", "B"]], [2], 0)
    """
    if not isinstance(result, (list, tuple)):
        result = [result]
    result = list(result)
    if not result:
        return [], [], None
    return_code = result[-1]
    arrays = []
    single_values = []
    for item in result[:-1]:
        if isinstance(item, (list, tuple)):
            arrays.append(list(item))
        else:
            single_values.append(item)
    return arrays, single_values, return_code


def _record_counts(single_values):
    """The whole numbers among the single values (ETABS gives the number of records there)."""
    counts = []
    for value in single_values:
        if isinstance(value, int) and not isinstance(value, bool):
            counts.append(value)
    return counts


def _longest_array(arrays):
    """The longest list (the table data is always the longest one). [] if there are none."""
    longest = []
    for array in arrays:
        if len(array) > len(longest):
            longest = array
    return longest


def _first_non_empty(arrays):
    for array in arrays:
        if array:
            return array
    return []


def _all_text(array):
    for value in array:
        if not isinstance(value, str):
            return False
    return True


def _pick_column_names(arrays, data, record_counts):
    """
    The column-name list: a list (not the data) whose length x number of records = data length.
    If no record count fits, take an all-text list whose length divides the data length.
    None if nothing fits.
    """
    by_count = None
    by_text = None
    for array in arrays:
        if array is data or not array:
            continue
        for count in record_counts:
            if count and len(array) * count == len(data):
                by_count = array
        if by_text is None and data and len(data) % len(array) == 0 and _all_text(array):
            by_text = array
    if by_count is not None:
        return by_count
    return by_text


def _cut_into_rows(data, width):
    """[a, b, c, d] with width 2 -> [[a, b], [c, d]]"""
    rows = []
    for start in range(0, len(data), width):
        rows.append(data[start:start + width])
    return rows


def find_field_list(arrays, single_values):
    """
    GetTableForDisplayArray returns the column names and the table data as two flat lists.
    Find which list is the column names and cut the data into rows.
    Returns (column_names, rows) where rows is a list of lists.
        find_field_list([["Story", "Drift"], ["L2", 0.001, "L1", 0.002]], [2])
            -> (["Story", "Drift"], [["L2", 0.001], ["L1", 0.002]])
    """
    record_counts = _record_counts(single_values)
    if record_counts and record_counts[-1] == 0:          # the table exists but is empty
        return _first_non_empty(arrays), []

    data = _longest_array(arrays)
    column_names = _pick_column_names(arrays, data, record_counts)
    if column_names is None:
        if not data:
            return [], []
        raise RuntimeError("Could not tell which list ETABS returned as the column names.")
    return column_names, _cut_into_rows(data, len(column_names))


def _non_blank_csv_lines(text):
    """CSV text -> list of rows (lists of cells), without completely blank rows."""
    import csv
    import io

    lines = []
    for row in csv.reader(io.StringIO(text)):
        for cell in row:
            if cell.strip():
                lines.append(row)
                break
    return lines


def _pad_or_cut(row, width):
    """Make a row exactly `width` cells long (blank cells added at the end, extra cells cut)."""
    padded = list(row) + [""] * width
    return padded[:width]


def parse_csv_text(text):
    """
    Turn ETABS CSV text into (column_names, rows). Removes the title line and the units line.
        "TABLE: Story Drifts\nStory,Drift\n,\nL2,0.001\n" -> (["Story", "Drift"], [["L2", "0.001"]])
    """
    lines = _non_blank_csv_lines(text)
    while lines and len(lines[0]) <= 1:                   # "TABLE: ..." title line
        lines.pop(0)
    if not lines:
        return [], []
    column_names = lines[0]
    data_lines = lines[1:]
    if data_lines and looks_like_units_row(data_lines[0]):
        data_lines = data_lines[1:]
    rows = []
    for row in data_lines:
        rows.append(_pad_or_cut(row, len(column_names)))
    return column_names, rows


UNIT_WORDS = ["", "m", "mm", "kn", "kn-m", "kn/m", "ton", "sec", "s", "kn-s²/m", "kn-s2/m", "kpa", "1/m"]


def looks_like_units_row(row):
    """True for a row like ['', '', 'm', 'kN', ...] (only blanks and unit words, not all blank)."""
    has_a_word = False
    for cell in row:
        word = str(cell).strip().lower()
        if word not in UNIT_WORDS:
            return False
        if word != "":
            has_a_word = True
    return has_a_word


# ============================================================================= the model object
class EtabsModel:
    """The running ETABS model. Create it once; call close() at the end."""

    def __init__(self):
        self.sap_model = self._attach()
        self.name = self._model_file_name()
        self._original_units = self.sap_model.GetPresentUnits()
        self._cache = {}
        self._shown_combos = []                 # every combination asked for so far (see show_combos)
        try:
            return_code = self.sap_model.SetPresentUnits(settings.ETABS_UNITS_KN_M_C)
            log(f"SetPresentUnits(kN, m, C) returned {return_code}")
            self._select_everything_for_display()          # first: tables only list selected cases
            self._table_names = self._read_available_table_names()
        except Exception:
            self.close()                        # give the user's units back before stopping
            raise
        log(f"Connected to ETABS model: {self.name}")
        log(f"ETABS has {len(self._table_names)} tables available")

    # ------------------------------------------------------------------ connect / disconnect
    def _attach(self):
        """Attach to the ETABS window that is already open."""
        try:
            import comtypes.client
        except ImportError:
            raise RuntimeError("The 'comtypes' package is missing. Run:  pip install comtypes")

        try:
            helper = comtypes.client.CreateObject("ETABSv1.Helper")
            import comtypes.gen.ETABSv1 as etabs_v1
            helper = helper.QueryInterface(etabs_v1.cHelper)
            etabs = helper.GetObject("CSI.ETABS.API.ETABSObject")
        except Exception:
            etabs = comtypes.client.GetActiveObject("CSI.ETABS.API.ETABSObject")
        if etabs is None:
            raise RuntimeError("Could not attach to ETABS. Open ETABS with your analysed model first.")
        return etabs.SapModel

    def _model_file_name(self):
        try:
            file_name = self.sap_model.GetModelFilename(True)
            if isinstance(file_name, (list, tuple)):
                file_name = file_name[0]
            return file_name or "ETABS model"
        except Exception:
            return "ETABS model"

    def close(self):
        """Put the user's own ETABS units back."""
        try:
            return_code = self.sap_model.SetPresentUnits(self._original_units)
            log(f"ETABS units restored (return code {return_code})")
        except Exception as error:
            log(f"Could not restore ETABS units: {error}")

    # ------------------------------------------------------------------ what to show in the tables
    def _read_available_table_names(self):
        arrays, _, return_code = split_com_output(
            self.sap_model.DatabaseTables.GetAvailableTables(0, [], [], []))
        log(f"GetAvailableTables returned {return_code}")
        if not arrays:
            return []
        return arrays[0]

    def available_table_names(self):
        return list(self._table_names)

    def _name_list(self, api_object):
        try:
            arrays, _, return_code = split_com_output(api_object.GetNameList(0, []))
        except Exception as error:
            log(f"GetNameList failed: {error}")
            return []
        log(f"GetNameList returned {return_code}")
        if not arrays:
            return []
        return arrays[0]

    def _select_everything_for_display(self):
        """Result tables only contain the cases that are 'selected for display'. Select all
        load patterns and load cases, and no combinations yet (see show_combos)."""
        tables = self.sap_model.DatabaseTables
        code = tables.SetLoadPatternsSelectedForDisplay(self._name_list(self.sap_model.LoadPatterns))
        log(f"SetLoadPatternsSelectedForDisplay returned {code}")
        code = tables.SetLoadCasesSelectedForDisplay(self._name_list(self.sap_model.LoadCases))
        log(f"SetLoadCasesSelectedForDisplay returned {code}")
        code = tables.SetLoadCombinationsSelectedForDisplay([])
        log(f"SetLoadCombinationsSelectedForDisplay([]) returned {code}")

    def show_combos(self, combo_names):
        """
        Make these load combinations appear in result tables. The names are ADDED to the ones
        asked for before (one step asking for its combos does not hide another step's combos).
        """
        for name in combo_names:
            if name and name not in self._shown_combos:
                self._shown_combos.append(name)
        code = self.sap_model.DatabaseTables.SetLoadCombinationsSelectedForDisplay(list(self._shown_combos))
        self._cache = {}          # results change, so forget tables read before
        log(f"Combinations shown in tables: {', '.join(self._shown_combos) or '(none)'} (return code {code})")

    def combo_names(self):
        return self._name_list(self.sap_model.RespCombo)

    def analysis_has_run(self):
        """True if at least one load case has finished running (ETABS status 4 = finished)."""
        try:
            arrays, _, return_code = split_com_output(self.sap_model.Analyze.GetCaseStatus(0, [], []))
        except Exception as error:
            log(f"GetCaseStatus failed: {error}")
            return False
        log(f"GetCaseStatus returned {return_code}")
        if len(arrays) < 2:
            return False
        for status in arrays[1]:
            if status == 4:
                return True
        return False

    # ------------------------------------------------------------------ reading a table
    def read_raw(self, table_name):
        """
        Read one ETABS table. Returns a list of rows (each a dict {column: text}),
        or None if this ETABS has no table with that name.
        """
        if table_name in self._cache:
            return self._cache[table_name]
        exact_name = self._exact_table_name(table_name)
        if exact_name is None:
            return None
        column_keys, rows = self._read_table_any_way(exact_name)
        column_names = self._column_titles(exact_name, column_keys)
        table = []
        for row in rows:
            table.append(dict(zip(column_names, row)))
        self._cache[table_name] = table
        return table

    def _column_titles(self, table_name, column_keys):
        """
        The API gives column KEYS (e.g. "XDir", "EccRatio"), but the steps use the column TITLES
        you see in ETABS and in Excel exports (e.g. "X Dir?", "Ecc Ratio"). Translate keys to titles.
        A key without a known title is kept as it is.
        """
        key_to_title = self._read_field_titles(table_name)
        titles = []
        for key in column_keys:
            titles.append(key_to_title.get(key, key))
        return titles

    def _read_field_titles(self, table_name):
        """{column key: column title} from DatabaseTables.GetAllFieldsInTable. {} if it fails."""
        try:
            result = self.sap_model.DatabaseTables.GetAllFieldsInTable(table_name, 0, 0, [], [], [], [], [])
            arrays, _, return_code = split_com_output(result)
        except Exception as error:
            log(f"GetAllFieldsInTable('{table_name}') failed: {error}")
            return {}
        if len(arrays) < 2:
            log(f"GetAllFieldsInTable('{table_name}') returned {return_code} with no field list")
            return {}
        field_keys = arrays[0]                      # e.g. "XDir"
        field_titles = arrays[1]                    # e.g. "X Dir?"
        key_to_title = {}
        for key, title in zip(field_keys, field_titles):
            key_to_title[key] = title or key
        return key_to_title

    def _exact_table_name(self, table_name):
        """ETABS table names are matched without caring about upper/lower case."""
        for name in self._table_names:
            if name.lower() == table_name.lower():
                return name
        return None

    def _read_table_any_way(self, table_name):
        """Some ETABS builds refuse one call or another: try the array call, then CSV text,
        then a CSV file. Each _try_... returns (column_names, rows) or None, and adds to `attempts`."""
        attempts = []
        table = self._try_array_call(table_name, attempts)
        if table is None:
            table = self._try_csv_string_call(table_name, attempts)
        if table is None:
            table = self._try_csv_file_call(table_name, attempts)
        if table is None:
            raise RuntimeError(f"ETABS refused to give table '{table_name}'. Tried: " + "; ".join(attempts))
        return table

    def _try_array_call(self, table_name, attempts):
        """DatabaseTables.GetTableForDisplayArray, with group "All" and then ""."""
        tables = self.sap_model.DatabaseTables
        for group in ("All", ""):
            try:
                result = tables.GetTableForDisplayArray(table_name, [], group, 0, [], 0, [])
            except Exception as error:
                attempts.append(f"array call (group '{group}') failed: {error}")
                continue
            arrays, single_values, return_code = split_com_output(result)
            log(f"GetTableForDisplayArray('{table_name}', group '{group}') returned {return_code}")
            if return_code in (0, None):
                return find_field_list(arrays, single_values)
            attempts.append(f"array call (group '{group}') returned {return_code}")
        return None

    def _csv_text_in(self, result):
        """The CSV text inside a GetTableForDisplayCSVString result (a string with a new line)."""
        for item in result[:-1]:
            if isinstance(item, str) and "\n" in item:
                return item
        return None

    def _try_csv_string_call(self, table_name, attempts):
        """DatabaseTables.GetTableForDisplayCSVString, with group "All" and then ""."""
        tables = self.sap_model.DatabaseTables
        for group in ("All", ""):
            try:
                result = list(tables.GetTableForDisplayCSVString(table_name, [], group, 0, ""))
            except Exception as error:
                attempts.append(f"CSV call (group '{group}') failed: {error}")
                continue
            return_code = result[-1] if result else None
            log(f"GetTableForDisplayCSVString('{table_name}', group '{group}') returned {return_code}")
            text = self._csv_text_in(result)
            if return_code in (0, None) and text:
                return parse_csv_text(text)
            attempts.append(f"CSV call (group '{group}') returned {return_code}")
        return None

    def _try_csv_file_call(self, table_name, attempts):
        """DatabaseTables.GetTableForDisplayCSVFile into a temporary file, then read the file."""
        csv_path = os.path.join(tempfile.gettempdir(), f"etabs_wizard_{os.getpid()}.csv")
        try:
            result = self.sap_model.DatabaseTables.GetTableForDisplayCSVFile(table_name, [], "All", 0, csv_path)
            return_code = result[-1] if isinstance(result, (list, tuple)) else result
            log(f"GetTableForDisplayCSVFile('{table_name}') returned {return_code}")
            if return_code in (0, None) and os.path.exists(csv_path):
                with open(csv_path, encoding="utf-8-sig", errors="replace") as csv_file:
                    return parse_csv_text(csv_file.read())
            attempts.append(f"CSV file call returned {return_code}")
        except Exception as error:
            attempts.append(f"CSV file call failed: {error}")
        finally:
            if os.path.exists(csv_path):
                os.remove(csv_path)
        return None
