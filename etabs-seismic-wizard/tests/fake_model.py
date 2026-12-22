"""
tests/fake_model.py - ONE pretend ETABS model for every test file.

Used by: tests/test_steps_00_05.py, tests/test_steps_06_11.py, tests/test_exports.py,
tests/test_etabs_tables.py.
ETABS tables read: none (the tables are typed in the test).  `shared` keys: none.

It has the same methods as EtabsModel (etabs_connect.py) and OfflineModel (offline_model.py),
so a step cannot tell the difference:

    model = FakeModel({"Story Drifts": [{"Story": "L2", "Output Case": "EX", "Drift": 0.001}]})
    model.read_raw("story drifts")       # table names are NOT case sensitive, like ETABS

    tables   : dict {table name: list of row dicts}
    combos   : list of load combination names (what combo_names() gives back)
    analysed : what analysis_has_run() gives back
"""


class FakeModel:
    """Same methods as EtabsModel / OfflineModel, with tables typed by hand."""

    def __init__(self, tables=None, combos=None, analysed=True, name="Fake model"):
        if tables is None:
            tables = {}
        if combos is None:
            combos = []
        self.tables = tables
        self.combos = combos
        self.analysed = analysed
        self.name = name
        self.shown_combos = []               # every combination asked for (added, like EtabsModel)
        self.closed = False

    def read_raw(self, table_name):
        """The rows of a table (any upper/lower case), or None if the table is not there."""
        for name, rows in self.tables.items():
            if name.lower() == table_name.lower():
                return rows
        return None

    def available_table_names(self):
        return list(self.tables.keys())

    def show_combos(self, combo_names):
        """ADD these combinations to the shown list (same rule as EtabsModel.show_combos)."""
        for name in combo_names:
            if name and name not in self.shown_combos:
                self.shown_combos.append(name)

    def combo_names(self):
        return list(self.combos)

    def analysis_has_run(self):
        return self.analysed

    def close(self):
        self.closed = True


def make_rows(headers, data):
    """make_rows(["A", "B"], [[1, 2], [3, 4]]) -> [{"A": 1, "B": 2}, {"A": 3, "B": 4}]"""
    rows = []
    for values in data:
        rows.append(dict(zip(headers, values)))
    return rows
