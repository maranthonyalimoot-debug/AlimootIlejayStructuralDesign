"""
test_etabs_connect.py - tests for the low-level helpers in etabs_connect.py.

No ETABS needed: the "ETABS output" below is made-up tuples, shaped like what comtypes returns.

Run:  python3 -m pytest -q tests
"""

import pytest

from etabs_connect import find_field_list, looks_like_units_row, parse_csv_text, split_com_output


def test_split_com_output():
    arrays, single_values, return_code = split_com_output((["A", "B"], ("x", "y"), 2, 0))
    assert arrays == [["A", "B"], ["x", "y"]]
    assert single_values == [2]
    assert return_code == 0


def test_split_com_output_single_value_and_empty():
    assert split_com_output(0) == ([], [], 0)
    assert split_com_output(()) == ([], [], None)


def test_find_field_list_with_record_count():
    # like GetTableForDisplayArray: (version, field names, number of records, data, return code)
    arrays = [["Story", "Drift"], ["L2", 0.001, "L1", 0.002]]
    column_names, rows = find_field_list(arrays, [1, 2])
    assert column_names == ["Story", "Drift"]
    assert rows == [["L2", 0.001], ["L1", 0.002]]


def test_find_field_list_empty_table():
    column_names, rows = find_field_list([["Story", "Drift"], []], [0])
    assert column_names == ["Story", "Drift"]
    assert rows == []


def test_find_field_list_without_count_uses_text_list():
    column_names, rows = find_field_list([["A", "B", "C"], [1, 2, 3, 4, 5, 6]], [])
    assert column_names == ["A", "B", "C"]
    assert len(rows) == 2


def test_find_field_list_cannot_decide_raises():
    with pytest.raises(RuntimeError):
        find_field_list([[1, 2, 3], [1, 2, 3, 4, 5, 6, 7]], [])


def test_parse_csv_text_removes_title_and_units():
    text = "TABLE: Story Drifts\nStory,Output Case,Drift\n,,m\nL2,EX,0.001\nL1,EX\n"
    column_names, rows = parse_csv_text(text)
    assert column_names == ["Story", "Output Case", "Drift"]
    assert rows == [["L2", "EX", "0.001"], ["L1", "EX", ""]]     # short row padded


def test_looks_like_units_row():
    assert looks_like_units_row(["", "m", "kN"]) is True
    assert looks_like_units_row(["", "", ""]) is False
    assert looks_like_units_row(["L2", "m"]) is False


class _FakeDatabaseTables:
    """Answers GetAllFieldsInTable like comtypes does: (keys, titles, descriptions, units, importable, ret)."""
    def GetAllFieldsInTable(self, table_name, version, count, keys, titles, descriptions, units, importable):
        return (0, 3, ["Name", "XDir", "EccRatio"], ["Name", "X Dir?", "Ecc Ratio"],
                ["", "", ""], ["", "", ""], [True, True, True], 0)


class _FakeSapModel:
    DatabaseTables = _FakeDatabaseTables()


def test_live_column_keys_are_translated_to_titles():
    # The live API gives keys like "XDir"; the steps need the titles shown in ETABS ("X Dir?").
    from etabs_connect import EtabsModel
    model = EtabsModel.__new__(EtabsModel)          # skip __init__ (no ETABS here)
    model.sap_model = _FakeSapModel()
    titles = model._column_titles("Load Pattern Definitions - Auto Seismic - UBC 97",
                                  ["Name", "XDir", "EccRatio", "Unknown"])
    assert titles == ["Name", "X Dir?", "Ecc Ratio", "Unknown"]
