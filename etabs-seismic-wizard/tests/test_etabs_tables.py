"""
test_etabs_tables.py - tests for the shared helpers in etabs_tables.py, with MADE-UP rows.

Run:  python3 -m pytest -q tests
"""

import settings
from etabs_tables import (eccentricity_label, find_name, is_dead_load, is_live_load, largest_abs,
                          name_in_list, read_combo_factors, read_pier_sections,
                          section_cut_problems, seismic_strength_combos, select_rows,
                          value_for_name)
from fake_model import FakeModel


# ============================================================================= names
def test_find_name_is_not_case_sensitive():
    assert find_name(["EQX", "EQY"], "eqx") == "EQX"
    assert find_name(["EQX", "EQY"], "EX") is None


def test_name_in_list_and_value_for_name():
    assert name_in_list("specx", ["SpecX", "SpecY"]) is True
    assert name_in_list("SpecZ", ["SpecX", "SpecY"]) is False
    assert value_for_name({"SpecX": 1.2}, "SPECX") == 1.2
    assert value_for_name({"SpecX": 1.2}, "SpecY", 0.0) == 0.0


# ============================================================================= rows
DRIFT_ROWS = [
    {"Story": "L2", "Output Case": "EX", "Step Type": "Step By Step", "Step Number": 1.0,
     "Direction": "X", "Drift": 0.0010},
    {"Story": "L2", "Output Case": "EX", "Step Type": "Step By Step", "Step Number": 2.0,
     "Direction": "X", "Drift": -0.0014},
    {"Story": "l1", "Output Case": "ex", "Step Type": "Step By Step", "Step Number": 1.0,
     "Direction": "X", "Drift": 0.0008},
    {"Story": "L2", "Output Case": "SpecX", "Step Type": "Max", "Step Number": None,
     "Direction": "X", "Drift": 0.0020},
]


def test_select_rows_filters():
    assert len(select_rows(DRIFT_ROWS, case="EX")) == 3                  # lower-case "ex" matches
    assert len(select_rows(DRIFT_ROWS, case="EX", step_number=1)) == 2
    assert len(select_rows(DRIFT_ROWS, case="EX", story="L1")) == 1      # "l1" matches "L1"
    assert len(select_rows(DRIFT_ROWS, step_type="Max")) == 1


def test_select_rows_step_number_rule():
    # step_number=None means "any row" (the RS row has no Step Number)
    assert len(select_rows(DRIFT_ROWS, case="SpecX")) == 1
    # a given step_number only matches rows that HAVE that number
    assert select_rows(DRIFT_ROWS, case="SpecX", step_number=1) == []


def test_largest_abs():
    assert largest_abs(select_rows(DRIFT_ROWS, case="EX", story="L2"), "Drift") == 0.0014
    assert largest_abs([{"Drift": ""}, {"Drift": "text"}], "Drift") is None
    assert largest_abs([], "Drift") is None


# ============================================================================= load combinations
COMBO_ROWS = [
    {"Name": "_SCALED_SPECX", "Load Name": "SpecX", "SF": 1.2},
    {"Name": "U1", "Load Name": "DEAD", "SF": 1.4},
    {"Name": "U2", "Load Name": "DEAD", "SF": 1.2},
    {"Name": "", "Load Name": "LIVE", "SF": 0.5},
    {"Name": None, "Load Name": "EX", "SF": 1.0},
    {"Name": "U3", "Load Name": "SDL", "SF": 0.9},
    {"Name": "", "Load Name": "_SCALED_SPECX", "SF": -1.0},
    {"Name": "WIND1", "Load Name": "DEAD", "SF": 1.2},
    {"Name": "", "Load Name": "WX", "SF": 1.0},
    {"Name": "EONLY", "Load Name": "EX", "SF": 1.0},
]

SHARED = {
    "patterns": {"design_x": "EX", "design_y": "EY", "drift_x": "EX_DRIFT", "drift_y": ""},
    "rs_cases": {"x": "SpecX", "y": "SpecY"},
    "scaled_combos": {"design_x": "_SCALED_SPECX", "design_y": "", "drift_x": "", "drift_y": ""},
    "eccentricity_steps": {"EX": {1: "no e", 2: "+e", 3: "-e"}},
}


def test_read_combo_factors_carries_name_forward():
    factors = read_combo_factors(FakeModel({"Load Combination Definitions": COMBO_ROWS}))
    assert factors["U2"] == {"DEAD": 1.2, "LIVE": 0.5, "EX": 1.0}
    assert factors["U3"] == {"SDL": 0.9, "_SCALED_SPECX": -1.0}


def test_read_combo_factors_missing_table_gives_none():
    assert read_combo_factors(FakeModel({})) is None


def test_dead_and_live_names():
    assert is_dead_load("DEAD") and is_dead_load("sdl") and is_dead_load("SW_SLAB")
    assert not is_dead_load("LIVE")
    assert is_live_load("Live") and is_live_load("LL_ROOF")
    assert not is_live_load("DEAD")


def test_dead_load_words_come_from_settings(monkeypatch):
    monkeypatch.setattr(settings, "DEAD_LOAD_WORDS", ["PATAY"])
    monkeypatch.setattr(settings, "DEAD_LOAD_STARTS", [])
    assert is_dead_load("PATAY_1") is True
    assert is_dead_load("DEAD") is False


def test_seismic_strength_combos():
    factors = read_combo_factors(FakeModel({"Load Combination Definitions": COMBO_ROWS}))
    combos = seismic_strength_combos(factors, SHARED)
    # U2 (DEAD + EX) and U3 (SDL + scaled RS). Not: the scaled combo itself, U1 (no E),
    # WIND1 (no E), EONLY (no dead load)
    assert combos == ["U2", "U3"]
    assert seismic_strength_combos(None, SHARED) == []


# ============================================================================= piers
def test_read_pier_sections():
    rows = [{"Story": "L2", "Pier": "P1", "Width Bot": 4.0, "Thick Bot": 0.25},
            {"Story": "L2", "Pier": "P2", "Width Bot": "", "Thick Bot": 0.25}]
    sections = read_pier_sections(rows)
    assert sections == {("P1", "L2"): {"length_m": 4.0, "thickness_m": 0.25}}


# ============================================================================= section cuts
def story_force_row(story, V_kN, P_kN):
    return {"Story": story, "Output Case": "EX", "Step Number": 1, "Location": "Bottom",
            "VX": V_kN, "P": P_kN}


def test_section_cut_problems():
    rows = [story_force_row("L3", -100.0, 0.0),
            story_force_row("L2", -90.0, 0.0),      # shear drops going down -> problem
            story_force_row("L1", -300.0, 20.0)]    # |P| 20 > 0.05 x 300 = 15 -> problem
    assert section_cut_problems(rows, "EX", ["L3", "L2", "L1"], "x") == ["L2", "L1"]


def test_section_cut_no_problems():
    rows = [story_force_row("L2", -100.0, 1.0), story_force_row("L1", -200.0, 5.0)]
    assert section_cut_problems(rows, "EX", ["L2", "L1"], "x") == []


# ============================================================================= eccentricity
def test_eccentricity_label():
    assert eccentricity_label(SHARED, "ex", 2) == "+e"
    assert eccentricity_label(SHARED, "EY", 3.0) == "-e"       # falls back to 1/2/3 labels
    assert eccentricity_label(SHARED, "EX", 7) == "step 7"
