"""
tests/test_steps_06_11.py - tests for steps 6 to 11 with tiny MADE-UP tables.

A FakeModel (tests/fake_model.py) stands in for ETABS: it just hands back the small tables
written below. All numbers are simple hand-calc examples (not from a real project).

Run:  python3 -m pytest -q tests
"""

import pytest

import settings
import step_06_rs_scaling
import step_07_drift
import step_08_pdelta
import step_09_redundancy
import step_10_wall_cracking
import step_11_load_combinations
import wizard_runner
from etabs_tables import TableMissing
from fake_model import FakeModel


# ----------------------------------------------------------------------------- made-up data
# 2 stories, 3 m each, R = 5 (so 0.7R = 3.5). Static V design 1000 kN, drift 700 kN.
def make_shared(is_irregular=True):
    return {
        "user_inputs": {"wall_cracking_stress_kPa": 1000.0, "ground_floor_area_m2": 100.0,
                        "structural_system": "Bearing wall"},
        "stories_top_down": [
            {"name": "S2", "height_m": 3.0, "elevation_m": 6.0},
            {"name": "S1", "height_m": 3.0, "elevation_m": 3.0},
            {"name": "BASE", "height_m": 0.0, "elevation_m": 0.0},
        ],
        "story_height_m": {"S2": 3.0, "S1": 3.0, "BASE": 0.0},
        "story_elevation_m": {"S2": 6.0, "S1": 3.0, "BASE": 0.0},
        "seismic_stories": ["S2", "S1"],
        "base_story": "BASE",
        "hn_m": 6.0,
        "patterns": {"design_x": "EX", "design_y": "EY", "drift_x": "EX_DRIFT", "drift_y": ""},
        "rs_cases": {"x": "SpecX", "y": "SpecY"},
        "scaled_combos": {"design_x": "_SCALED_SPECX", "design_y": "_SCALED_SPECY",
                          "drift_x": "_SCALED_SPECX_DRIFT", "drift_y": ""},
        "eccentricity_steps": {"EX": {1: "no e", 2: "+e", 3: "-e"},
                               "EX_DRIFT": {1: "no e", 2: "+e", 3: "-e"},
                               "EY": {1: "no e", 2: "+e", 3: "-e"}},
        "story_mass_ton": {"S2": 10.0, "S1": 10.0},
        "period_T_x": 0.5, "period_T_y": 0.5,      # T < 0.7 s -> limit 0.025
        "seismic_params": {"R": 5.0, "Ca": 0.4, "I": 1.0},
        "static_V_design_x": 1000.0, "static_V_design_y": 1000.0,
        "static_V_drift_x": 700.0, "static_V_drift_y": 700.0,
        # raw ETABS base shear per step (step 4). EX_DRIFT carries 0.7R: 700 x 3.5 = 2450 kN
        "etabs_base_shear_kN": {"EX": {1: 1000.0, 2: 1000.0, 3: 1000.0},
                                "EX_DRIFT": {1: 2450.0, 2: 2450.0, 3: 2450.0},
                                "EY": {1: 1000.0, 2: 1000.0, 3: 1000.0}},
        "is_irregular": is_irregular,
        "dynamic_required": True,
    }


def base_reactions():
    return [
        {"Output Case": "SpecX", "Step Type": "Max", "FX": 800.0, "FY": 50.0},
        {"Output Case": "SpecY", "Step Type": "Max", "FX": 50.0, "FY": 1000.0},
        {"Output Case": "EX", "Step Type": "Step By Step", "Step Number": 1, "FX": -1000.0},
        {"Output Case": "EX_DRIFT", "Step Type": "Step By Step", "Step Number": 1, "FX": -2450.0},
        {"Output Case": "EX_DRIFT", "Step Type": "Step By Step", "Step Number": 2, "FX": -2450.0},
        {"Output Case": "EX_DRIFT", "Step Type": "Step By Step", "Step Number": 3, "FX": -2450.0},
        {"Output Case": "EY", "Step Type": "Step By Step", "Step Number": 1, "FY": -1000.0},
        {"Output Case": "_SCALED_SPECX", "Step Type": "Max", "FX": 960.0},
        {"Output Case": "_SCALED_SPECY", "Step Type": "Max", "FY": 950.0},
        {"Output Case": "_SCALED_SPECX_DRIFT", "Step Type": "Max", "FX": 2450.0},
    ]


def combo_definitions():
    # "Name" only on the first row of each combination (like ETABS v23)
    return [
        {"Name": "_SCALED_SPECX", "Load Name": "SpecX", "SF": 1.2},
        {"Name": "_SCALED_SPECY", "Load Name": "SpecY", "SF": 0.95},
        {"Name": "_SCALED_SPECX_DRIFT", "Load Name": "SpecX", "SF": 3.0625},   # 0.875 x 3.5
        {"Name": "_SCALED_SPECXY", "Load Name": "SpecX", "SF": 1.0},
        {"Name": None, "Load Name": "SpecY", "SF": 1.0},
        {"Name": "U1", "Load Name": "DEAD", "SF": 1.4},
        {"Name": "U2", "Load Name": "DEAD", "SF": 1.2},
        {"Name": "", "Load Name": "LIVE", "SF": 0.5},
        {"Name": "", "Load Name": "EX", "SF": 1.0},
        {"Name": "U3", "Load Name": "DEAD", "SF": 0.9},
        {"Name": "", "Load Name": "EX", "SF": -1.0},
        {"Name": "U4", "Load Name": "DEAD", "SF": 1.2},
        {"Name": "", "Load Name": "EY", "SF": 1.0},
        {"Name": "U5", "Load Name": "DEAD", "SF": 0.9},
        {"Name": "", "Load Name": "EY", "SF": -1.0},
    ]


def messages_with(result, status):
    texts = []
    for message in result.messages:
        if message["status"] == status:
            texts.append(message["text"])
    return texts


def any_text_has(texts, words):
    for text in texts:
        if words in text:
            return True
    return False


def table_as_dicts(table):
    """Turn a result table into a list of {header: value} dicts (easier to read in a test)."""
    rows = []
    for row in table["rows"]:
        rows.append(dict(zip(table["headers"], row)))
    return rows


def lines_by_label(result):
    lines = {}
    for line in result.lines:
        lines[line["label"]] = line
    return lines


# ----------------------------------------------------------------------------- step 6
def test_rs_scaling_irregular():
    model = FakeModel({"Base Reactions": base_reactions(),
                       "Load Combination Definitions": combo_definitions()})
    shared = make_shared(is_irregular=True)
    result = step_06_rs_scaling.run(model, shared)
    scaling = shared["rs_scaling"]
    # Design X: 800 x 1.2 / 1000 = 96 %; factor for 100 % = 1000 / 800 = 1.25
    assert round(scaling["design_x"]["percent_of_static"], 1) == 96.0
    assert round(scaling["design_x"]["factor_needed_100"], 4) == 1.25
    assert scaling["design_x"]["includes_0_7R"] is False
    # Drift X: ratio = 3.0625 x 800 / 700 = 3.5 = 0.7R -> includes 0.7R
    #          3.0625 / 3.5 = 0.875 -> 800 x 0.875 / 700 = 100 %
    assert scaling["drift_x"]["includes_0_7R"] is True
    assert round(scaling["drift_x"]["percent_of_static"], 1) == 100.0
    assert round(scaling["drift_x"]["factor_needed_100"], 4) == 3.0625   # 700/800 x 3.5
    assert result.status == "WARN"
    assert any_text_has(messages_with(result, "WARN"), "BELOW CODE MINIMUM (100% for irregular)")
    assert any_text_has(messages_with(result, "NOTE"), "_SCALED_SPECXY")


def test_rs_scaling_one_srss_combo_for_both_directions():
    # _SCALED_SPECXY = 1.0 SpecX SRSS 1.1 SpecY, picked for design X and design Y.
    rows = combo_definitions()
    rows[4] = {"Name": None, "Load Name": "SpecY", "SF": 1.1}         # 2nd row of _SCALED_SPECXY
    model = FakeModel({"Base Reactions": base_reactions(), "Load Combination Definitions": rows})
    shared = make_shared()
    shared["scaled_combos"]["design_x"] = "_SCALED_SPECXY"
    shared["scaled_combos"]["design_y"] = "_SCALED_SPECXY"
    result = step_06_rs_scaling.run(model, shared)
    assert shared["rs_scaling"]["design_x"]["factor_now"] == 1.0                 # factor on SpecX
    assert shared["rs_scaling"]["design_y"]["factor_now"] == 1.1                 # factor on SpecY
    assert "SRSS" in shared["rs_scaling"]["design_x"]["factor_basis"]
    assert not any_text_has(messages_with(result, "NOTE"), "not checked here")


def test_rs_scaling_srss_combo_without_table_is_not_estimated():
    # V_combo / V_RS would be too high for an SRSS combination, so no estimate is made.
    model = FakeModel({"Base Reactions": base_reactions()})
    shared = make_shared()
    shared["scaled_combos"]["design_x"] = "_SCALED_SPECXY"
    shared["scaled_combos"]["design_y"] = "_SCALED_SPECXY"
    step_06_rs_scaling.run(model, shared)
    assert shared["rs_scaling"]["design_x"]["factor_now"] is None
    assert "SRSS" in shared["rs_scaling"]["design_x"]["factor_basis"]


def test_rs_drift_combo_without_0_7R():
    rows = combo_definitions()
    rows[2] = {"Name": "_SCALED_SPECX_DRIFT", "Load Name": "SpecX", "SF": 0.875}
    model = FakeModel({"Base Reactions": base_reactions(), "Load Combination Definitions": rows})
    shared = make_shared()
    step_06_rs_scaling.run(model, shared)
    # ratio = 0.875 x 800 / 700 = 1.0, far from 0.7R = 3.5 -> no 0.7R
    assert shared["rs_scaling"]["drift_x"]["includes_0_7R"] is False
    assert round(shared["rs_scaling"]["drift_x"]["factor_needed_100"], 4) == 0.875


def test_rs_scaling_regular_90_percent_is_a_note():
    model = FakeModel({"Base Reactions": base_reactions(),
                       "Load Combination Definitions": combo_definitions()})
    result = step_06_rs_scaling.run(model, make_shared(is_irregular=False))
    # Design Y: 1000 x 0.95 / 1000 = 95 % -> NOTE for a regular building
    notes = messages_with(result, "NOTE")
    assert any_text_has(notes, "90% is permitted")
    assert result.status != "BLOCK"


def test_rs_scaling_without_combo_table_estimates_factor():
    model = FakeModel({"Base Reactions": base_reactions()})
    shared = make_shared()
    result = step_06_rs_scaling.run(model, shared)
    assert round(shared["rs_scaling"]["design_x"]["factor_now"], 4) == 1.2     # 960 / 800
    assert result.status == "WARN"


def test_rs_scaling_names_not_case_sensitive():
    shared = make_shared()
    shared["rs_cases"] = {"x": "specx", "y": "SPECY"}
    shared["scaled_combos"]["design_x"] = "_scaled_specx"
    model = FakeModel({"Base Reactions": base_reactions(),
                       "Load Combination Definitions": combo_definitions()})
    step_06_rs_scaling.run(model, shared)
    assert shared["rs_scaling"]["design_x"]["factor_now"] == 1.2


def test_rs_missing_blocks_only_when_dynamic_required():
    model = FakeModel({"Base Reactions": [], "Load Combination Definitions": combo_definitions()})
    shared = make_shared()
    assert step_06_rs_scaling.run(model, shared).status == "BLOCK"
    shared = make_shared()
    shared["dynamic_required"] = False
    result = step_06_rs_scaling.run(model, shared)
    assert result.status == "NOTE"
    assert any_text_has(messages_with(result, "NOTE"), "static procedure is permitted")


def test_rs_missing_combo_message_says_what_to_do():
    shared = make_shared()
    shared["scaled_combos"]["design_y"] = ""
    model = FakeModel({"Base Reactions": base_reactions(),
                       "Load Combination Definitions": combo_definitions()})
    result = step_06_rs_scaling.run(model, shared)
    warns = messages_with(result, "WARN")
    assert any_text_has(warns, "named '_SCALED_SPECY'")
    assert not any_text_has(warns, "drop-down")


# ----------------------------------------------------------------------------- step 7
def drift_rows(ex_drift_s2, story_s2="S2"):
    rows = []
    for step in (1, 2, 3):
        rows.append({"Story": story_s2, "Output Case": "EX_DRIFT", "Step Number": step,
                     "Direction": "X", "Drift": ex_drift_s2})
        rows.append({"Story": "S1", "Output Case": "EX_DRIFT", "Step Number": step,
                     "Direction": "X", "Drift": 0.010})
        # EY design pattern (no drift pattern in Y): V_ETABS = V_static = 1000 kN
        # -> dM/h = 0.002 x 3.5 x 1000 / 1000 = 0.007
        for story in ("S2", "S1"):
            rows.append({"Story": story, "Output Case": "EY", "Step Number": step,
                         "Direction": "Y", "Drift": 0.002})
    rows.append({"Story": "S2", "Output Case": "_SCALED_SPECX_DRIFT", "Step Type": "Max",
                 "Direction": "X", "Drift": 0.020})
    rows.append({"Story": "S2", "Output Case": "_SCALED_SPECY", "Step Type": "Max",
                 "Direction": "Y", "Drift": 0.004})    # dM = 3.5 x 0.004 = 0.014
    return rows


def shared_after_step_6():
    shared = make_shared()
    model = FakeModel({"Base Reactions": base_reactions(),
                       "Load Combination Definitions": combo_definitions()})
    step_06_rs_scaling.run(model, shared)
    return shared


def test_drift_passes():
    shared = shared_after_step_6()
    model = FakeModel({"Story Drifts": drift_rows(0.020)})
    result = step_07_drift.run(model, shared)
    assert result.status != "BLOCK"
    # EX_DRIFT carries 0.7R: scale = 3.5 x 700 / 2450 = 1.0 -> 0.020 / 0.025 = 0.8
    assert round(shared["drift_max_dcr"], 3) == 0.8


def test_drift_fails_blocks_with_story_list():
    shared = shared_after_step_6()
    result = step_07_drift.run(FakeModel({"Story Drifts": drift_rows(0.030)}), shared)
    assert result.status == "BLOCK"
    assert round(shared["drift_max_dcr"], 3) == 1.2           # 0.030 / 0.025
    assert any_text_has(messages_with(result, "BLOCK"), "S2")


def test_static_drift_exact_scaling_from_base_shear():
    # ETABS case NOT scaled by 0.7R and its V differs from the hand value:
    # V_ETABS = 1400 kN, V_static = 700 kN -> scale = 3.5 x 700 / 1400 = 1.75
    shared = shared_after_step_6()
    shared["etabs_base_shear_kN"]["EX_DRIFT"] = {1: 1400.0, 2: 1400.0, 3: 1400.0}
    result = step_07_drift.run(FakeModel({"Story Drifts": drift_rows(0.010)}), shared)
    static_x = table_as_dicts(result.tables[0])
    assert static_x[0]["Scale to ΔM/h"] == 1.75
    assert static_x[0]["ΔM / h"] == 0.0175                     # 0.010 x 1.75
    assert lines_by_label(result)["Static drift X: max DCR"]["value"] == 0.7   # 0.0175 / 0.025


def test_static_drift_reads_base_reactions_when_step_4_value_missing():
    shared = shared_after_step_6()
    del shared["etabs_base_shear_kN"]
    model = FakeModel({"Story Drifts": drift_rows(0.020), "Base Reactions": base_reactions()})
    step_07_drift.run(model, shared)
    assert round(shared["drift_max_dcr"], 3) == 0.8            # 2450 kN read from the table


def test_rs_drift_uses_step_6_decision_and_dcr_at_100_percent():
    shared = shared_after_step_6()
    result = step_07_drift.run(FakeModel({"Story Drifts": drift_rows(0.010)}), shared)
    rs_x = table_as_dicts(result.tables[1])
    # includes 0.7R (step 6) -> dM/h = 0.020, DCR = 0.8; factor needed = factor now -> 0.8
    assert rs_x[0]["DCR"] == 0.8
    assert rs_x[0]["DCR at 100% scaling"] == 0.8
    rs_y = table_as_dicts(result.tables[3])
    # design combo used in Y: 3.5 x 0.004 = 0.014 -> DCR 0.56; factor 0.95, needed 1.0
    # -> DCR at 100 % = 0.56 x 1.0 / 0.95 = 0.589
    assert rs_y[0]["DCR"] == 0.56
    assert rs_y[0]["DCR at 100% scaling"] == 0.589


def test_drift_story_names_not_case_sensitive():
    shared = shared_after_step_6()
    step_07_drift.run(FakeModel({"Story Drifts": drift_rows(0.020, story_s2="s2")}), shared)
    assert round(shared["drift_max_dcr"], 3) == 0.8


def test_drift_missing_table_raises_table_missing():
    with pytest.raises(TableMissing):
        step_07_drift.run(FakeModel({}), shared_after_step_6())


# ----------------------------------------------------------------------------- step 8
def story_forces(V_s1, step_numbers=(1,)):
    rows = [
        {"Story": "S2", "Output Case": "DEAD", "Location": "Bottom", "P": -1000.0},
        {"Story": "S1", "Output Case": "DEAD", "Location": "Bottom", "P": -2000.0},
    ]
    for step in step_numbers:
        rows.append({"Story": "S2", "Output Case": "EX", "Step Number": step,
                     "Location": "Bottom", "P": 0.0, "VX": -500.0})
        rows.append({"Story": "S1", "Output Case": "EX", "Step Number": step,
                     "Location": "Bottom", "P": 0.0, "VX": V_s1})
    return rows


def pdelta_tables(method, drift_s2, V_s1):
    return {
        "P-Delta Option Definition": [{"Load Pattern": "DEAD", "ScaleFactor": 1.2,
                                       "Automation Method": method}],
        "Story Forces": story_forces(V_s1),
        "Story Drifts": [
            {"Story": "S2", "Output Case": "EX", "Step Number": 1, "Direction": "X",
             "Drift": drift_s2},
            {"Story": "S1", "Output Case": "EX", "Step Number": 1, "Direction": "X",
             "Drift": 0.01},
        ],
    }


def test_pdelta_theta_and_bad_cut_uses_mass():
    tables = pdelta_tables("Iterative Based on Loads", 0.01, -400.0)  # shear drops at S1
    shared = make_shared()
    result = step_08_pdelta.run(FakeModel(tables), shared)
    x_rows = table_as_dicts(result.tables[0])
    # S2: theta = 1000 x (0.01 x 3) / (500 x 3) = 0.02  (P unfactored, x 1.0)
    assert x_rows[0]["theta"] == 0.02
    # S1: bad cut -> P = (10 + 10) t x 9.80665 = 196.1 kN; theta = 196.1 x 0.03 / (400 x 3)
    assert x_rows[1]["Section cut"] == "UNRELIABLE"
    assert x_rows[1]["P (kN)"] == 196.1
    assert x_rows[1]["theta"] == 0.0049
    assert result.status == "WARN"


def test_pdelta_fails_when_theta_high_and_pdelta_off():
    tables = pdelta_tables("None", 0.06, -1000.0)
    result = step_08_pdelta.run(FakeModel(tables), make_shared())
    # S2: theta = 1000 x 0.06 / 500 = 0.12 > 0.10, P-delta off -> FAIL (lead D2)
    assert result.status == "FAIL"


def test_pdelta_warns_when_theta_high_and_status_unknown():
    tables = pdelta_tables("None", 0.06, -1000.0)
    del tables["P-Delta Option Definition"]
    shared = make_shared()
    shared["story_mass_ton"] = {"S2": 1000.0 / settings.GRAVITY_G, "S1": 0.0}
    result = step_08_pdelta.run(FakeModel(tables), shared)
    # P from mass at S2 = 1000 kN -> theta = 0.12; P-delta status unknown -> WARN
    assert result.status == "WARN"
    assert any_text_has(messages_with(result, "WARN"), "export 'P-Delta Option Definition'")


# ----------------------------------------------------------------------------- step 9
def redundancy_tables(V2_step_2=300.0):
    return {
        "Pier Forces": [
            {"Story": "S1", "Pier": "P1", "Output Case": "EX", "Step Number": 1, "V2": 300.0},
            {"Story": "S1", "Pier": "P1", "Output Case": "EX", "Step Number": 2,
             "V2": V2_step_2},
        ],
        "Pier Section Properties": [{"Story": "s1", "Pier": "p1", "Width Bot": 3.05,
                                     "Thick Bot": 0.2}],
        "Story Forces": story_forces(-1000.0, step_numbers=(1, 2)),
    }


def test_redundancy_note_when_pier_tables_missing():
    result = step_09_redundancy.run(FakeModel({}), make_shared())
    assert result.status == "NOTE"
    assert "Pier Forces" in result.messages[0]["text"]


def test_redundancy_rho_from_piers():
    shared = make_shared()
    step_09_redundancy.run(FakeModel(redundancy_tables()), shared)
    # r = 300/1000 x 3.05/3.05 = 0.30;  rho = 2 - 6.1 / (0.30 x 10) = -0.033 -> 1.0
    assert shared["redundancy_rho_x"] == 1.0


def test_redundancy_uses_worst_eccentricity_step_and_rho_above_1_is_a_note():
    shared = make_shared()
    result = step_09_redundancy.run(FakeModel(redundancy_tables(V2_step_2=800.0)), shared)
    # step 2 (+e): r = 800/1000 = 0.8;  rho = 2 - 6.1 / (0.8 x 10) = 1.2375
    assert round(shared["redundancy_rho_x"], 4) == 1.2375
    assert result.status == "NOTE"
    assert table_as_dicts(result.tables[0])[0]["Step"] == "+e"


def test_redundancy_smrf_above_1_25_fails():
    shared = make_shared()
    shared["user_inputs"]["structural_system"] = "SMRF"
    # r = 1000/1000 = 1.0 -> rho = 2 - 6.1 / 10 = 1.39 > 1.25
    result = step_09_redundancy.run(FakeModel(redundancy_tables(V2_step_2=1000.0)), shared)
    assert result.status == "FAIL"


def test_stale_rho_is_removed_when_step_9_runs_again():
    shared = make_shared()
    session = wizard_runner.new_session(FakeModel(redundancy_tables(V2_step_2=800.0)),
                                        shared["user_inputs"])
    session["shared"].update(shared)
    wizard_runner.run_step(session, 9)
    assert "redundancy_rho_x" in session["shared"]
    session["model"] = FakeModel({"Load Combination Definitions": combo_definitions()})
    wizard_runner.run_step(session, 9)                   # pier tables gone now
    assert "redundancy_rho_x" not in session["shared"]
    result = wizard_runner.run_step(session, 11)
    assert any_text_has(messages_with(result, "NOTE"), "rho X not computed")


# ----------------------------------------------------------------------------- step 10
def test_wall_cracking_table():
    tables = {
        "Load Combination Definitions": combo_definitions(),
        "Pier Forces": [
            # A = 2 x 0.2 = 0.4 m2, S = 0.2 x 2^2 / 6 = 0.1333 m3
            # sigma = -200/0.4 + 200/0.1333 = -500 + 1500 = 1000 -> not > 1000 -> NO
            {"Story": "S1", "Pier": "P1", "Output Case": "U2", "P": -200.0, "M3": 200.0},
            # sigma = -200/0.4 + 300/0.1333 = -500 + 2250 = 1750 -> YES
            {"Story": "S2", "Pier": "P1", "Output Case": "U3", "P": -200.0, "M3": -300.0},
        ],
        "Pier Section Properties": [
            {"Story": "S1", "Pier": "P1", "Width Bot": 2.0, "Thick Bot": 0.2},
            {"Story": "s2", "Pier": "p1", "Width Bot": 2.0, "Thick Bot": 0.2},
        ],
    }
    shared = make_shared()
    model = FakeModel(tables)
    result = step_10_wall_cracking.run(model, shared)
    assert shared["cracked_piers"] == [("P1", "S2")]          # (pier, story)
    assert "U2" in model.shown_combos and "_SCALED_SPECX" not in model.shown_combos
    assert any_text_has(messages_with(result, "NOTE"), "RECTANGULAR")


def test_wall_cracking_note_when_tables_missing():
    shared = make_shared()
    result = step_10_wall_cracking.run(FakeModel({}), shared)
    assert result.status == "NOTE"
    assert "cracked_piers" not in shared


# ----------------------------------------------------------------------------- step 11
def test_load_combinations_checklist():
    model = FakeModel({"Load Combination Definitions": combo_definitions()})
    shared = make_shared()
    result = step_11_load_combinations.run(model, shared)
    lines = lines_by_label(result)
    assert lines["1.2D + 1.0E + f1 L"]["status"] == "PASS"
    assert lines["0.9D +/- 1.0E"]["status"] == "PASS"
    assert set(shared["seismic_strength_combos"]) == {"U2", "U3", "U4", "U5"}
    assert result.status != "BLOCK"


def test_asd_combination_is_not_taken_as_strength_combination():
    rows = [
        {"Name": "U2", "Load Name": "DEAD", "SF": 1.2},
        {"Name": "", "Load Name": "LIVE", "SF": 0.5},
        {"Name": "", "Load Name": "EX", "SF": 1.0},
        # ASD: D + E/1.4 (dead factor 1.0 is inside the 0.9D range, E = 0.714 is not 1.0)
        {"Name": "S1", "Load Name": "DEAD", "SF": 1.0},
        {"Name": "", "Load Name": "EX", "SF": 0.714},
    ]
    result = step_11_load_combinations.run(
        FakeModel({"Load Combination Definitions": rows}), make_shared())
    lines = lines_by_label(result)
    assert lines["0.9D +/- 1.0E"]["status"] == "WARN"
    assert lines["ASD combinations with E/1.4 (foundations, NSCP 203.4)"]["value"] == "S1"


def test_load_combinations_fail_when_no_seismic_combo():
    rows = [{"Name": "U1", "Load Name": "DEAD", "SF": 1.4}]
    result = step_11_load_combinations.run(FakeModel({"Load Combination Definitions": rows}),
                                           make_shared())
    assert result.status == "FAIL"


def test_load_combinations_note_when_table_missing():
    result = step_11_load_combinations.run(FakeModel({}), make_shared())
    assert result.status == "NOTE"
