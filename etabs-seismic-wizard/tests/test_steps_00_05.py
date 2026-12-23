"""
test_steps_00_05.py - tests for steps 0 to 5, using a tiny MADE-UP 3-story building.

No ETABS needed: FakeModel (tests/fake_model.py) pretends to be ETABS and gives back small tables
typed here. The steps are run through wizard_runner (so NEEDS / WRITES work as in the program).

The made-up building
    Stories (top first): R, 3F, 2F, GF, each 3 m high, then the ETABS "Base" at 0 m.
    Seismic range: R down to GF (GF excluded), so the seismic stories are R, 3F, 2F and hn = 9 m.
    Masses R 100, 3F 120, 2F 120 ton -> W = 340 ton x 9.80665 = 3334.261 kN.
    Zone 4, Z 0.4, soil SD, source type B at 10 km -> Na = Nv = 1.0, Ca = 0.44, Cv = 0.64.
    I = 1.0, R = 8.5, Ct = 0.02 (ft units), eccentricity 0.05.
    Modal T: X 0.50 s, Y 0.45 s.
    Hand calc design X: Ta = 0.048755 x 9^0.75 = 0.2533 s, T = 1.3 Ta = 0.3293 s.
        208-8 = 0.64 x 1.0 x 3334.26 / (8.5 x 0.3293) = 762 kN > 208-9 = 2.5 x 0.44 x 3334.26 / 8.5
        = 431.49 kN, so V = 431.49 kN (Eq. 208-9 governs).

Run:  python3 -m pytest -q tests
"""

import pytest

import settings
import step_00_preflight
import step_01_mass_source
import step_02_modal
import step_03_seismic_parameters
import step_04_base_shear
import step_05_irregularity
import wizard_runner
from fake_model import FakeModel, make_rows

G = settings.GRAVITY_G
W_KN = 340.0 * G                                    # 3334.261 kN
V_208_9_KN = 2.5 * 0.44 * 1.0 * W_KN / 8.5          # 431.49 kN

ALL_STEPS = [step_00_preflight, step_01_mass_source, step_02_modal, step_03_seismic_parameters,
             step_04_base_shear, step_05_irregularity]
AUTO_SEISMIC = "Load Pattern Definitions - Auto Seismic - UBC 97"


# ----------------------------------------------------------------------------- made-up tables
AUTO_SEISMIC_HEADERS = ["Name", "X Dir?", "X Dir Plus Ecc?", "X Dir Minus Ecc?", "Y Dir?",
                        "Y Dir Plus Ecc?", "Y Dir Minus Ecc?", "Ecc Ratio", "Top Story", "Bottom Story",
                        "Period Type", "Ct", "Soil Type", "Z", "Ca", "Cv", "Source Type",
                        "Source Distance", "Na", "Nv", "I", "R", "Period Used", "Weight Used", "Base Shear"]


def auto_seismic_row(name, flags, Na, Nv):
    return [name] + flags + [0.05, "R", "GF", "Program Calculated", 0.02, "SD", 0.4, 0.44, 0.64,
                             "B", 10, Na, Nv, 1.0, 8.5, 0.329, W_KN, V_208_9_KN]


def auto_seismic_table(x_name="EX", y_name="EY"):
    yes, no = "Yes", "No"
    data = [
        auto_seismic_row(x_name, [yes, yes, yes, no, no, no], 1, 1),
        auto_seismic_row(x_name + "(1/3)", [yes, no, no, no, no, no], 1.0, 1.0),
        auto_seismic_row(x_name + "(2/3)", [no, yes, no, no, no, no], 1.0, 1.0),
        auto_seismic_row(x_name + "(3/3)", [no, no, yes, no, no, no], 1.0, 1.0),
        auto_seismic_row(y_name, [no, no, no, yes, yes, yes], 1, 1),
        auto_seismic_row(y_name + "(1/3)", [no, no, no, yes, no, no], 1.0, 1.0),
        auto_seismic_row(y_name + "(2/3)", [no, no, no, no, yes, no], 1.0, 1.0),
        auto_seismic_row(y_name + "(3/3)", [no, no, no, no, no, yes], 1.0, 1.0),
    ]
    return make_rows(AUTO_SEISMIC_HEADERS, data)


def per_step_rows(headers, case, direction, values_per_story):
    """Rows for 3 eccentricity steps; values_per_story = {story: [values...]} (same for each step)."""
    data = []
    for step_number in (1, 2, 3):
        for story, values in values_per_story.items():
            data.append([story, case, step_number, direction] + values)
    return make_rows(headers, data)


def make_tables():
    """All tables of the made-up building. Each test changes what it needs (a new copy each call)."""
    tables = {}
    tables["Story Definitions"] = make_rows(["Tower", "Name", "Height"],
                                            [["T1", "R", 3], ["T1", "3F", 3], ["T1", "2F", 3], ["T1", "GF", 3]])
    tables[AUTO_SEISMIC] = auto_seismic_table()
    tables["Base Reactions"] = make_rows(
        ["Output Case", "Case Type", "Step Type", "Step Number", "FX", "FY"],
        [["EX", "LinStatic", "Step By Step", 1, -V_208_9_KN, 0.0],
         ["EX", "LinStatic", "Step By Step", 2, -V_208_9_KN, 0.0],
         ["EX", "LinStatic", "Step By Step", 3, -V_208_9_KN, 0.0],
         ["EY", "LinStatic", "Step By Step", 1, 0.0, -V_208_9_KN],
         ["SpecX", "LinRespSpec", "Max", None, 350.0, 50.0],
         ["SpecY", "LinRespSpec", "Max", None, 50.0, 340.0]])
    tables["Mass Source Definition"] = make_rows(
        ["Name", "Is Default", "Source Self Mass?", "Source Added Mass?", "Source Load Patterns?",
         "Load Pattern", "Multiplier"],
        [["MS1", "Yes", "No", "No", "Yes", "DEAD", 1.0], ["MS1", None, None, None, None, "LIVE", 0.25]])
    tables["Mass Summary by Story"] = make_rows(
        ["Story", "UX", "UY"], [["R", 100, 100], ["3F", 120, 120], ["2F", 120, 120], ["GF", 200, 200]])
    tables["Modal Participating Mass Ratios"] = make_rows(
        ["Case", "Mode", "Period", "UX", "UY", "SumUX", "SumUY", "RZ"],
        [["Modal", 1, 0.50, 0.80, 0.00, 0.80, 0.00, 0.01],
         ["Modal", 2, 0.45, 0.00, 0.80, 0.80, 0.80, 0.02],
         ["Modal", 3, 0.30, 0.15, 0.15, 0.95, 0.95, 0.70]])
    _add_irregularity_tables(tables)
    return tables


def _add_irregularity_tables(tables):
    drift_headers = ["Story", "Output Case", "Step Number", "Direction", "Max Drift", "Avg Drift", "Ratio"]
    tables["Story Max Over Avg Drifts"] = (
        per_step_rows(drift_headers, "EX", "X", {"R": [1.1, 1.0, 1.1], "3F": [1.1, 1.0, 1.1], "2F": [1.1, 1.0, 1.1]})
        + per_step_rows(drift_headers, "EY", "Y", {"R": [1.3, 1.0, 1.3], "3F": [1.1, 1.0, 1.1], "2F": [1.1, 1.0, 1.1]}))
    displacement_headers = ["Story", "Output Case", "Step Number", "Direction", "Maximum", "Average"]
    tables["Story Max Over Avg Displacements"] = (
        per_step_rows(displacement_headers, "EX", "X", {"R": [0.011, 0.010], "3F": [0.007, 0.007], "2F": [0.003, 0.003]})
        + per_step_rows(displacement_headers, "EY", "Y", {"R": [0.013, 0.010], "3F": [0.007, 0.007], "2F": [0.003, 0.003]}))
    tables["Story Stiffness"] = make_rows(
        ["Story", "Output Case", "Step Number", "Stiff X", "Stiff Y"],
        [["R", "EX", 1, 1000, 0], ["3F", "EX", 1, 2000, 0], ["2F", "EX", 1, 3000, 0],
         ["R", "EY", 1, 0, 1000], ["3F", "EY", 1, 0, 2000], ["2F", "EY", 1, 0, 3000]])
    tables["Story Drifts"] = make_rows(
        ["Story", "Output Case", "Step Number", "Direction", "Drift"],
        [["R", "EX", 1, "X", 0.003], ["3F", "EX", 1, "X", 0.002], ["2F", "EX", 1, "X", 0.001],
         ["R", "EY", 1, "Y", 0.003], ["3F", "EY", 1, "Y", 0.002], ["2F", "EY", 1, "Y", 0.001]])
    tables["Story Forces"] = make_rows(
        ["Story", "Output Case", "Step Number", "Location", "P", "VX", "VY"],
        [["R", "EX", 1, "Bottom", 0, -200, 0], ["3F", "EX", 1, "Bottom", 0, -350, 0],
         ["2F", "EX", 1, "Bottom", 0, -431.5, 0],
         ["R", "EY", 1, "Bottom", 0, 0, -200], ["3F", "EY", 1, "Bottom", 0, 0, -350],
         ["2F", "EY", 1, "Bottom", 0, 0, -431.5]])


def set_eccentricity(tables, ecc_ratio):
    for row in tables[AUTO_SEISMIC]:
        row["Ecc Ratio"] = ecc_ratio


def run_steps(model, how_many=len(ALL_STEPS)):
    """Run the first `how_many` steps through wizard_runner. Returns (shared, list of results)."""
    session = wizard_runner.new_session(model, wizard_runner.default_user_inputs(),
                                        steps=ALL_STEPS[:how_many])
    results = []
    for index in range(how_many):
        results.append(wizard_runner.run_step(session, index))
    return session["shared"], results


def message_texts(result, status):
    texts = []
    for message in result.messages:
        if message["status"] == status:
            texts.append(message["text"])
    return texts


# ----------------------------------------------------------------------------- step 0
def test_preflight_finds_stories_patterns_and_range():
    model = FakeModel(make_tables(), combos=["_SCALED_SPECX", "_scaled_specy"])
    shared, results = run_steps(model, 1)
    assert results[0].status in ("PASS", "NOTE")
    assert shared["seismic_stories"] == ["R", "3F", "2F"]          # GF (bottom story) not included
    assert shared["base_story"] == "GF"
    assert shared["hn_m"] == 9.0                                    # 12 m - 3 m
    assert shared["stories_top_down"][0]["elevation_m"] == 12.0
    assert shared["stories_top_down"][-1] == {"name": "Base", "height_m": 0.0, "elevation_m": 0.0}
    assert shared["story_height_m"]["GF"] == 3.0
    assert shared["story_elevation_m"] == {"R": 12.0, "3F": 9.0, "2F": 6.0, "GF": 3.0, "Base": 0.0}
    assert shared["patterns"] == {"design_x": "EX", "design_y": "EY", "drift_x": "", "drift_y": ""}
    assert shared["eccentricity_steps"]["EX"] == {1: "no e", 2: "+e", 3: "-e"}
    assert len(shared["auto_seismic"]["EX"]["variants"]) == 3
    assert shared["rs_cases"] == {"x": "SpecX", "y": "SpecY"}
    assert shared["scaled_combos"]["design_y"] == "_scaled_specy"   # found without caring about case
    assert model.shown_combos == ["_SCALED_SPECX", "_scaled_specy"]


def test_preflight_bottom_story_base_uses_all_stories():
    tables = make_tables()
    for row in tables[AUTO_SEISMIC]:
        row["Bottom Story"] = "Base"                 # ETABS default, not in Story Definitions
    shared, results = run_steps(FakeModel(tables), 1)
    assert results[0].status in ("PASS", "NOTE")
    assert shared["seismic_stories"] == ["R", "3F", "2F", "GF"]
    assert shared["base_story"] == "Base"
    assert shared["hn_m"] == 12.0


def test_preflight_auto_detects_other_pattern_names():
    tables = make_tables()
    tables[AUTO_SEISMIC] = auto_seismic_table("EQX", "EQY") + auto_seismic_table("EQX_DRIFT", "EQY_DRIFT")
    shared, results = run_steps(FakeModel(tables), 1)
    assert shared["patterns"] == {"design_x": "EQX", "design_y": "EQY",
                                  "drift_x": "EQX_DRIFT", "drift_y": "EQY_DRIFT"}
    assert results[0].status != "BLOCK"


def test_preflight_uses_load_type_not_the_name():
    # Drift patterns named without the word DRIFT: the ETABS load type "Seismic (Drift)" decides.
    tables = make_tables()
    tables[AUTO_SEISMIC] = auto_seismic_table("QX", "QY") + auto_seismic_table("QX_D", "QY_D")
    tables["Load Pattern Definitions"] = make_rows(
        ["Name", "Type"],
        [["QX", "Seismic"], ["QY", "Seismic"],
         ["QX_D", "Seismic (Drift)"], ["QY_D", "Seismic (Drift)"]])
    shared, results = run_steps(FakeModel(tables), 1)
    assert shared["patterns"] == {"design_x": "QX", "design_y": "QY",
                                  "drift_x": "QX_D", "drift_y": "QY_D"}


def test_preflight_guesses_scaled_combos_from_the_name():
    combos = ["_SCALED_SPECXY", "_SCALED_SPECX_DRIFT", "_SCALED_SPECY_DRIFT"]
    shared, results = run_steps(FakeModel(make_tables(), combos=combos), 1)
    assert shared["scaled_combos"] == {"design_x": "_SCALED_SPECXY", "design_y": "_SCALED_SPECXY",
                                       "drift_x": "_SCALED_SPECX_DRIFT", "drift_y": "_SCALED_SPECY_DRIFT"}
    assert shared["load_options"]["combos"] == combos


def test_preflight_uses_what_you_chose():
    # "Choose loads..." picks win over the wizard's guesses; "(none)" means "not used".
    combos = ["MY_DESIGN_COMBO", "_SCALED_SPECX_DRIFT"]
    model = FakeModel(make_tables(), combos=combos)
    user_inputs = wizard_runner.default_user_inputs()
    user_inputs["load_selection"] = {"combo_design_x": "my_design_combo",     # case does not matter
                                     "combo_drift_x": "(none)"}
    session = wizard_runner.new_session(model, user_inputs, steps=[step_00_preflight])
    result = wizard_runner.run_step(session, 0)
    shared = session["shared"]
    assert shared["scaled_combos"]["design_x"] == "MY_DESIGN_COMBO"
    assert shared["scaled_combos"]["drift_x"] == ""
    found_table = [table for table in result.tables if table["title"].startswith("What the wizard found")][0]
    assert ["Scaled RS combo (design_x)", "MY_DESIGN_COMBO", "selected by you"] in found_table["rows"]


def test_preflight_warns_when_your_choice_is_gone():
    user_inputs = wizard_runner.default_user_inputs()
    user_inputs["load_selection"] = {"rs_x": "OLD_SPEC"}
    session = wizard_runner.new_session(FakeModel(make_tables()), user_inputs, steps=[step_00_preflight])
    result = wizard_runner.run_step(session, 0)
    assert any("OLD_SPEC" in message["text"] for message in result.messages if message["status"] == "WARN")


def test_preflight_blocks_when_not_analysed():
    shared, results = run_steps(FakeModel(make_tables(), analysed=False), 1)
    assert results[0].status == "BLOCK"


def test_preflight_missing_rs_cases_is_only_a_note():
    tables = make_tables()
    tables["Base Reactions"] = tables["Base Reactions"][:4]          # no SpecX / SpecY rows
    shared, results = run_steps(FakeModel(tables), 1)
    assert results[0].status == "NOTE"
    assert shared["rs_cases"] == {"x": "", "y": ""}


def test_preflight_blocks_on_text_story_height():
    tables = make_tables()
    tables["Story Definitions"][1]["Height"] = "abc"
    shared, results = run_steps(FakeModel(tables), 1)
    assert results[0].status == "BLOCK"
    assert "Story '3F'" in message_texts(results[0], "BLOCK")[0]


def test_missing_table_is_a_block_message_not_a_crash():
    tables = make_tables()
    del tables[AUTO_SEISMIC]
    shared, results = run_steps(FakeModel(tables), 1)
    assert results[0].status == "BLOCK"
    assert "was not found" in message_texts(results[0], "BLOCK")[0]


# ----------------------------------------------------------------------------- step 1
def test_mass_source_seismic_weight():
    shared, results = run_steps(FakeModel(make_tables()), 2)
    assert abs(shared["seismic_weight_W_kN"] - W_KN) < 1e-6          # GF mass (200 t) not included
    assert results[1].status in ("PASS", "NOTE")
    assert any("0.48 kPa" in text for text in message_texts(results[1], "NOTE"))


def test_mass_source_double_count_is_warn_never_fail():
    tables = make_tables()
    tables["Mass Source Definition"][0]["Source Self Mass?"] = "Yes"
    tables["Mass Source Definition"][1]["Multiplier"] = 1.0          # 100% live: only a NOTE
    shared, results = run_steps(FakeModel(tables), 2)
    assert results[1].status == "WARN"
    assert len(message_texts(results[1], "WARN")) == 1


@pytest.mark.parametrize("bad_cell", ["", None, "n/a"])
def test_blank_or_text_mass_is_a_warn_and_left_out_of_W(bad_cell):
    tables = make_tables()
    tables["Mass Summary by Story"][1]["UX"] = bad_cell                # 3F
    shared, results = run_steps(FakeModel(tables), 2)
    assert results[1].status == "WARN"
    assert "Story '3F'" in message_texts(results[1], "WARN")[0]
    assert abs(shared["seismic_weight_W_kN"] - 220.0 * G) < 1e-6      # 100 + 120 ton only
    assert "3F" not in shared["story_mass_ton"]


# ----------------------------------------------------------------------------- step 2
def test_modal_periods_and_sums():
    shared, results = run_steps(FakeModel(make_tables()), 3)
    assert shared["period_T_x"] == 0.50
    assert shared["period_T_y"] == 0.45
    assert shared["modal_sum_ux"] == 0.95
    assert results[2].status in ("PASS", "NOTE")


def test_modal_blocks_below_90_percent():
    tables = make_tables()
    tables["Modal Participating Mass Ratios"][-1]["SumUY"] = 0.85
    shared, results = run_steps(FakeModel(tables), 3)
    assert results[2].status == "BLOCK"


def test_modal_blank_sum_is_a_block_not_zero():
    tables = make_tables()
    tables["Modal Participating Mass Ratios"][-1]["SumUX"] = ""
    shared, results = run_steps(FakeModel(tables), 3)
    assert results[2].status == "BLOCK"
    assert "SumUX" in message_texts(results[2], "BLOCK")[0]


def test_modal_warns_when_mode_1_is_torsional():
    tables = make_tables()
    tables["Modal Participating Mass Ratios"][0]["RZ"] = 0.9
    shared, results = run_steps(FakeModel(tables), 3)
    assert results[2].status == "WARN"


# ----------------------------------------------------------------------------- step 3
def test_seismic_parameters_match_the_code_tables():
    shared, results = run_steps(FakeModel(make_tables()), 4)
    params = shared["seismic_params"]
    assert params["Ca"] == 0.44 and params["Cv"] == 0.64 and params["zone"] == 4
    assert abs(params["Ct_SI"] - 0.02 / 0.3048 ** 0.75) < 1e-9
    assert results[3].status in ("PASS", "NOTE")


def test_seismic_parameters_fail_on_wrong_ca():
    tables = make_tables()
    for row in tables[AUTO_SEISMIC]:
        row["Ca"] = 0.40                                         # SD in Zone 4 needs 0.44 Na
    shared, results = run_steps(FakeModel(tables), 4)
    assert results[3].status == "FAIL"


def test_seismic_parameters_blank_R_blocks():
    tables = make_tables()
    tables[AUTO_SEISMIC][1]["R"] = None                          # the EX(1/3) row
    shared, results = run_steps(FakeModel(tables), 4)
    assert results[3].status == "BLOCK"
    assert "seismic_params" not in shared


def test_rs_case_scale_factor_and_cqc_checked_when_exported():
    tables = make_tables()
    good_factor = G * 1.0 / 8.5                                  # g I / R = 1.1537
    tables["Load Case Definitions - Response Spectrum"] = make_rows(
        ["Name", "Modal Combo", "Load Name", "Function", "Scale Factor"],
        [["SpecX", "CQC", "U1", "UBC97", good_factor], ["specy", "SRSS", "U2", "UBC97", 2.0]])
    shared, results = run_steps(FakeModel(tables), 4)
    warnings = " ".join(message_texts(results[3], "WARN"))
    assert "specy" in warnings and "SRSS" in warnings               # Y: SRSS and wrong factor
    assert "SpecX" not in warnings                                  # X is fine


# ----------------------------------------------------------------------------- step 4
def test_base_shear_hand_calculation_and_etabs_match():
    shared, results = run_steps(FakeModel(make_tables()), 5)
    assert abs(shared["static_V_design_x"] - V_208_9_KN) < 1e-6     # 208-9 governs
    assert abs(shared["period_T_design_x"] - 1.3 * 0.02 / 0.3048 ** 0.75 * 9 ** 0.75) < 1e-9
    assert shared["etabs_V_drift_x"] is None                          # no drift pattern
    assert shared["etabs_base_shear_kN"]["EX"] == {1: V_208_9_KN, 2: V_208_9_KN, 3: V_208_9_KN}
    assert results[4].status in ("PASS", "NOTE")


def test_base_shear_fails_when_etabs_is_too_low():
    tables = make_tables()
    tables["Base Reactions"][0]["FX"] = -0.9 * V_208_9_KN
    shared, results = run_steps(FakeModel(tables), 5)
    assert results[4].status == "FAIL"                               # FAIL, not BLOCK (lead decision D2)


def test_drift_pattern_value_is_raw_and_scale_factor_is_reported():
    tables = make_tables()
    tables[AUTO_SEISMIC] += auto_seismic_table("EX_DRIFT", "EY_DRIFT")
    # Drift level, T = 0.50 s modal: 208-8 = 0.64 x W / (8.5 x 0.5) = 502 kN > 208-9, so V = 431.49 kN.
    # The drift load case carries 0.7R = 5.95.
    tables["Base Reactions"] += make_rows(
        ["Output Case", "Case Type", "Step Number", "FX", "FY"],
        [["EX_DRIFT", "LinStatic", 1, -V_208_9_KN * 5.95, 0.0],
         ["EY_DRIFT", "LinStatic", 1, 0.0, -V_208_9_KN * 5.95]])
    shared, results = run_steps(FakeModel(tables), 5)
    assert abs(shared["etabs_V_drift_x"] - V_208_9_KN * 5.95) < 1e-6       # NOT divided by 0.7R
    assert abs(shared["static_V_drift_x"] - V_208_9_KN) < 1e-6
    lines = {}
    for line in results[4].lines:
        lines[line["label"]] = line["value"]
    assert lines["Drift X: implied ETABS scale factor V_ETABS / V_static"] == 5.95
    assert results[4].status in ("PASS", "NOTE")


def test_base_shear_zero_R_blocks_before_dividing():
    tables = make_tables()
    for row in tables[AUTO_SEISMIC]:
        row["R"] = 0
    shared, results = run_steps(FakeModel(tables), 5)
    assert results[4].status == "BLOCK"
    assert "R (step 3" in message_texts(results[4], "BLOCK")[0]


# ----------------------------------------------------------------------------- step 5
def test_torsion_y_irregular_and_eccentricity_too_small_blocks():
    shared, results = run_steps(FakeModel(make_tables()))
    # Y: ratio 1.3 > 1.2 -> irregular. e_model = 5%, so the ±e steps are used directly:
    # Ax = (0.013 / (1.2 x 0.010))^2 = 1.1736, required e = 0.0587 > 0.05 -> BLOCK
    assert shared["is_irregular"] is True
    assert shared["irregularities"] == ["Plan Type 1 - Torsional (Y)"]
    assert shared["Ax_x"] == 1.0
    assert abs(shared["Ax_y"] - (0.013 / 0.012) ** 2) < 1e-9
    assert abs(shared["required_eccentricity"] - 0.05 * (0.013 / 0.012) ** 2) < 1e-9
    assert results[5].status == "BLOCK"


def _displacements_for_Ax_test(tables):
    """EY at story R: no e δmax 12 / δavg 10; +e 20 / 12; -e 12 / 10 (mm-sized numbers, m)."""
    headers = ["Story", "Output Case", "Step Number", "Direction", "Maximum", "Average"]
    rows = []
    for row in tables["Story Max Over Avg Displacements"]:
        if row["Output Case"] != "EY":
            rows.append(row)
    rows += make_rows(headers, [["R", "EY", 1, "Y", 12.0, 10.0], ["R", "EY", 2, "Y", 20.0, 12.0],
                                ["R", "EY", 3, "Y", 12.0, 10.0]])
    tables["Story Max Over Avg Displacements"] = rows


def test_Ax_on_the_5_percent_basis_interpolates_the_displacements():
    tables = make_tables()
    set_eccentricity(tables, 0.10)
    _displacements_for_Ax_test(tables)
    shared, results = run_steps(FakeModel(tables))
    # e_model = 0.10: δmax5 = 12 + 0.5 x (20 - 12) = 16, δavg5 = 10 + 0.5 x (12 - 10) = 11
    # Ax = (16 / (1.2 x 11))^2 = 1.4692; required e = 0.0735 <= 0.10 -> PASS
    expected_Ax = (16.0 / 13.2) ** 2
    assert abs(shared["Ax_y"] - expected_Ax) < 1e-9
    assert abs(shared["required_eccentricity"] - 0.05 * expected_Ax) < 1e-9
    upper_bound = None
    for line in results[5].lines:
        if line["label"].startswith("Ax Y using ±e directly"):
            upper_bound = line["value"]
    assert upper_bound == round((20.0 / 14.4) ** 2, 4)              # ±e used directly: 1.929
    assert results[5].status != "BLOCK"


def test_eccentricity_below_5_percent_blocks():
    tables = make_tables()
    set_eccentricity(tables, 0.04)
    shared, results = run_steps(FakeModel(tables))
    assert results[5].status == "BLOCK"
    assert any("below the 5% code minimum" in text for text in message_texts(results[5], "BLOCK"))


def test_drift_pattern_eccentricity_is_checked_too():
    tables = make_tables()
    set_eccentricity(tables, 0.06)
    drift_table = auto_seismic_table("EX_DRIFT", "EY_DRIFT")
    for row in drift_table:
        row["Ecc Ratio"] = 0.05                                   # Y needs 0.0587
    tables[AUTO_SEISMIC] += drift_table
    tables["Base Reactions"] += make_rows(
        ["Output Case", "Step Number", "FX", "FY"],
        [["EX_DRIFT", 1, -V_208_9_KN, 0.0], ["EY_DRIFT", 1, 0.0, -V_208_9_KN]])
    tables["Story Max Over Avg Displacements"] += make_rows(
        ["Story", "Output Case", "Step Number", "Direction", "Maximum", "Average"],
        [["R", "EY_DRIFT", 1, "Y", 0.013, 0.010]])
    shared, results = run_steps(FakeModel(tables))
    blocks = " ".join(message_texts(results[5], "BLOCK"))
    assert "EY_DRIFT" in blocks and "'EY'" not in blocks


def test_enough_eccentricity_passes_and_small_building_needs_no_dynamic():
    tables = make_tables()
    set_eccentricity(tables, 0.06)
    shared, results = run_steps(FakeModel(tables))
    assert results[5].status in ("PASS", "NOTE")
    assert shared["dynamic_required"] is False                  # 3 stories, 9 m


def test_soft_story_counts_when_drift_exception_does_not_apply():
    tables = make_tables()
    set_eccentricity(tables, 0.06)
    tables["Story Stiffness"][2]["Stiff X"] = 1300               # 2F: 1300 < 0.7 x 2000
    tables["Story Drifts"][2]["Drift"] = 0.004                   # 2F: 0.004 > 1.3 x 0.002
    shared, results = run_steps(FakeModel(tables))
    assert "Vertical Type 1 - Soft story (X) at 2F" in shared["irregularities"]


def test_story_force_sanity_warning():
    tables = make_tables()
    set_eccentricity(tables, 0.06)
    tables["Story Forces"][2]["VX"] = -100                       # 2F shear lower than 3F above
    shared, results = run_steps(FakeModel(tables))
    assert any("bad section cut at 2F" in text for text in message_texts(results[5], "WARN"))


# ----------------------------------------------------------------------------- whole chain
def _lower_case_names(rows, columns):
    for row in rows:
        for column in columns:
            if isinstance(row.get(column), str):
                row[column] = row[column].lower()


def test_lower_case_story_and_case_names_in_result_tables():
    tables = make_tables()
    set_eccentricity(tables, 0.06)
    for name in ["Mass Summary by Story", "Story Max Over Avg Drifts", "Story Max Over Avg Displacements",
                 "Story Stiffness", "Story Drifts", "Story Forces", "Base Reactions"]:
        _lower_case_names(tables[name], ["Story", "Output Case"])     # "3f", "ex", "specx" ...
    shared, results = run_steps(FakeModel(tables))
    for result in results:
        assert result.status != "BLOCK", result.messages
    assert abs(shared["seismic_weight_W_kN"] - W_KN) < 1e-6
    assert abs(shared["Ax_y"] - (0.013 / 0.012) ** 2) < 1e-9
    assert shared["rs_cases"] == {"x": "specx", "y": "specy"}


def test_each_step_writes_only_its_WRITES_keys():
    tables = make_tables()
    set_eccentricity(tables, 0.06)
    session = wizard_runner.new_session(FakeModel(tables), wizard_runner.default_user_inputs(),
                                        steps=ALL_STEPS)
    for index, step in enumerate(ALL_STEPS):
        keys_before = set(session["shared"].keys())
        wizard_runner.run_step(session, index)
        new_keys = set(session["shared"].keys()) - keys_before
        assert new_keys <= set(step.WRITES), (step.TITLE, new_keys - set(step.WRITES))
        assert set(step.WRITES) <= set(session["shared"].keys()), step.TITLE


def test_runner_blocks_a_step_whose_needs_are_missing():
    session = wizard_runner.new_session(FakeModel(make_tables()), wizard_runner.default_user_inputs(),
                                        steps=ALL_STEPS)
    result = wizard_runner.run_step(session, 4)                       # step 4 before steps 0-3
    assert result.status == "BLOCK"
    assert "Run step 0 first" in message_texts(result, "BLOCK")[0]


def test_drift_pattern_with_its_own_story_range():
    # Design patterns: GF to R. Drift patterns stop lower: GF to 3F (like Ground to Lower Roof).
    tables = make_tables()
    drift_rows = auto_seismic_table("EX_DRIFT", "EY_DRIFT")
    for row in drift_rows:
        row["Top Story"] = "3F"
    tables[AUTO_SEISMIC] = tables[AUTO_SEISMIC] + drift_rows
    shared, results = run_steps(FakeModel(tables), 2)

    assert shared["seismic_stories"] == ["R", "3F", "2F"]                     # design range
    drift_range = shared["pattern_story_range"]["EX_DRIFT"]
    assert drift_range["stories"] == ["3F", "2F"]
    assert drift_range["hn_m"] == 6.0
    assert any("EX_DRIFT" in text for text in message_texts(results[0], "NOTE"))
    W_by_pattern = shared["seismic_weight_by_pattern"]
    assert round(W_by_pattern["EX"], 3) == round((100 + 120 + 120) * settings.GRAVITY_G, 3)
    assert round(W_by_pattern["EX_DRIFT"], 3) == round((120 + 120) * settings.GRAVITY_G, 3)
    # Step 4 uses the drift pattern's own W and hn
    assert step_04_base_shear._weight_and_height(shared, "EX_DRIFT") == (W_by_pattern["EX_DRIFT"], 6.0)
    # Step 7 checks drift over the drift pattern's stories only
    import step_07_drift
    assert step_07_drift._stories_of(shared, "EX_DRIFT") == ["3F", "2F"]
