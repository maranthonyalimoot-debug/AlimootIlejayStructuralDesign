"""
tests/test_full_chain.py - run ALL steps (0 to 11) through wizard_runner on one small MADE-UP
building, the way the window does it, and check the status of every step.

No ETABS needed: FakeModel (tests/fake_model.py) gives back the tables typed below.
All numbers are made up for this test (simple hand calculations), not from a real project.

The made-up building
    Stories (top first): R, 3F, 2F, GF, each 3 m. Seismic range R down to GF (GF excluded):
    seismic stories R, 3F, 2F; hn = 9 m. Masses R 100, 3F 120, 2F 120 t -> W = 340 t x g.
    Zone 4, Z 0.4, soil SD, source B at 10 km -> Na = Nv = 1.0, Ca = 0.44, Cv = 0.64.
    I = 1.0, R = 8.5 (0.7R = 5.95), Ct = 0.02 (ft units), eccentricity 0.05.
    Modal T: X 0.50 s, Y 0.45 s -> drift limit 0.025 h (T < 0.7 s).
    Design V = 2.5 Ca I W / R = 431.49 kN (Eq. 208-9 governs). Drift V (modal T) = 431.49 kN too.
    RS: V_SpecX = 350 kN, V_SpecY = 340 kN; the scaled combinations are set to exactly 100 %.
    Regular in plan (max/avg 1.1) and in height, so Ax = 1.0 and 5 % eccentricity is enough.
    Drift: ETABS drift 0.003 at R -> ΔM/h = 0.003 x 0.7R x V_static / V_ETABS = 0.01785 < 0.025.

Run:  python3 -m pytest -q tests
"""

import settings
import step_list
import wizard_runner
from fake_model import FakeModel, make_rows

G = settings.GRAVITY_G
W_KN = 340.0 * G                                    # 3334.261 kN
V_KN = 2.5 * 0.44 * 1.0 * W_KN / 8.5                # 431.49 kN, Eq. 208-9
V_SPECX_KN = 350.0
V_SPECY_KN = 340.0
STORIES = ["R", "3F", "2F"]                         # seismic stories, top first


# ============================================================================= model definition
AUTO_SEISMIC_HEADERS = ["Name", "X Dir?", "X Dir Plus Ecc?", "X Dir Minus Ecc?", "Y Dir?",
                        "Y Dir Plus Ecc?", "Y Dir Minus Ecc?", "Ecc Ratio", "Top Story",
                        "Bottom Story", "Period Type", "Ct", "Soil Type", "Z", "Ca", "Cv",
                        "Source Type", "Source Distance", "Na", "Nv", "I", "R", "Period Used",
                        "Weight Used", "Base Shear"]


def auto_seismic_row(name, flags):
    return [name] + flags + [0.05, "R", "GF", "Program Calculated", 0.02, "SD", 0.4, 0.44, 0.64,
                             "B", 10, 1.0, 1.0, 1.0, 8.5, 0.329, W_KN, V_KN]


def auto_seismic_table():
    yes, no = "Yes", "No"
    data = []
    for name, first in (("EX", 0), ("EY", 3)):
        parent_flags = [no] * 6
        for index in range(3):
            parent_flags[first + index] = yes
        data.append(auto_seismic_row(name, parent_flags))
        for index in range(3):
            variant_flags = [no] * 6
            variant_flags[first + index] = yes
            data.append(auto_seismic_row(f"{name}({index + 1}/3)", variant_flags))
    return make_rows(AUTO_SEISMIC_HEADERS, data)


def definition_tables():
    """Story, mass and modal tables (steps 0 to 3)."""
    return {
        "Story Definitions": make_rows(["Tower", "Name", "Height"],
                                       [["T1", "R", 3], ["T1", "3F", 3], ["T1", "2F", 3],
                                        ["T1", "GF", 3]]),
        "Load Pattern Definitions - Auto Seismic - UBC 97": auto_seismic_table(),
        "Mass Source Definition": make_rows(
            ["Name", "Is Default", "Source Self Mass?", "Source Added Mass?",
             "Source Load Patterns?", "Load Pattern", "Multiplier"],
            [["MS1", "Yes", "No", "No", "Yes", "DEAD", 1.0],
             ["MS1", None, None, None, None, "LIVE", 0.25]]),
        "Mass Summary by Story": make_rows(["Story", "UX", "UY"],
                                           [["R", 100, 100], ["3F", 120, 120], ["2F", 120, 120],
                                            ["GF", 200, 200]]),
        "Modal Participating Mass Ratios": make_rows(
            ["Case", "Mode", "Period", "UX", "UY", "SumUX", "SumUY", "RZ"],
            [["Modal", 1, 0.50, 0.80, 0.00, 0.80, 0.00, 0.01],
             ["Modal", 2, 0.45, 0.00, 0.80, 0.80, 0.80, 0.02],
             ["Modal", 3, 0.30, 0.15, 0.15, 0.95, 0.95, 0.70]]),
    }


# ============================================================================= analysis results
def each_step(case, rows_per_step):
    """Repeat rows for Step Number 1, 2, 3 (no e, +e, -e). rows_per_step = list of dicts."""
    rows = []
    for step_number in (1, 2, 3):
        for row in rows_per_step:
            new_row = dict(row)
            new_row["Output Case"] = case
            new_row["Step Number"] = step_number
            rows.append(new_row)
    return rows


def base_reactions():
    rows = each_step("EX", [{"Case Type": "LinStatic", "Step Type": "Step By Step",
                             "FX": -V_KN, "FY": 0.0}])
    rows += each_step("EY", [{"Case Type": "LinStatic", "Step Type": "Step By Step",
                              "FX": 0.0, "FY": -V_KN}])
    rows += make_rows(["Output Case", "Case Type", "Step Type", "FX", "FY"],
                      [["SpecX", "LinRespSpec", "Max", V_SPECX_KN, 30.0],
                       ["SpecY", "LinRespSpec", "Max", 30.0, V_SPECY_KN]])
    return rows


def irregularity_tables():
    """Max / average drift and displacement (regular: 1.1), stiffness (no soft story)."""
    tables = {"Story Max Over Avg Drifts": [], "Story Max Over Avg Displacements": [],
              "Story Stiffness": []}
    for case, direction in (("EX", "X"), ("EY", "Y")):
        drift_rows = []
        displacement_rows = []
        for story, displacement_m in (("R", 0.010), ("3F", 0.007), ("2F", 0.003)):
            drift_rows.append({"Story": story, "Direction": direction, "Max Drift": 1.1,
                               "Avg Drift": 1.0, "Ratio": 1.1})
            displacement_rows.append({"Story": story, "Direction": direction,
                                      "Maximum": 1.1 * displacement_m, "Average": displacement_m})
        tables["Story Max Over Avg Drifts"] += each_step(case, drift_rows)
        tables["Story Max Over Avg Displacements"] += each_step(case, displacement_rows)
        stiffness_rows = []
        for story, stiffness in (("R", 1000), ("3F", 2000), ("2F", 3000)):
            stiffness_rows.append({"Story": story, "Stiff " + direction: stiffness})
        tables["Story Stiffness"] += each_step(case, stiffness_rows)
    return tables


def story_drifts():
    rows = []
    for case, direction in (("EX", "X"), ("EY", "Y")):
        story_rows = []
        for story, drift in (("R", 0.003), ("3F", 0.002), ("2F", 0.001)):
            story_rows.append({"Story": story, "Direction": direction, "Drift": drift})
        rows += each_step(case, story_rows)
    # scaled RS drift combinations carry 0.7R, so this IS ΔM / h
    for combo, direction in (("_SCALED_SPECX_DRIFT", "X"), ("_SCALED_SPECY_DRIFT", "Y")):
        for story, drift in (("R", 0.0119), ("3F", 0.008), ("2F", 0.004)):
            rows.append({"Story": story, "Output Case": combo, "Step Type": "Max",
                         "Direction": direction, "Drift": drift})
    return rows


def story_forces():
    rows = []
    for story, dead_kN, live_kN in (("R", 1000.0, 200.0), ("3F", 2200.0, 450.0),
                                    ("2F", 3400.0, 700.0)):
        rows.append({"Story": story, "Output Case": "DEAD", "Location": "Bottom", "P": -dead_kN})
        rows.append({"Story": story, "Output Case": "LIVE", "Location": "Bottom", "P": -live_kN})
    for case, column in (("EX", "VX"), ("EY", "VY")):
        story_rows = []
        for story, shear_kN in (("R", 200.0), ("3F", 350.0), ("2F", 431.5)):
            story_rows.append({"Story": story, "Location": "Bottom", "P": 0.0, column: -shear_kN})
        rows += each_step(case, story_rows)
    return rows


# ============================================================================= combinations, piers
COMBOS = [
    # name, [(load, factor), ...]  -> Ev = 0.5 Ca I D = 0.22 D: dead 1.42 and 0.68
    ("_SCALED_SPECX", [("SpecX", V_KN / V_SPECX_KN)]),                 # 100 % of static
    ("_SCALED_SPECY", [("SpecY", V_KN / V_SPECY_KN)]),
    ("_SCALED_SPECX_DRIFT", [("SpecX", 0.7 * 8.5 * V_KN / V_SPECX_KN)]),   # includes 0.7R
    ("_SCALED_SPECY_DRIFT", [("SpecY", 0.7 * 8.5 * V_KN / V_SPECY_KN)]),
    ("U2X", [("DEAD", 1.42), ("LIVE", 0.5), ("EX", 1.0)]),
    ("U3X", [("DEAD", 0.68), ("EX", -1.0)]),
    ("U2Y", [("DEAD", 1.42), ("LIVE", 0.5), ("EY", 1.0)]),
    ("U3Y", [("DEAD", 0.68), ("EY", -1.0)]),
    ("U4", [("DEAD", 1.42), ("LIVE", 0.5), ("_SCALED_SPECX", 1.0)]),
    ("U5", [("DEAD", 1.42), ("LIVE", 0.5), ("_SCALED_SPECY", 1.0)]),
    ("OMEGA", [("DEAD", 1.42), ("LIVE", 0.5), ("EX", 2.8)]),
    ("ASD", [("DEAD", 1.0), ("EX", 0.714)]),
]


def combo_definitions():
    """ETABS v23 style: the Name only on the first row of each combination."""
    rows = []
    for name, loads in COMBOS:
        first = True
        for load_name, factor in loads:
            rows.append({"Name": name if first else "", "Load Name": load_name, "SF": factor})
            first = False
    return rows


def pier_tables():
    # P1 runs in X, P2 in Y, both 3.05 m x 0.2 m at every story
    sections = []
    pier_forces = []
    for story in STORIES:
        for pier in ("P1", "P2"):
            sections.append({"Story": story, "Pier": pier, "Width Bot": 3.05, "Thick Bot": 0.2})
    pier_forces += each_step("EX", [{"Story": "2F", "Pier": "P1", "V2": 100.0},
                                    {"Story": "3F", "Pier": "P1", "V2": 80.0}])
    pier_forces += each_step("EY", [{"Story": "2F", "Pier": "P2", "V2": 100.0},
                                    {"Story": "3F", "Pier": "P2", "V2": 80.0}])
    # A = 0.61 m2, S = 0.31 m3: sigma = -500/0.61 + 200/0.31 = -175 kPa (not cracked)
    pier_forces.append({"Story": "2F", "Pier": "P1", "Output Case": "U2X", "P": -500.0,
                        "M3": 200.0})
    return {"Pier Section Properties": sections, "Pier Forces": pier_forces}


def make_model():
    tables = definition_tables()
    tables.update(irregularity_tables())
    tables.update(pier_tables())
    tables["Base Reactions"] = base_reactions()
    tables["Story Drifts"] = story_drifts()
    tables["Story Forces"] = story_forces()
    tables["Load Combination Definitions"] = combo_definitions()
    tables["P-Delta Option Definition"] = [
        {"Load Pattern": "DEAD", "ScaleFactor": 1.0, "Automation Method": "Iterative Based on Loads"},
        {"Load Pattern": "LIVE", "ScaleFactor": 0.25}]
    combo_names = []
    for name, _ in COMBOS:
        combo_names.append(name)
    return FakeModel(tables, combos=combo_names)


def start_session():
    user_inputs = wizard_runner.default_user_inputs()
    user_inputs["ground_floor_area_m2"] = 100.0
    return wizard_runner.new_session(make_model(), user_inputs)


# ============================================================================= tests
# Status every step should give for this building (nothing to fix, so PASS or NOTE).
# Steps 6 to 11 always add NOTEs (code basis, assumptions), so they must be exactly NOTE.
EXPECTED_STATUS = {
    0: ("PASS", "NOTE"), 1: ("PASS", "NOTE"), 2: ("PASS", "NOTE"), 3: ("PASS", "NOTE"),
    4: ("PASS", "NOTE"), 5: ("PASS", "NOTE"), 6: ("NOTE",), 7: ("NOTE",), 8: ("NOTE",),
    9: ("NOTE",), 10: ("NOTE",), 11: ("NOTE",),
}


def show(result):
    """Text of a result, printed by pytest when an assert fails."""
    texts = []
    for message in result.messages:
        texts.append(f"{message['status']}: {message['text']}")
    for line in result.lines:
        if line["status"] not in ("PASS", "NOTE"):
            texts.append(f"{line['status']}: {line['label']} = {line['value']}")
    return "\n".join(texts)


def test_all_steps_run_and_give_the_expected_status():
    session = start_session()
    last_run = wizard_runner.run_all_until_block(session)
    for index, result in enumerate(session["results"]):
        assert result is not None, f"step {index} did not run (stopped after step {last_run})"
        assert result.status in EXPECTED_STATUS[index], f"step {index}:\n{show(result)}"
    assert last_run == len(step_list.STEPS) - 1


def test_key_numbers_of_the_chain():
    session = start_session()
    wizard_runner.run_all_until_block(session)
    shared = session["shared"]
    assert abs(shared["static_V_design_x"] - V_KN) < 1e-6
    assert abs(shared["etabs_base_shear_kN"]["EX"][1] - V_KN) < 1e-6
    assert round(shared["rs_scaling"]["design_x"]["percent_of_static"], 1) == 100.0
    assert shared["rs_scaling"]["drift_x"]["includes_0_7R"] is True
    assert round(shared["drift_max_dcr"], 3) == 0.714       # 0.003 x 5.95 / 0.025
    assert shared["redundancy_rho_x"] == 1.0
    assert shared["cracked_piers"] == []
    assert "U2X" in shared["seismic_strength_combos"]
    assert "ASD" not in shared["seismic_strength_combos"]   # E x 0.714 is ASD, not strength


def test_each_step_writes_only_its_writes_keys():
    session = start_session()
    for index, step in enumerate(step_list.STEPS):
        keys_before = set(session["shared"].keys())
        result = wizard_runner.run_step(session, index)
        assert result.status != "BLOCK", f"step {index}:\n{show(result)}"
        new_keys = set(session["shared"].keys()) - keys_before
        for key in new_keys:
            assert key in wizard_runner.step_writes(step), f"step {index} wrote '{key}'"


def test_recheck_from_step_6_gives_the_same_results():
    session = start_session()
    wizard_runner.run_all_until_block(session)
    first_dcr = session["shared"]["drift_max_dcr"]
    wizard_runner.recheck_from(session, 6)
    assert session["shared"]["drift_max_dcr"] == first_dcr
    assert session["results"][11] is not None
