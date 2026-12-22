"""
step_10_wall_cracking.py - STEP 10: which wall piers crack under the seismic strength combinations.

Used by: step_list.py (the wizard).

What it does (REPORT ONLY - the tool does not change ETABS)
    For each pier and story, under every seismic strength combination:
        σt = P / A + |M3| / S              # extreme fibre stress, tension positive (kPa)
        A = l_w x t_w,  S = t_w x l_w² / 6 # RECTANGLE, l_w = pier length, t_w = thickness (m)
    P is the ETABS pier axial force as read (compression NEGATIVE), so compression lowers σt.
    σt > cracking stress (you type it in, e.g. fr = 0.62 sqrt(f'c), NSCP 419.2.3.1 (verify))
    -> CRACKED.
    Suggested stiffness modifier: 0.35 cracked, 0.70 uncracked
    (per ACI 318 / NSCP 406.6.3.1.1 (verify); engineer's judgment).
    If you change modifiers in ETABS, re-run the analysis and Re-check from step 2.

Which combinations are "seismic strength combinations"
    etabs_tables.seismic_strength_combos (the same rule as step 11): combinations with a design
    seismic pattern, an RS case or a scaled design RS combination AND a dead-type load.
    The scaled RS combinations themselves are left out.

ETABS tables read
    "Load Combination Definitions"                                    - optional
    "Pier Forces" (Story, Pier, Output Case, P, M3)                   - optional
    "Pier Section Properties" (Story, Pier, Width Bot, Thick Bot)     - optional
        (column names not confirmed for v23: etabs_tables.read_pier_sections tries others too)

`shared` keys
    reads  : patterns, rs_cases, scaled_combos, user_inputs["wall_cracking_stress_kPa"]
    writes : cracked_piers  (list of (pier, story) found cracked; only when the check ran)
"""

import nscp2015
from etabs_tables import (read_table, select_rows, same_name, to_number, to_text,
                          read_combo_factors, seismic_strength_combos, read_pier_sections,
                          COMBO_TABLE)
from log_file import log
from step_result import StepResult

TITLE = "10 - Wall Cracking"

NEEDS = ["patterns", "rs_cases", "scaled_combos"]
WRITES = ["cracked_piers"]

MODIFIER_CRACKED = 0.35
MODIFIER_UNCRACKED = 0.70

EXPORT_HELP = (f"Export (or show) '{COMBO_TABLE}', 'Pier Forces' (for the seismic strength "
               f"combinations) and 'Pier Section Properties', then Re-check.")


def run(model, shared):
    """Step 10. Returns a StepResult."""
    result = StepResult(TITLE)
    cracking_stress_kPa = _cracking_stress_kPa(shared, result)
    if cracking_stress_kPa is None:
        return result
    inputs = _read_inputs(model, shared, result)
    if inputs is None:
        return result
    largest = _largest_stress(result, inputs["pier_rows"], inputs["combos"], inputs["sections"])
    log(f"Wall cracking: {len(largest)} pier-stories checked")
    if not largest:
        result.add_message("NOTE", "No Pier Forces rows for those combinations. " + EXPORT_HELP)
        return result
    _report(result, shared, largest, cracking_stress_kPa)
    return result


# ----------------------------------------------------------------------------- inputs
def _cracking_stress_kPa(shared, result):
    """The cracking stress the engineer typed in, kPa. None (and a NOTE) if not typed."""
    cracking_stress_kPa = to_number(shared["user_inputs"].get("wall_cracking_stress_kPa"))
    if not cracking_stress_kPa:
        example_kPa = nscp2015.cracking_stress_default_kPa(28.0)    # fr = 0.62 sqrt(f'c)
        result.add_message("NOTE", f"Type the cracking stress (kPa) in the Inputs... window. Example: "
                                   f"0.62 sqrt(28 MPa) = {example_kPa:.0f} kPa.")
        return None
    result.add_line("Cracking stress used", cracking_stress_kPa, "kPa", "", "PASS")
    return cracking_stress_kPa


def _read_inputs(model, shared, result):
    """Read the 3 tables. Returns {"combos", "pier_rows", "sections"} or None (NOTE added)."""
    combo_factors = read_combo_factors(model, result)
    if combo_factors is None:
        result.add_message("NOTE", f"Table '{COMBO_TABLE}' not found. " + EXPORT_HELP)
        return None
    combos = seismic_strength_combos(combo_factors, shared)
    if not combos:
        result.add_message("NOTE", "No strength combination with seismic and dead load was "
                                   "found (see step 11).")
        return None
    model.show_combos(combos)                         # so ETABS gives Pier Forces for them
    result.add_message("NOTE", "Seismic strength combinations used: " + ", ".join(combos))
    pier_rows = read_table(model, "Pier Forces", result, required=False)
    section_rows = read_table(model, "Pier Section Properties", result, required=False)
    if not pier_rows or not section_rows:
        result.add_message("NOTE", "Pier tables not found. " + EXPORT_HELP)
        return None
    return {"combos": combos, "pier_rows": pier_rows,
            "sections": read_pier_sections(section_rows)}


# ----------------------------------------------------------------------------- stresses
def _largest_stress(result, pier_rows, combos, sections):
    """{(pier, story): {"sigma_kPa", "combo"}} = largest σt over all seismic combinations."""
    largest = {}
    skipped = 0
    for combo in combos:
        for row in select_rows(pier_rows, case=combo):
            pier = to_text(row.get("Pier"))
            story = to_text(row.get("Story"))
            section = _section_for(sections, pier, story)
            sigma_kPa = _sigma_t_kPa(row, section)
            if sigma_kPa is None:
                skipped = skipped + 1
                continue
            key = (pier, story)
            if key not in largest or sigma_kPa > largest[key]["sigma_kPa"]:
                largest[key] = {"sigma_kPa": sigma_kPa, "combo": combo}
    if skipped:
        result.add_message("WARN", f"{skipped} 'Pier Forces' rows were skipped (no section size "
                                   f"in 'Pier Section Properties', or blank P / M3).")
    return largest


def _sigma_t_kPa(row, section):
    """Extreme fibre tension stress of one Pier Forces row, kPa (tension positive). None if unknown."""
    P_kN = to_number(row.get("P"))
    M3_kNm = to_number(row.get("M3"))
    if section is None or P_kN is None or M3_kNm is None:
        return None
    length_m = section["length_m"]
    thickness_m = section["thickness_m"]
    area_m2 = length_m * thickness_m                        # A = l_w t_w
    section_modulus_m3 = thickness_m * length_m ** 2 / 6.0  # S = t_w l_w² / 6 (rectangle)
    return nscp2015.wall_extreme_tension_stress_kPa(P_kN, M3_kNm, area_m2, section_modulus_m3)


def _section_for(sections, pier, story):
    """The {"length_m", "thickness_m"} of (pier, story), names not case sensitive. None if not there."""
    for (section_pier, section_story), section in sections.items():
        if same_name(section_pier, pier) and same_name(section_story, story):
            return section
    return None


# ----------------------------------------------------------------------------- report
def _report(result, shared, largest, cracking_stress_kPa):
    """Table of every pier / story, and the cracked list (pier, story) in shared."""
    table_rows = []
    cracked = []
    for (pier, story), item in largest.items():
        is_cracked = item["sigma_kPa"] > cracking_stress_kPa
        if is_cracked:
            cracked.append((pier, story))
        modifier = MODIFIER_CRACKED if is_cracked else MODIFIER_UNCRACKED
        table_rows.append([pier, story, round(item["sigma_kPa"], 0), item["combo"],
                           "YES" if is_cracked else "NO", modifier])
    result.add_table("Wall cracking per pier and story",
                     ["Pier", "Story", "Max sigma_t (kPa)", "Combination", "Cracked?",
                      "Suggested modifier"], table_rows)
    shared["cracked_piers"] = cracked
    result.add_line("Cracked pier-stories", len(cracked), f"of {len(table_rows)}",
                    f"sigma_t > {cracking_stress_kPa:.0f} kPa", "NOTE")
    result.add_message("NOTE", f"Suggested modifiers: {MODIFIER_CRACKED} cracked, "
                               f"{MODIFIER_UNCRACKED} uncracked, per ACI 318 / NSCP 406.6.3.1.1 "
                               f"(verify); engineer's judgment. The tool does not change ETABS. "
                               f"If you change modifiers, re-run ETABS and Re-check from step 2.")
    result.add_message("NOTE", "S = t_w l_w² / 6 assumes a RECTANGULAR pier. For flanged piers "
                               "(L, T, C shapes) S is wrong: check those piers by hand.")
