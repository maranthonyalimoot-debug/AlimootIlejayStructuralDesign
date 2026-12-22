"""
step_05_irregularity.py - STEP 5: irregularities -> torsion -> analysis procedure.

Used by: step_list.py.

What it does
    A. Torsion (plan irregularity Type 1, NSCP Table 208-10 (verify) / UBC Table 16-M)
       - Irregular if δmax / δavg > 1.2 at any story in the seismic range, for ANY of the three
         eccentricity steps (no e, +e, -e). From "Story Max Over Avg Drifts".
       - Ax = (δmax / 1.2 δavg)^2, 1.0 <= Ax <= 3.0 (NSCP Eq. 208-18 (verify), UBC Eq. 30-16),
         from displacements WITH 5% accidental eccentricity, Ax = 1, no iteration (lead decision D1;
         UBC Table 16-M Type 1 "including accidental torsion"; ASCE 7-16 12.8.4.3).
         The model's eccentricity e_model (Ecc Ratio) is usually not 5%, so per story and per step
         k = +e, -e the displacements are brought to 5% (linear, nscp2015.displacement_at_5_percent):
             δ5 = δ0 + (0.05 / e_model) x (δk - δ0)
         Governing Ax = largest over the seismic stories and +e / -e. Ax with the ±e displacements
         used directly is shown as an upper bound (for information).
         e_model below 5% = BLOCK (below the code minimum).
       - Required eccentricity = 0.05 Ax. The Ecc Ratio of the design AND drift patterns must be at
         least that, else BLOCK. The RS cases' diaphragm eccentricity must be too (NOTE).
    B. Vertical irregularities (NSCP Table 208-9 (verify) / UBC Table 16-L)
       - Type 1 soft story from "Story Stiffness"; Type 2 mass from step 1 masses
         (a roof lighter than the floor below is not considered).
       - Drift-ratio exception: if no story drift ratio is more than 1.3 x the story above
         (top two stories not checked), Types 1 and 2 are waived (NSCP 208.4.5.3 (verify)).
       - Types 3, 4, 5 and plan Types 2 to 5 need geometry / strength: "Engineer to confirm".
    C. Sanity check of "Story Forces" (etabs_tables.section_cut_problems).
    D. Procedure: is dynamic analysis required? (nscp2015.dynamic_analysis_required, 75 m)
       The number of stories counted is the number in the seismic range only.

ETABS tables read
    "Story Max Over Avg Drifts", "Story Max Over Avg Displacements", "Story Stiffness",
    "Story Drifts", "Story Forces" (optional), "Diaphragm Max Over Avg Drifts" (optional),
    "Load Case Definitions - Response Spectrum" (optional, RS diaphragm eccentricity)

`shared` keys read     patterns, auto_seismic, eccentricity_steps (optional), rs_cases (optional),
                       seismic_stories, hn_m, story_mass_ton, period_T_x, period_T_y, seismic_params
`shared` keys written  is_irregular, irregularities, Ax_x, Ax_y, required_eccentricity, dynamic_required
"""

import nscp2015
import settings
from etabs_tables import (get_value, largest_abs, name_in_list, read_table, rows_where,
                          section_cut_problems, select_rows, to_number, to_text, value_for_name,
                          eccentricity_label)
from log_file import log
from step_result import StepResult

TITLE = "5 - Irregularities, Torsion and Procedure"
NEEDS = ["patterns", "auto_seismic", "seismic_stories", "hn_m", "story_mass_ton", "period_T_x",
         "period_T_y", "seismic_params"]
WRITES = ["is_irregular", "irregularities", "Ax_x", "Ax_y", "required_eccentricity", "dynamic_required"]

MAX_AVG_DRIFTS_TABLE = "Story Max Over Avg Drifts"
MAX_AVG_DISPLACEMENTS_TABLE = "Story Max Over Avg Displacements"
STIFFNESS_TABLE = "Story Stiffness"
STORY_DRIFTS_TABLE = "Story Drifts"
STORY_FORCES_TABLE = "Story Forces"
DIAPHRAGM_TABLE = "Diaphragm Max Over Avg Drifts"
RS_CASE_TABLE = "Load Case Definitions - Response Spectrum"
ECC_OVERWRITE_COLUMNS = ["Ecc Overwrite Story", "Ecc Overwrite Diaphragm", "Ecc Overwrite Length"]

# Which patterns (keys of shared["patterns"]) belong to each direction.
PATTERN_KEYS = {"x": ["design_x", "drift_x"], "y": ["design_y", "drift_y"]}

ENGINEER_TO_CONFIRM = [
    "Vertical Type 3 - Vertical geometric irregularity",
    "Vertical Type 4 - In-plane discontinuity in vertical lateral-force-resisting elements",
    "Vertical Type 5 - Discontinuity in capacity (weak story)",
    "Plan Type 2 - Re-entrant corners",
    "Plan Type 3 - Diaphragm discontinuity",
    "Plan Type 4 - Out-of-plane offsets",
    "Plan Type 5 - Nonparallel systems",
]


def run(model, shared):
    """Check irregularities, torsion and the analysis procedure. Returns a StepResult."""
    result = StepResult(TITLE)
    summary_rows = []                 # rows of the irregularity summary table
    irregularities = []               # text for every irregularity that counts
    _check_torsion(model, shared, result, summary_rows, irregularities)
    _show_diaphragm_ratios(model, shared, result)
    vertical_found = _check_vertical(model, shared, result, summary_rows, irregularities)
    for item in ENGINEER_TO_CONFIRM:
        summary_rows.append([item, "-", "Engineer to confirm", ""])
    result.add_message("NOTE", "Vertical Types 3, 4, 5 and plan Types 2 to 5 need the geometry and "
                               "strength of the building. Engineer to confirm them.")
    result.add_table("Irregularity summary", ["Irregularity", "Direction", "Result", "Where"], summary_rows)
    _check_story_forces(model, shared, result)

    shared["irregularities"] = irregularities
    shared["is_irregular"] = len(irregularities) > 0
    _check_procedure(shared, vertical_found, result)
    return result


# ----------------------------------------------------------------------------- small helpers
def _story_value(rows, pattern_name, story, column, step_number=None, direction=None):
    """Largest |value| of `column` for one pattern and story (None if missing)."""
    selected = select_rows(rows, case=pattern_name, story=story, step_number=step_number,
                           direction=direction)
    return largest_abs(selected, column)


def _eccentricity_ratio(shared, pattern_name):
    """Ecc Ratio typed in the auto-seismic pattern (parent row), or None if blank."""
    parent_row = value_for_name(shared["auto_seismic"], pattern_name)["parent"]
    return to_number(get_value(parent_row, "Ecc Ratio", "Eccentricity Ratio"))


def _step_numbers(shared, pattern_name):
    """{"no e": 1, "+e": 2, "-e": 3}: the Step Number of each eccentricity label (from step 0)."""
    step_numbers = {}
    for step_number in (1, 2, 3):
        step_numbers[eccentricity_label(shared, pattern_name, step_number)] = step_number
    return step_numbers


def _round_or_dash(value, digits=4):
    """Rounded number for a table, or '-' when there is no value."""
    if value is None:
        return "-"
    return round(value, digits)


# ----------------------------------------------------------------------------- A. torsion
def _check_torsion(model, shared, result, summary_rows, irregularities):
    """Torsional irregularity, Ax on the 5% basis, and the eccentricity gate."""
    drift_rows = read_table(model, MAX_AVG_DRIFTS_TABLE, result)
    displacement_rows = read_table(model, MAX_AVG_DISPLACEMENTS_TABLE, result)
    Ax_values = {}
    for direction in ("x", "y"):
        pattern_name = shared["patterns"]["design_" + direction]
        is_irregular = _torsion_ratio_check(drift_rows, shared, pattern_name, direction, result,
                                            summary_rows, irregularities)
        Ax_values[direction] = _governing_Ax(displacement_rows, shared, pattern_name, direction,
                                             is_irregular, result)
    if Ax_values["x"] is None or Ax_values["y"] is None:
        return                         # BLOCK already given; Ax is not written
    shared["Ax_x"] = Ax_values["x"]
    shared["Ax_y"] = Ax_values["y"]
    # required eccentricity = 0.05 Ax   (NSCP 208.5.7 (verify) / UBC 1630.6 and 1630.7)
    shared["required_eccentricity"] = nscp2015.required_eccentricity(max(Ax_values["x"], Ax_values["y"]))
    result.add_line("Required eccentricity 0.05 x max Ax", round(shared["required_eccentricity"], 4))
    _check_eccentricities(shared, Ax_values, result)
    _check_rs_eccentricity(model, shared, result)


def _torsion_ratio_check(drift_rows, shared, pattern_name, direction, result, summary_rows, irregularities):
    """δmax/δavg for all three eccentricity steps. Returns True if torsionally irregular."""
    table_rows = []
    worst = {"ratio": 0.0, "where": ""}
    for row in select_rows(drift_rows, case=pattern_name, direction=direction):
        story = to_text(row.get("Story"))
        ratio = to_number(row.get("Ratio"))
        if not name_in_list(story, shared["seismic_stories"]) or ratio is None:
            continue
        step_label = eccentricity_label(shared, pattern_name, row.get("Step Number"))
        table_rows.append([story, step_label, to_number(row.get("Max Drift")),
                           to_number(row.get("Avg Drift")), ratio])
        if ratio > worst["ratio"]:
            worst = {"ratio": ratio, "where": f"{story} ({step_label})"}

    result.add_table(f"Torsion {direction.upper()}: max / average story drift ('{pattern_name}', all steps)",
                     ["Story", "Eccentricity", "Max drift", "Avg drift", "Ratio"], table_rows)
    if not table_rows:
        result.add_message("WARN", f"No '{pattern_name}' rows with a 'Ratio' in '{MAX_AVG_DRIFTS_TABLE}' "
                                   f"for the seismic stories. Export that table with '{pattern_name}' selected.")
    is_irregular = nscp2015.is_torsionally_irregular(worst["ratio"])      # ratio > 1.2
    result.add_line(f"Torsion {direction.upper()}: largest δmax/δavg", round(worst["ratio"], 3), "",
                    f"<= {settings.TORSION_IRREGULAR_RATIO}", "NOTE" if is_irregular else "PASS")
    summary_rows.append(["Plan Type 1 - Torsional", direction.upper(),
                         "IRREGULAR" if is_irregular else "Regular", worst["where"]])
    if is_irregular:
        irregularities.append(f"Plan Type 1 - Torsional ({direction.upper()})")
    return is_irregular


def _story_displacements(displacement_rows, pattern_name, story, direction, step_numbers):
    """{"no e": {"max": m, "avg": m}, "+e": {...}, "-e": {...}} for one story, or None if a value
    is missing. Both numbers of one step come from the same row."""
    values = {}
    for label in ("no e", "+e", "-e"):
        step_number = step_numbers.get(label)
        if step_number is None:
            return None                        # this eccentricity case is not ticked in ETABS
        rows = select_rows(displacement_rows, case=pattern_name, story=story,
                           step_number=step_number, direction=direction)
        if not rows:
            return None
        delta_max = to_number(rows[0].get("Maximum"))
        delta_avg = to_number(rows[0].get("Average"))
        if delta_max is None or delta_avg is None:
            return None
        values[label] = {"max": delta_max, "avg": delta_avg}
    return values


def _ratio(delta_max, delta_avg):
    """δmax / δavg, or None when δavg is 0."""
    if delta_avg == 0:
        return None
    return delta_max / delta_avg


def _story_Ax(story, values, e_model):
    """Ratios and Ax of one story: at the model eccentricity and brought to 5% (lead decision D1)."""
    row = {"story": story, "ratio_no_e": _ratio(values["no e"]["max"], values["no e"]["avg"])}
    use_steps_directly = abs(e_model - settings.CODE_MINIMUM_ECCENTRICITY) <= settings.ECCENTRICITY_TOLERANCE
    Ax_5_values = []
    Ax_direct_values = []
    for label in ("+e", "-e"):
        delta_max = values[label]["max"]
        delta_avg = values[label]["avg"]
        if use_steps_directly:
            max_5, avg_5 = delta_max, delta_avg                  # the model already has 5%
        else:
            # δ5 = δ0 + (0.05 / e_model)(δk - δ0)   (linear in e; NSCP Eq. 208-18 basis (verify))
            max_5 = nscp2015.displacement_at_5_percent(values["no e"]["max"], delta_max, e_model)
            avg_5 = nscp2015.displacement_at_5_percent(values["no e"]["avg"], delta_avg, e_model)
        row["ratio_" + label] = _ratio(delta_max, delta_avg)
        row["ratio_5_" + label] = _ratio(max_5, avg_5)
        Ax_5_values.append(nscp2015.torsional_amplification_Ax(max_5, avg_5))   # (δmax/1.2δavg)², 1..3
        Ax_direct_values.append(nscp2015.torsional_amplification_Ax(delta_max, delta_avg))
    row["Ax_5"] = max(Ax_5_values)
    row["Ax_direct"] = max(Ax_direct_values)
    return row


def _usable_model_eccentricity(shared, pattern_name, result):
    """e_model of the pattern. None (BLOCK) if blank or zero. BLOCK also if below 5% (but returned)."""
    e_model = _eccentricity_ratio(shared, pattern_name)
    if e_model is None or e_model <= 0:
        result.add_message("BLOCK", f"Pattern '{pattern_name}': 'Ecc Ratio' is blank or zero, so Ax cannot "
                                    "be found. Set the eccentricity (at least 0.05) in the auto-seismic "
                                    "pattern, run, then Re-check.")
        return None
    if e_model < settings.CODE_MINIMUM_ECCENTRICITY - settings.ECCENTRICITY_TOLERANCE:
        result.add_message("BLOCK", f"Pattern '{pattern_name}': Ecc Ratio {e_model} is below the 5% code "
                                    "minimum (NSCP 208.5.7 (verify) / UBC 1630.6). Set it to at least the "
                                    "required value shown below, run, then Re-check.")
    return e_model


def _Ax_story_rows(displacement_rows, shared, pattern_name, direction, e_model, result):
    """_story_Ax() for every seismic story that has all the numbers. WARN names the others."""
    step_numbers = _step_numbers(shared, pattern_name)
    story_rows = []
    missing_stories = []
    for story in shared["seismic_stories"]:
        values = _story_displacements(displacement_rows, pattern_name, story, direction, step_numbers)
        if values is None:
            missing_stories.append(story)
            continue
        story_rows.append(_story_Ax(story, values, e_model))
    if missing_stories and story_rows:
        result.add_message("WARN", f"'{MAX_AVG_DISPLACEMENTS_TABLE}', '{pattern_name}' {direction.upper()}: "
                                   f"'Maximum'/'Average' missing for {', '.join(missing_stories)} (no e, +e or "
                                   "-e). Those stories are left out of Ax. Export the table with all steps.")
    return story_rows


def _governing_Ax(displacement_rows, shared, pattern_name, direction, is_irregular, result):
    """Governing Ax (5% basis) over the seismic stories and ±e. None (BLOCK) if it cannot be found."""
    e_model = _usable_model_eccentricity(shared, pattern_name, result)
    if e_model is None:
        return None
    story_rows = _Ax_story_rows(displacement_rows, shared, pattern_name, direction, e_model, result)
    if not story_rows:
        result.add_message("BLOCK", f"No '{pattern_name}' rows (no e, +e, -e) in "
                                    f"'{MAX_AVG_DISPLACEMENTS_TABLE}' for the seismic stories. Export that "
                                    f"table with '{pattern_name}' selected, then Re-check.")
        return None
    _add_Ax_table(story_rows, pattern_name, direction, e_model, result)
    Ax_5 = 1.0
    Ax_direct = 1.0
    for row in story_rows:
        Ax_5 = max(Ax_5, row["Ax_5"])
        Ax_direct = max(Ax_direct, row["Ax_direct"])
    result.add_line(f"Ax {direction.upper()} using ±e directly (upper bound, information)", round(Ax_direct, 4))
    if not is_irregular:
        result.add_message("NOTE", f"Not torsionally irregular in {direction.upper()}, so Ax = 1.0 "
                                   f"(largest computed value on the 5% basis was {Ax_5:.3f}).")
        Ax_5 = 1.0
    result.add_line(f"Ax {direction.upper()} (governing, 5% eccentricity basis)", round(Ax_5, 4), "",
                    "1.0 to 3.0")
    log(f"Ax {direction}: 5% basis {Ax_5}, ±e directly {Ax_direct}, e_model {e_model}")
    return Ax_5


def _add_Ax_table(story_rows, pattern_name, direction, e_model, result):
    """Per-story table of δmax/δavg at no e, ±e, at 5%, and Ax at 5%."""
    table_rows = []
    for row in story_rows:
        table_rows.append([row["story"], _round_or_dash(row["ratio_no_e"]), _round_or_dash(row["ratio_+e"]),
                           _round_or_dash(row["ratio_-e"]), _round_or_dash(row["ratio_5_+e"]),
                           _round_or_dash(row["ratio_5_-e"]), round(row["Ax_5"], 4)])
    result.add_table(f"Ax {direction.upper()} from '{pattern_name}' displacements "
                     f"(model e = {e_model}, brought to 5%)",
                     ["Story", "δmax/δavg no e", "δmax/δavg +e", "δmax/δavg -e", "at 5% (+e)",
                      "at 5% (-e)", "Ax at 5%"], table_rows)


def _check_eccentricities(shared, Ax_values, result):
    """The Ecc Ratio of the design AND drift patterns must be >= 0.05 Ax. BLOCK if lower."""
    for direction, pattern_keys in PATTERN_KEYS.items():
        required = nscp2015.required_eccentricity(Ax_values[direction])      # e = 0.05 Ax
        for pattern_key in pattern_keys:
            pattern_name = shared["patterns"].get(pattern_key, "")
            if pattern_name == "":
                continue
            e_model = _eccentricity_ratio(shared, pattern_name)
            limit_text = f">= {required:.4f} (0.05 x Ax {direction.upper()})"
            if e_model is None or e_model < required - settings.ECCENTRICITY_TOLERANCE:
                result.add_line(f"Eccentricity of '{pattern_name}'", e_model, "", limit_text, "BLOCK")
                result.add_message("BLOCK", f"Set the Ecc Ratio of '{pattern_name}' to at least "
                                            f"{required:.4f} (and the RS cases' diaphragm eccentricity), "
                                            "re-run, then Re-check.")
            else:
                result.add_line(f"Eccentricity of '{pattern_name}'", e_model, "", limit_text, "PASS")
            _note_eccentricity_overwrites(shared, pattern_name, result)


def _note_eccentricity_overwrites(shared, pattern_name, result):
    """NOTE when the pattern has "Ecc Overwrite ..." cells filled (they are not checked here)."""
    parent_row = value_for_name(shared["auto_seismic"], pattern_name)["parent"]
    filled = []
    for column in ECC_OVERWRITE_COLUMNS:
        if to_text(parent_row.get(column)) != "":
            filled.append(f"{column} = {to_text(parent_row.get(column))}")
    if filled:
        result.add_message("NOTE", f"Pattern '{pattern_name}' has eccentricity overwrites ({', '.join(filled)}). "
                                   "Only the Ecc Ratio is checked here; check that the overwritten lengths "
                                   "are at least the required eccentricity x the building dimension.")


def _check_rs_eccentricity(model, shared, result):
    """The RS cases' diaphragm eccentricity must also be >= the required value (NOTE / WARN)."""
    required = shared["required_eccentricity"]
    rows = read_table(model, RS_CASE_TABLE, result, required=False)
    rs_case_names = []
    for rs_case in shared.get("rs_cases", {}).values():
        if rs_case == "":
            continue                                   # no RS case in this direction
        rs_case_names.append(rs_case)
        e_rs = _rs_diaphragm_eccentricity(rows, rs_case)
        if e_rs is None:
            continue
        status = "PASS" if e_rs >= required - settings.ECCENTRICITY_TOLERANCE else "WARN"
        result.add_line(f"Diaphragm eccentricity of RS case '{rs_case}'", e_rs, "", f">= {required:.4f}", status)
    result.add_message("NOTE", f"The response spectrum cases ({', '.join(rs_case_names) or 'none found'}) "
                               f"must also have a diaphragm eccentricity of at least {required:.4f} "
                               "(Define > Load Cases > the RS case > Diaphragm Eccentricity). Check it in ETABS.")


def _rs_diaphragm_eccentricity(rs_definition_rows, rs_case):
    """Diaphragm eccentricity ratio of an RS case from its definition row, or None if not there."""
    definition_rows = rows_where(rs_definition_rows, "Name", rs_case)
    if not definition_rows:
        return None
    return to_number(get_value(definition_rows[0], "Diaph Ecc Ratio", "Ecc Ratio", "Eccentricity Ratio"))


def _show_diaphragm_ratios(model, shared, result):
    """Optional: diaphragm max/avg drift ratio per story. Direction = last letter of Item."""
    rows = read_table(model, DIAPHRAGM_TABLE, result, required=False)
    if not rows:
        result.add_message("NOTE", f"Export table '{DIAPHRAGM_TABLE}' to see the ratios per diaphragm.")
        return
    table_rows = []
    for direction in ("x", "y"):
        pattern_name = shared["patterns"]["design_" + direction]
        for row in select_rows(rows, case=pattern_name):
            item = to_text(row.get("Item"))
            story = to_text(row.get("Story"))
            if not name_in_list(story, shared["seismic_stories"]) or not item.upper().endswith(direction.upper()):
                continue
            step_label = eccentricity_label(shared, pattern_name, row.get("Step Number"))
            table_rows.append([story, pattern_name, step_label, item, to_number(row.get("Ratio"))])
    result.add_table("Diaphragm max / average drift (for information)",
                     ["Story", "Pattern", "Eccentricity", "Item", "Ratio"], table_rows)


# ----------------------------------------------------------------------------- B. vertical
def _check_vertical(model, shared, result, summary_rows, irregularities):
    """Soft story and mass irregularity, with the drift-ratio exception. Returns True if any counts."""
    exception = {}
    for direction in ("x", "y"):
        exception[direction] = _drift_ratio_exception(model, shared, direction, result)
    result.add_message("NOTE", f"The drift-ratio exception uses 'Drift' from '{STORY_DRIFTS_TABLE}' (the "
                               "largest drift ratio of the story, i.e. at a corner). The code computes it "
                               "neglecting torsion, so the average drift would also be acceptable; the "
                               "corner drift is kept here.")
    found_any = False
    for direction in ("x", "y"):
        soft_stories = _soft_stories(model, shared, direction, result)
        if _record_vertical("Vertical Type 1 - Soft story", direction.upper(), soft_stories,
                            exception[direction], summary_rows, irregularities):
            found_any = True

    heavy_stories = _mass_irregular_stories(shared, result)
    both_waived = exception["x"] and exception["y"]
    if _record_vertical("Vertical Type 2 - Mass", "X, Y", heavy_stories, both_waived,
                        summary_rows, irregularities):
        found_any = True
    return found_any


def _record_vertical(name, direction_text, stories_found, waived, summary_rows, irregularities):
    """Add one summary row. Returns True if the irregularity counts (found and not waived)."""
    where = ", ".join(stories_found)
    if not stories_found:
        summary_rows.append([name, direction_text, "Regular", ""])
        return False
    if waived:
        summary_rows.append([name, direction_text, "Waived by the drift-ratio exception", where])
        return False
    summary_rows.append([name, direction_text, "IRREGULAR", where])
    irregularities.append(f"{name} ({direction_text}) at {where}")
    return True


def _stiffness_per_story(model, shared, pattern_name, direction, result):
    """{story: stiffness kN/m} from "Story Stiffness", step 1. WARN names stories without a number."""
    rows = read_table(model, STIFFNESS_TABLE, result)
    column = "Stiff " + direction.upper()
    stiffness = {}
    missing_stories = []
    for story in shared["seismic_stories"]:
        k = _story_value(rows, pattern_name, story, column, step_number=1)
        if k is None:
            missing_stories.append(story)
        else:
            stiffness[story] = k
    if missing_stories:
        result.add_message("WARN", f"'{STIFFNESS_TABLE}', '{pattern_name}' step 1: '{column}' missing for "
                                   f"{', '.join(missing_stories)}. Those stories were not checked for a "
                                   "soft story. Export the table with that pattern selected.")
    return stiffness


def _soft_stories(model, shared, direction, result):
    """Stories with stiffness < 70% of the story above or < 80% of the 3 above (step 1 stiffness)."""
    pattern_name = shared["patterns"]["design_" + direction]
    stiffness = _stiffness_per_story(model, shared, pattern_name, direction, result)
    stories = shared["seismic_stories"]
    soft_stories = []
    table_rows = []
    for index, story in enumerate(stories):
        k = stiffness.get(story)
        if k is None:
            continue
        k_above = _stiffness_above(stiffness, stories, index, 1)
        k_avg_3_above = _stiffness_above(stiffness, stories, index, 3)
        is_soft = nscp2015.is_soft_story(k, k_above, k_avg_3_above)    # k < 0.7 k_above or < 0.8 avg 3
        table_rows.append([story, round(k, 1), _round_or_dash(k_above, 1), _round_or_dash(k_avg_3_above, 1),
                           "SOFT" if is_soft else "ok"])
        if is_soft:
            soft_stories.append(story)
    result.add_table(f"Soft story {direction.upper()} ('{pattern_name}' step 1, kN/m)",
                     ["Story", "k", "k above", "avg k of 3 above", "Result"], table_rows)
    return soft_stories


def _stiffness_above(stiffness, stories, index, how_many):
    """Average stiffness of the `how_many` stories directly above. None if there are not enough."""
    if index < how_many:
        return None
    total = 0.0
    for story in stories[index - how_many:index]:
        if story not in stiffness:
            return None
        total = total + stiffness[story]
    return total / how_many


def _seismic_story_masses(shared, result):
    """{story: mass ton} for the seismic stories. Stories without a mass are left out (WARN)."""
    masses = {}
    missing_stories = []
    for story in shared["seismic_stories"]:
        mass_ton = value_for_name(shared["story_mass_ton"], story)
        if mass_ton is None:
            missing_stories.append(story)
        else:
            masses[story] = mass_ton
    if missing_stories:
        result.add_message("WARN", f"No mass for {', '.join(missing_stories)} (see step 1), so they were not "
                                   "checked for a mass irregularity.")
    return masses


def _mass_irregular_stories(shared, result):
    """Stories whose mass is > 150% of an adjacent story. A roof lighter than the floor below is skipped."""
    stories = shared["seismic_stories"]
    masses = _seismic_story_masses(shared, result)
    skip_roof = (len(stories) > 1 and stories[0] in masses and stories[1] in masses
                 and masses[stories[0]] < masses[stories[1]])
    if skip_roof:
        result.add_message("NOTE", f"The roof ({stories[0]}) is lighter than the floor below, so it is not "
                                   "considered in the mass irregularity check.")
    heavy_stories = []
    table_rows = []
    for index, story in enumerate(stories):
        if story not in masses:
            continue
        result_text = "-" if (skip_roof and index == 0) else "ok"
        for neighbour in _adjacent_stories(stories, index, skip_roof):
            if neighbour in masses and nscp2015.is_mass_irregular(masses[story], masses[neighbour]):
                result_text = f"HEAVY (> 150% of {neighbour})"          # m > 1.5 m_adjacent
        if result_text.startswith("HEAVY"):
            heavy_stories.append(story)
        table_rows.append([story, round(masses[story], 1), result_text])
    result.add_table("Mass irregularity (ton)", ["Story", "Mass", "Result"], table_rows)
    return heavy_stories


def _adjacent_stories(stories, index, skip_roof):
    """The stories just above and below (inside the seismic range). The roof is left out if skipped."""
    if skip_roof and index == 0:
        return []
    neighbours = []
    if index - 1 >= 0 and not (skip_roof and index - 1 == 0):
        neighbours.append(stories[index - 1])
    if index + 1 < len(stories):
        neighbours.append(stories[index + 1])
    return neighbours


def _drift_ratio_exception(model, shared, direction, result):
    """True if no story drift ratio is > 1.3 x the story above (top two stories not checked)."""
    pattern_name = shared["patterns"]["design_" + direction]
    rows = read_table(model, STORY_DRIFTS_TABLE, result)
    stories = shared["seismic_stories"]
    exception_applies = True
    table_rows = []
    for index in range(2, len(stories)):
        drift_ratio = _story_value(rows, pattern_name, stories[index], "Drift", 1, direction)
        drift_ratio_above = _story_value(rows, pattern_name, stories[index - 1], "Drift", 1, direction)
        if drift_ratio is None or drift_ratio_above is None:
            table_rows.append([stories[index], _round_or_dash(drift_ratio, 6),
                               _round_or_dash(drift_ratio_above, 6), "missing - not checked"])
            continue
        passes = nscp2015.drift_ratio_exception_applies(drift_ratio, drift_ratio_above)   # <= 1.3 x above
        table_rows.append([stories[index], drift_ratio, drift_ratio_above, "ok" if passes else "> 1.3 x above"])
        if not passes:
            exception_applies = False
    result.add_table(f"Drift-ratio exception {direction.upper()} ('{pattern_name}' step 1)",
                     ["Story", "Drift ratio", "Drift ratio above", "Result"], table_rows)
    status_text = "applies (Types 1 and 2 waived)" if exception_applies else "does not apply"
    result.add_line(f"Drift-ratio exception {direction.upper()}", status_text)
    return exception_applies


# ----------------------------------------------------------------------------- C. sanity check
def _check_story_forces(model, shared, result):
    """WARN where shear drops going down, or a lateral case shows axial force (bad section cut?)."""
    rows = read_table(model, STORY_FORCES_TABLE, result, required=False)
    if not rows:
        result.add_message("NOTE", f"Export table '{STORY_FORCES_TABLE}' to run the section-cut sanity check.")
        return
    for direction in ("x", "y"):
        pattern_name = shared["patterns"]["design_" + direction]
        suspect_stories = section_cut_problems(rows, pattern_name, shared["seismic_stories"], direction)
        for story in suspect_stories:
            result.add_message("WARN", f"Possible bad section cut at {story} ('{pattern_name}'): story shear "
                                       "drops going down or the lateral case shows axial force. Stiffness and "
                                       "P-delta results there are unreliable. Check the story/section cut.")


# ----------------------------------------------------------------------------- D. procedure
def _check_procedure(shared, vertical_found, result):
    """Is the dynamic procedure required? Stories counted = stories in the seismic range."""
    params = shared["seismic_params"]
    number_of_stories = len(shared["seismic_stories"])
    period_T = max(shared["period_T_x"], shared["period_T_y"])
    dynamic_required, reasons = nscp2015.dynamic_analysis_required(
        params["zone"], shared["hn_m"], number_of_stories, shared["is_irregular"],
        vertical_found, params["soil_type"], period_T)               # NSCP 208.4.8.3 (verify), 75 m
    shared["dynamic_required"] = dynamic_required

    result.add_line("Building is irregular", "Yes" if shared["is_irregular"] else "No")
    for text in shared["irregularities"]:
        result.add_message("NOTE", f"Irregularity: {text}")
    result.add_line("Stories in the seismic range / hn", f"{number_of_stories} / {shared['hn_m']:.2f} m")
    if dynamic_required:
        result.add_line("Dynamic analysis required", "Yes", "", "", "WARN")
        result.add_message("WARN", "Dynamic analysis required: " + " ".join(reasons))
    else:
        result.add_line("Dynamic analysis required", "No")
