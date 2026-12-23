"""
step_07_drift.py - STEP 7: story drift check, static (ELF) and response spectrum (RS).

Used by: step_list.py (the wizard).

What it does
    For every story in the seismic range it checks
        ΔM = 0.7 R ΔS                                       # NSCP Eq. 208-17 (verify) / UBC Eq. 30-17
        ΔM / h <= 0.025 (T < 0.7 s) or 0.020 (T >= 0.7 s)   # NSCP 208.5.10.2 (verify) / UBC 1630.10.2
    T for the limit = modal period of that direction (period_T_x / period_T_y).
    Any DCR > 1 -> BLOCK (the user's rule: go on only when drift passes).

Static drift (lead decision D3: exact linear scaling, no guessing)
    The drift pattern of each direction (e.g. EX_DRIFT), or the design pattern if the model has
    no drift pattern. Each eccentricity step (no e, +e, -e) separately. ETABS results are linear,
    so the ETABS drift is scaled to the hand-calculated static drift base shear:
        ΔS / h = ETABS drift x V_static_drift / V_ETABS
        ΔM / h = ETABS drift x 0.7R x V_static_drift / V_ETABS
    V_ETABS = raw ETABS base shear of that pattern and step, from shared["etabs_base_shear_kN"]
    (step 4). If that key is missing, "Base Reactions" is read here instead.
    (If the load case already carries 0.7R, V_ETABS = 0.7R x V_static and the scale is 1.0.)

RS drift
    The scaled drift combinations (_SCALED_SPECX_DRIFT / _SCALED_SPECY_DRIFT), Step Type Max.
    0.7R inside the combination? Step 6 decided it: shared["rs_scaling"][key]["includes_0_7R"].
    "DCR at 100% scaling" = DCR x factor_needed_100 / factor_now (what the DCR would be if the
    combination were scaled to 100 % of the static base shear).

About the ETABS "Story Drifts" table
    "Drift" is the largest drift of all points of the story (corner drift), and it is already a
    RATIO (story drift / story height), not a length.

ETABS tables read
    "Story Drifts", "Base Reactions" (only if etabs_base_shear_kN is missing),
    "Diaphragm Max Over Avg Drifts" (optional, info only)

`shared` keys
    reads  : seismic_stories, patterns, scaled_combos, rs_scaling, period_T_x/y, seismic_params["R"],
             static_V_design_x/y, static_V_drift_x/y;
             optional: etabs_base_shear_kN, eccentricity_steps, dynamic_required,
             pattern_story_range (drift is checked over the drift pattern's own stories)
    writes : drift_max_dcr  (largest DCR of all drift results)
"""

import settings
import nscp2015
from etabs_tables import (read_table, select_rows, largest_abs, value_for_name, name_in_list,
                          eccentricity_label, to_text)
from log_file import log
from step_result import StepResult

TITLE = "7 - Story Drift"

NEEDS = ["seismic_stories", "patterns", "scaled_combos", "rs_scaling", "period_T_x", "period_T_y",
         "seismic_params", "static_V_design_x", "static_V_design_y", "static_V_drift_x",
         "static_V_drift_y"]
WRITES = ["drift_max_dcr"]

STEP_NUMBERS = [1, 2, 3]          # no e, +e, -e (see etabs_tables.eccentricity_label)

TABLE_HEADERS = ["Result", "Story", "ETABS Drift (ratio)", "Scale to ΔM/h", "ΔM / h", "Limit",
                 "DCR", "DCR at 100% scaling", "OK?"]


def run(model, shared):
    """Step 7. Returns a StepResult."""
    result = StepResult(TITLE)
    drift_rows = read_table(model, "Story Drifts", result)
    largest_dcr = 0.0
    for direction in ("x", "y"):
        limit_ratio = _limit_line(result, shared, direction)
        _note_drift_range(result, shared, direction)
        static_checks = _static_drifts(model, shared, result, drift_rows, direction)
        dcr = _report(result, f"Static drift {direction.upper()}", static_checks, limit_ratio)
        largest_dcr = max(largest_dcr, dcr)
        rs_checks = _rs_drifts(shared, result, drift_rows, direction)
        dcr = _report(result, f"RS drift {direction.upper()}", rs_checks, limit_ratio)
        largest_dcr = max(largest_dcr, dcr)
    shared["drift_max_dcr"] = largest_dcr
    log(f"Drift: largest DCR = {largest_dcr:.3f}")
    _diaphragm_info(model, shared, result)
    _closing_notes(result, shared)
    return result


def _note_drift_range(result, shared, direction):
    """Report the stories checked for drift when the drift pattern's range is not the design range."""
    drift_pattern = shared["patterns"].get(f"drift_{direction}", "")
    if not drift_pattern:
        return
    drift_stories = _stories_of(shared, drift_pattern)
    if len(drift_stories) == len(shared["seismic_stories"]):
        return
    result.add_message("NOTE", f"Drift {direction.upper()} is checked over the stories of '{drift_pattern}' "
                               f"as set in ETABS: {drift_stories[-1]} to {drift_stories[0]}.")


# ----------------------------------------------------------------------------- one check
def _limit_line(result, shared, direction):
    """Add the drift limit line for one direction and return the limit (ratio of h)."""
    period_T = shared[f"period_T_{direction}"]
    limit_ratio = nscp2015.drift_limit_ratio(period_T)    # NSCP 208.5.10.2 (verify)
    result.add_line(f"Drift limit {direction.upper()} (T = {period_T} s)", limit_ratio, "x h",
                    "", "PASS")
    return limit_ratio


def _drift_check(label, story, drift_etabs, scale_to_M, limit_ratio, scale_to_100=None):
    """
    One drift check as a dict. scale_to_M turns the ETABS drift ratio into ΔM / h.
    scale_to_100 = factor_needed_100 / factor_now (RS only), None if not known.
    """
    drift_M = drift_etabs * scale_to_M                 # ΔM / h
    dcr = drift_M / limit_ratio                        # DCR = (ΔM / h) / limit
    dcr_100 = None
    if scale_to_100 is not None:
        dcr_100 = dcr * scale_to_100                   # DCR if the combo is scaled to 100 %
    return {"label": label, "story": story, "drift_etabs": drift_etabs,
            "scale_to_M": scale_to_M, "drift_M": drift_M, "limit": limit_ratio,
            "dcr": dcr, "dcr_100": dcr_100}


def _largest_drift(drift_rows, case_name, story, direction, step_number=None, step_type=None):
    """Largest ETABS 'Drift' (ratio) for one case / story / direction (/ step). None if none."""
    rows = select_rows(drift_rows, case=case_name, story=story, direction=direction.upper(),
                       step_number=step_number, step_type=step_type)
    return largest_abs(rows, "Drift")


# ----------------------------------------------------------------------------- static drift
def _static_pattern(shared, direction, result):
    """(pattern name, static V key) for the static drift check of one direction."""
    drift_pattern = shared["patterns"].get(f"drift_{direction}", "")
    if drift_pattern:
        return drift_pattern, f"static_V_drift_{direction}"
    design_pattern = shared["patterns"].get(f"design_{direction}", "")
    result.add_message("NOTE", f"No drift pattern in {direction.upper()}: the design pattern "
                               f"'{design_pattern}' is used, scaled to the DESIGN base shear (it "
                               f"uses the capped design period), so this check is conservative.")
    return design_pattern, f"static_V_design_{direction}"


def _static_drifts(model, shared, result, drift_rows, direction):
    """Check the 3 eccentricity steps of the static pattern in one direction. Returns checks."""
    pattern, static_key = _static_pattern(shared, direction, result)
    base_shears_kN = _etabs_base_shears_kN(model, shared, result, pattern, direction)
    checks = []
    for step_number in STEP_NUMBERS:
        drifts = _story_drifts(shared, drift_rows, pattern, direction, step_number)
        if not drifts:
            continue                                    # this step is not in the results
        scale_to_M = _static_scale(shared, result, pattern, static_key, step_number,
                                   base_shears_kN.get(step_number))
        if scale_to_M is None:
            continue
        label = f"{pattern} ({eccentricity_label(shared, pattern, step_number)})"
        for story, drift in drifts.items():
            checks.append(_drift_check(label, story, drift, scale_to_M, _limit(shared, direction)))
    if not checks:
        result.add_message("BLOCK", f"No usable 'Story Drifts' rows for '{pattern}' in "
                                    f"{direction.upper()}. Run the analysis, then Re-check.")
    return checks


def _stories_of(shared, pattern):
    """The stories of a pattern's own range (step 0); the building's seismic stories if unknown."""
    story_range = shared.get("pattern_story_range", {}).get(pattern)
    if story_range is None:
        return shared["seismic_stories"]
    return story_range["stories"]


def _story_drifts(shared, drift_rows, pattern, direction, step_number):
    """{story: ETABS drift ratio} of one pattern step, stories of the pattern's range only, top first."""
    drifts = {}
    for story in _stories_of(shared, pattern):
        drift = _largest_drift(drift_rows, pattern, story, direction, step_number)
        if drift is not None:
            drifts[story] = drift
    return drifts


def _limit(shared, direction):
    """Drift limit ratio for one direction (from the modal period)."""
    return nscp2015.drift_limit_ratio(shared[f"period_T_{direction}"])


def _static_scale(shared, result, pattern, static_key, step_number, V_etabs_kN):
    """
    Factor that turns the ETABS drift ratio of one pattern step into ΔM / h (lead D3):
        scale = 0.7 R x V_static / V_ETABS        # ΔM = 0.7 R ΔS, NSCP Eq. 208-17 (verify)
    None if the ETABS base shear is not known (BLOCK added).
    """
    if not V_etabs_kN:
        result.add_message("BLOCK", f"No ETABS base shear for '{pattern}' step {step_number} "
                                    f"in 'Base Reactions'. Run the analysis (or export "
                                    f"'Base Reactions'), then Re-check.")
        return None
    R = shared["seismic_params"]["R"]
    V_static_kN = shared[static_key]
    scale_to_M = 0.7 * R * V_static_kN / V_etabs_kN
    if step_number == 1:
        result.add_message("NOTE", f"{pattern}: V_ETABS = {V_etabs_kN:,.1f} kN, V_static = "
                                   f"{V_static_kN:,.1f} kN, so ΔM/h = ETABS drift x 0.7R x "
                                   f"V_static / V_ETABS = ETABS drift x {scale_to_M:.4f}.")
    return scale_to_M


def _etabs_base_shears_kN(model, shared, result, pattern, direction):
    """
    {step number: raw ETABS base shear, kN} of a pattern. From step 4 (etabs_base_shear_kN)
    if it is there, else read from "Base Reactions" here (column FX or FY).
    """
    from_step_4 = value_for_name(shared.get("etabs_base_shear_kN", {}), pattern)
    if from_step_4:
        return from_step_4
    base_rows = read_table(model, "Base Reactions", result)
    column = "F" + direction.upper()
    base_shears_kN = {}
    for step_number in STEP_NUMBERS:
        V_kN = largest_abs(select_rows(base_rows, case=pattern, step_number=step_number), column)
        if V_kN is not None:
            base_shears_kN[step_number] = V_kN
    if not base_shears_kN:                               # a pattern with only one step
        V_kN = largest_abs(select_rows(base_rows, case=pattern), column)
        if V_kN is not None:
            base_shears_kN[1] = V_kN
    return base_shears_kN


# ----------------------------------------------------------------------------- RS drift
def _rs_combo(shared, direction, result):
    """(combo name, rs_scaling key) for the RS drift check of one direction. combo '' = none."""
    drift_key = f"drift_{direction}"
    design_key = f"design_{direction}"
    if shared["scaled_combos"].get(drift_key):
        return shared["scaled_combos"][drift_key], drift_key
    combo = shared["scaled_combos"].get(design_key, "")
    if combo:
        result.add_message("NOTE", f"No RS drift combination in {direction.upper()}: the design "
                                   f"combination '{combo}' is used with ΔM = 0.7R x drift.")
    return combo, design_key


def _rs_scale(shared, result, combo, key):
    """(scale to ΔM/h, scale to 100 %) for an RS combination, using step 6's decision."""
    R = shared["seismic_params"]["R"]
    scaling = shared["rs_scaling"].get(key, {})
    if "includes_0_7R" not in scaling or scaling.get("factor_now") is None:
        result.add_message("NOTE", f"{combo}: step 6 could not read its scale factor, so 0.7R is "
                                   f"assumed NOT to be inside it (ΔM = 0.7R x drift).")
    scale_to_M = 0.7 * R                             # ΔM = 0.7 R ΔS, NSCP Eq. 208-17 (verify)
    if scaling.get("includes_0_7R"):
        scale_to_M = 1.0                             # ETABS drift is already ΔM
    scale_to_100 = None
    factor_now = scaling.get("factor_now")
    if factor_now:
        scale_to_100 = scaling["factor_needed_100"] / factor_now
        result.add_line(f"RS scale factor used ({combo})", round(factor_now, 4), "", "", "PASS")
    return scale_to_M, scale_to_100


def _rs_drifts(shared, result, drift_rows, direction):
    """Check the scaled RS drift combination of one direction. Returns checks."""
    combo, key = _rs_combo(shared, direction, result)
    if not combo:
        _report_no_rs_combo(result, shared, direction)
        return []
    scale_to_M, scale_to_100 = _rs_scale(shared, result, combo, key)
    static_pattern = shared["patterns"].get(f"drift_{direction}") or shared["patterns"].get(f"design_{direction}", "")
    checks = []
    for story in _stories_of(shared, static_pattern):            # same stories as the static drift check
        drift = _largest_drift(drift_rows, combo, story, direction, step_type="Max")
        if drift is not None:
            checks.append(_drift_check(combo, story, drift, scale_to_M,
                                       _limit(shared, direction), scale_to_100))
    if not checks:
        result.add_message("WARN", f"No 'Story Drifts' rows for '{combo}'. Select it for "
                                   f"display in ETABS (or export it), then Re-check.")
    return checks


def _report_no_rs_combo(result, shared, direction):
    """No scaled RS combination: WARN if a dynamic analysis is required, else NOTE."""
    status = "WARN" if shared.get("dynamic_required") else "NOTE"
    settings_name = settings.SCALED_RS_COMBO_DRIFT_X
    if direction == "y":
        settings_name = settings.SCALED_RS_COMBO_DRIFT_Y
    result.add_message(status, f"No scaled RS combination in {direction.upper()}: RS drift not "
                               f"checked. Make a combination named '{settings_name}' (or change "
                               f"the name in settings.py), run, then Re-check.")


# ----------------------------------------------------------------------------- reporting
def _table_row(check):
    """One row of a drift table (same order as TABLE_HEADERS)."""
    dcr_100_text = "-"
    if check["dcr_100"] is not None:
        dcr_100_text = round(check["dcr_100"], 3)
    return [check["label"], check["story"], round(check["drift_etabs"], 6),
            round(check["scale_to_M"], 4), round(check["drift_M"], 5), check["limit"],
            round(check["dcr"], 3), dcr_100_text, "NG" if check["dcr"] > 1.0 else "OK"]


def _report(result, title, checks, limit_ratio):
    """Add a detail table and one summary line. Returns the largest DCR (0 if no checks)."""
    table_rows = []
    failing = []
    largest_dcr = 0.0
    for check in checks:
        table_rows.append(_table_row(check))
        largest_dcr = max(largest_dcr, check["dcr"])
        if check["dcr"] > 1.0:
            failing.append(f"{check['story']} {check['label']} (DCR {check['dcr']:.2f})")
    result.add_table(title, TABLE_HEADERS, table_rows)
    if not checks:
        return 0.0
    status = "BLOCK" if failing else "PASS"
    result.add_line(f"{title}: max DCR", round(largest_dcr, 3), "",
                    f"<= 1.0 (limit {limit_ratio})", status)
    if failing:
        result.add_message("BLOCK", f"{title} fails at: " + "; ".join(failing) +
                                    ". Stiffen the structure (or review mass), re-run ETABS, "
                                    "then Re-check.")
    return largest_dcr


def _diaphragm_info(model, shared, result):
    """Info only: the diaphragm max/avg drift table for the static drift patterns, if exported."""
    rows = read_table(model, "Diaphragm Max Over Avg Drifts", result, required=False)
    if not rows:
        return
    table_rows = []
    for direction in ("x", "y"):
        pattern = shared["patterns"].get(f"drift_{direction}") or shared["patterns"].get(
            f"design_{direction}", "")
        for row in select_rows(rows, case=pattern):
            if name_in_list(to_text(row.get("Story")), shared["seismic_stories"]):
                table_rows.append([pattern, row.get("Step Number"), row.get("Story"),
                                   row.get("Item"), row.get("Max Drift"), row.get("Avg Drift"),
                                   row.get("Ratio")])
    result.add_table("Info: Diaphragm Max Over Avg Drifts (static patterns)",
                     ["Case", "Step", "Story", "Item", "Max Drift", "Avg Drift", "Ratio"],
                     table_rows)


def _closing_notes(result, shared):
    """NOTEs about which drift is used and which procedure governs."""
    result.add_message("NOTE", "Drift uses the ETABS 'Drift' column of 'Story Drifts' = largest "
                               "point (corner) drift ratio, not the drift at the center of mass.")
    if shared.get("dynamic_required"):
        result.add_message("NOTE", "A dynamic analysis is required (step 5), so the RS drift "
                                   "governs and the static drift is for reference. Any DCR > 1 "
                                   "still stops the wizard (BLOCK).")
