"""
step_04_base_shear.py - STEP 4: static base shear, design level and drift level.

Used by: step_list.py.

What it does (one column each for Design X, Design Y, Drift X, Drift Y)
    1. Period:  Ta = Ct hn^(3/4)  (Method A, NSCP Eq. 208-12 (verify)).
       Design: T = modal T, but not more than 1.3 Ta (Zone 4) or 1.4 Ta (Zone 2).
       Drift:  T = modal T without the cap (NSCP 208.5.9.3 (verify) / UBC 1630.10.3).
    2. Hand calculation of V with Eqs. 208-8 to 208-11 (nscp2015.design_base_shear and
       nscp2015.drift_base_shear), and which equation governs.
    3. ETABS base shear from "Base Reactions", per Step Number (1 = no e, 2 = +e, 3 = -e), saved
       RAW in shared["etabs_base_shear_kN"] for step 7.
       Design patterns (step 1), compared within settings.BASE_SHEAR_MATCH_TOLERANCE:
           ETABS lower than the code value  -> FAIL (code minimum not met)
           ETABS higher than the code value -> NOTE (conservative)
       Drift patterns: the load case may carry a scale factor (often 0.7R). Nothing is guessed or
       divided out: the implied ETABS scale factor V_ETABS / V_static is only reported.
       Step 7 uses the exact scaling  ΔM / h = ETABS drift ratio x 0.7R x V_static / V_ETABS.
    4. Top force Ft = 0.07 T V <= 0.25 V, Ft = 0 when T <= 0.7 s (NSCP Eq. 208-15 (verify)).

ETABS tables read
    "Base Reactions"; the "(1/3)" rows of the auto-seismic table (kept in shared by step 0)

`shared` keys read     patterns, auto_seismic, eccentricity_steps (optional), hn_m,
                       seismic_weight_W_kN, period_T_x, period_T_y, seismic_params,
                       pattern_story_range and seismic_weight_by_pattern (optional: each
                       pattern's own hn and W, e.g. a drift pattern that stops at a lower roof)
`shared` keys written  see WRITES below (described in step_list.py)
"""

import nscp2015
import settings
from etabs_tables import largest_abs, read_table, select_rows, to_number, value_for_name
from log_file import log
from step_result import StepResult

TITLE = "4 - Base Shear (design and drift)"
NEEDS = ["patterns", "auto_seismic", "hn_m", "seismic_weight_W_kN", "period_T_x", "period_T_y",
         "seismic_params"]
WRITES = ["period_T_design_x", "period_T_design_y",
          "static_V_design_x", "static_V_design_y", "static_V_drift_x", "static_V_drift_y",
          "etabs_V_design_x", "etabs_V_design_y", "etabs_V_drift_x", "etabs_V_drift_y",
          "etabs_base_shear_kN"]

BASE_REACTIONS_TABLE = "Base Reactions"

# The four columns. "key" is used in the shared names (static_V_design_x ...) and in shared["patterns"].
COLUMNS = [
    {"key": "design_x", "direction": "x", "is_drift": False, "label": "Design X"},
    {"key": "design_y", "direction": "y", "is_drift": False, "label": "Design Y"},
    {"key": "drift_x", "direction": "x", "is_drift": True, "label": "Drift X"},
    {"key": "drift_y", "direction": "y", "is_drift": True, "label": "Drift Y"},
]

# Rows of the summary table: title, key in the column dict (or its "shears" dict), decimals.
SUMMARY_TABLE_ROWS = [
    {"title": "ETABS pattern", "key": "pattern", "digits": 0},
    {"title": "W (kN)", "key": "W", "digits": 1},
    {"title": "hn (m)", "key": "hn", "digits": 3},
    {"title": "T modal, Method B (s)", "key": "T_modal", "digits": 4},
    {"title": "Ta = Ct hn^0.75, Method A (s)", "key": "Ta", "digits": 4},
    {"title": "T cap 1.3Ta / 1.4Ta (s)", "key": "T_cap", "digits": 4},
    {"title": "T used (s)", "key": "T_used", "digits": 4},
    {"title": "Eq. 208-8  Cv I W / (R T) (kN)", "key": "eq_208_8", "digits": 1},
    {"title": "Eq. 208-9  2.5 Ca I W / R, max (kN)", "key": "eq_208_9", "digits": 1},
    {"title": "Eq. 208-10 0.11 Ca I W, min (kN)", "key": "eq_208_10", "digits": 1},
    {"title": "Eq. 208-11 0.8 Z Nv I W / R, min Zone 4 (kN)", "key": "eq_208_11", "digits": 1},
    {"title": "Governing equation", "key": "governing", "digits": 0},
    {"title": "V hand calculation (kN)", "key": "V_hand", "digits": 1},
    {"title": "Ft = 0.07 T V <= 0.25 V (kN)", "key": "Ft", "digits": 1},
    {"title": "ETABS Base Reactions, no e (kN)", "key": "V_etabs", "digits": 1},
    {"title": "ETABS / hand (= implied ETABS scale factor)", "key": "ratio", "digits": 4},
]

# What ETABS itself reports in the "(1/3)" auto-seismic row: title -> column.
VARIANT_ROWS = {
    "ETABS 'Weight Used' (kN)": "Weight Used",
    "ETABS 'Period Used' (s)": "Period Used",
    "ETABS 'Coeff Used'": "Coeff Used",
    "ETABS 'Base Shear' (kN)": "Base Shear",
}


def run(model, shared):
    """Compute the static base shears and compare them with ETABS. Returns a StepResult."""
    result = StepResult(TITLE)
    if not _inputs_are_valid(shared, result):
        return result
    base_reaction_rows = read_table(model, BASE_REACTIONS_TABLE, result)
    shared["etabs_base_shear_kN"] = {}
    columns = []
    for column_info in COLUMNS:
        column = _compute_column(shared, column_info)
        _add_etabs_value(column, shared, base_reaction_rows, result)
        if column["is_drift"]:
            _report_drift_scale_factor(column, result)
        else:
            _compare_with_etabs(column, result)
        _save_in_shared(column, shared)
        columns.append(column)
    _add_summary_table(columns, result)
    _check_weight_used(columns, result)
    return result


# ----------------------------------------------------------------------------- input guard
def _inputs_are_valid(shared, result):
    """R, I, W, T, Ct and hn must be more than zero, or the formulas make no sense. BLOCK if not."""
    params = shared["seismic_params"]
    values = {
        "R (step 3, auto-seismic pattern)": params["R"],
        "I (step 3, auto-seismic pattern)": params["I"],
        "Ct (step 3, auto-seismic pattern)": params["Ct_SI"],
        "W (step 1, Mass Summary by Story)": shared["seismic_weight_W_kN"],
        "T in X (step 2, modal table)": shared["period_T_x"],
        "T in Y (step 2, modal table)": shared["period_T_y"],
        "hn (step 0, story range)": shared["hn_m"],
    }
    all_valid = True
    for name, value in values.items():
        if value is None or value <= 0:
            result.add_message("BLOCK", f"{name} is {value}; it must be more than zero. Correct it in "
                                        "ETABS (or go back to that step), run, then Re-check.")
            all_valid = False
    return all_valid


# ----------------------------------------------------------------------------- hand calculation
def _compute_column(shared, column_info):
    """Hand calculation for one column. Returns a dict with every value shown in the table."""
    params = shared["seismic_params"]
    pattern = shared["patterns"][column_info["key"]]
    W, hn_m = _weight_and_height(shared, pattern)                     # kN, m (this pattern's range)
    direction = column_info["direction"]
    period_T_modal = shared["period_T_" + direction]                  # s, Method B (modal)
    Ta = nscp2015.period_method_a(params["Ct_SI"], hn_m)              # Ta = Ct hn^(3/4), Eq. 208-12 (verify)
    T_cap = nscp2015.period_cap(Ta, params["zone"])                   # 1.3 Ta (Zone 4) or 1.4 Ta

    if column_info["is_drift"]:
        period_T_used = period_T_modal                                # drift: no cap (208.5.9.3 (verify))
        shears = nscp2015.drift_base_shear(params["Cv"], params["Ca"], params["Z"], params["Nv"],
                                           params["I"], params["R"], W, period_T_used, params["zone"])
    else:
        period_T_used = nscp2015.design_period(period_T_modal, Ta, params["zone"])   # min(T, cap)
        shears = nscp2015.design_base_shear(params["Cv"], params["Ca"], params["Z"], params["Nv"],
                                            params["I"], params["R"], W, period_T_used, params["zone"])
    column = dict(column_info)
    column.update({
        "pattern": pattern, "hn": hn_m,
        "W": W, "T_modal": period_T_modal, "Ta": Ta, "T_cap": T_cap, "T_used": period_T_used,
        "shears": shears, "V_hand": shears["V"],
        # Ft = 0.07 T V <= 0.25 V, Ft = 0 when T <= 0.7 s   NSCP Eq. 208-15 (verify) (UBC Eq. 30-14)
        "Ft": nscp2015.top_force_Ft(period_T_used, shears["V"]),
        "V_etabs": None, "ratio": None, "variant_row": None,
    })
    log(f"{column['label']}: T = {period_T_used:.4f} s, V = {shears['V']:.1f} kN ({shears['governing']})")
    return column


def _weight_and_height(shared, pattern):
    """
    (W in kN, hn in m) for one pattern, from ITS OWN story range (steps 0 and 1). A drift pattern
    may stop lower than the design pattern. Falls back to the building's W and hn.
    """
    W = shared.get("seismic_weight_by_pattern", {}).get(pattern, shared["seismic_weight_W_kN"])
    story_range = shared.get("pattern_story_range", {}).get(pattern)
    if story_range is None:
        return W, shared["hn_m"]
    return W, story_range["hn_m"]


# ----------------------------------------------------------------------------- ETABS values
def _pattern_base_shears(base_reaction_rows, pattern_name, direction, step_numbers):
    """{Step Number: |FX| (or |FY|) in kN} for one pattern, raw from Base Reactions.
    A pattern without Step Numbers (no eccentricity variants) gives {1: value}. {} if no rows."""
    force_column = "F" + direction.upper()
    base_shears = {}
    for step_number in step_numbers:
        value_kN = largest_abs(select_rows(base_reaction_rows, case=pattern_name,
                                           step_number=step_number), force_column)
        if value_kN is not None:
            base_shears[step_number] = value_kN
    if not base_shears:
        value_kN = largest_abs(select_rows(base_reaction_rows, case=pattern_name), force_column)
        if value_kN is not None:
            base_shears[1] = value_kN
    return base_shears


def _add_etabs_value(column, shared, base_reaction_rows, result):
    """Fill V_etabs (step 1 = no e, raw) and shared["etabs_base_shear_kN"][pattern]."""
    pattern_name = column["pattern"]
    if pattern_name == "":
        result.add_message("NOTE", f"{column['label']}: the model has no drift pattern; only the hand "
                                   "value is reported.")
        return
    group = shared["auto_seismic"].get(pattern_name, {"variants": []})
    if group["variants"]:
        column["variant_row"] = group["variants"][0]

    steps = value_for_name(shared.get("eccentricity_steps", {}), pattern_name, {1: "no e", 2: "+e", 3: "-e"})
    base_shears = _pattern_base_shears(base_reaction_rows, pattern_name, column["direction"],
                                       list(steps.keys()))
    shared["etabs_base_shear_kN"][pattern_name] = base_shears
    log(f"ETABS base shear of '{pattern_name}' per step: {base_shears}")
    if 1 not in base_shears:
        result.add_message("BLOCK", f"No '{BASE_REACTIONS_TABLE}' value (column 'F{column['direction'].upper()}',"
                                    f" Step Number 1) for '{pattern_name}'. Run the analysis with this "
                                    "pattern, then Re-check.")
        return
    column["V_etabs"] = base_shears[1]
    column["ratio"] = column["V_etabs"] / column["V_hand"]           # = implied ETABS scale factor


def _compare_with_etabs(column, result):
    """Design patterns: ETABS lower than the code value -> FAIL. Higher -> NOTE."""
    if column["ratio"] is None:
        return
    tolerance = settings.BASE_SHEAR_MATCH_TOLERANCE
    difference = column["ratio"] - 1.0
    limit_text = f"ETABS/hand within ±{tolerance:.0%}"
    if difference < -tolerance:
        status = "FAIL"
        result.add_message("FAIL", f"{column['label']}: ETABS base shear {column['V_etabs']:.0f} kN is "
                                   f"below the code value {column['V_hand']:.0f} kN (code minimum not met, "
                                   "NSCP 208.5.2.1 (verify)). Check W, T, Ca/Cv, I and R in the "
                                   "auto-seismic pattern, run, then Re-check.")
    elif difference > tolerance:
        status = "NOTE"
        result.add_message("NOTE", f"{column['label']}: ETABS base shear is {difference:.1%} higher than the "
                                   "hand value (conservative).")
    else:
        status = "PASS"
    result.add_line(f"{column['label']}: ETABS V / hand V", round(column["ratio"], 4), "", limit_text, status)


def _report_drift_scale_factor(column, result):
    """Drift patterns: only REPORT V_ETABS / V_static (the case may carry 0.7R; nothing is guessed)."""
    if column["ratio"] is None:
        return
    result.add_line(f"{column['label']}: implied ETABS scale factor V_ETABS / V_static", round(column["ratio"], 4))
    result.add_message("NOTE", f"{column['label']}: ETABS V = {column['V_etabs']:.1f} kN = "
                               f"{column['ratio']:.4f} x the hand value {column['V_hand']:.1f} kN (information "
                               "only). Step 7 uses the exact scaling ΔM / h = ETABS drift ratio x 0.7R x "
                               "V_static / V_ETABS (NSCP Eq. 208-17 (verify)), whatever factor the load "
                               "case carries.")


def _save_in_shared(column, shared):
    """static_V_..., etabs_V_... (raw) and, for design columns, the period used."""
    shared["static_V_" + column["key"]] = column["V_hand"]
    shared["etabs_V_" + column["key"]] = column["V_etabs"]
    if not column["is_drift"]:
        shared["period_T_" + column["key"]] = column["T_used"]


# ----------------------------------------------------------------------------- report table
def _show(value, digits=1):
    """Number rounded for the table; None (equation not applied / no value) shows as '-'."""
    if value is None:
        return "-"
    if isinstance(value, float):
        return round(value, digits)
    return value


def _variant_value(column, column_name):
    """A number from the "(1/3)" auto-seismic row of this column's pattern, or None."""
    if column["variant_row"] is None:
        return None
    return to_number(column["variant_row"].get(column_name))


def _column_value(column, key):
    """A value from the column's "shears" dict (equations) or from the column dict itself."""
    if key in column["shears"]:
        return column["shears"][key]
    return column.get(key)


def _add_summary_table(columns, result):
    """One row per quantity, one column per Design X / Design Y / Drift X / Drift Y."""
    table_rows = []
    for row_info in SUMMARY_TABLE_ROWS:
        table_row = [row_info["title"]]
        for column in columns:
            table_row.append(_show(_column_value(column, row_info["key"]), row_info["digits"]))
        table_rows.append(table_row)
    for title, column_name in VARIANT_ROWS.items():
        table_row = [title]
        for column in columns:
            table_row.append(_show(_variant_value(column, column_name), 4))
        table_rows.append(table_row)
    headers = ["Item"]
    for column in columns:
        headers.append(column["label"])
    result.add_table("Static base shear: hand calculation vs ETABS", headers, table_rows)
    for column in columns:
        result.add_line(f"{column['label']}: V = {column['shears']['governing']} governs",
                        round(column["V_hand"], 1), "kN")


def _check_weight_used(columns, result):
    """WARN if ETABS 'Weight Used' is not the W of step 1 (mass source or story range differ)."""
    for column in columns:
        weight_used_kN = _variant_value(column, "Weight Used")
        if weight_used_kN is None:
            continue
        if abs(weight_used_kN / column["W"] - 1.0) > settings.BASE_SHEAR_MATCH_TOLERANCE:
            result.add_message("WARN", f"{column['label']}: ETABS 'Weight Used' {weight_used_kN:.0f} kN differs "
                                       f"from W = {column['W']:.0f} kN (step 1). Check the mass source and "
                                       "the story range of the pattern.")
