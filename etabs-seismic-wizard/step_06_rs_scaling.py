"""
step_06_rs_scaling.py - STEP 6: response spectrum (RS) base shear scaling.

Used by: step_list.py (the wizard).

What it does
    For each scaled RS combination (design X, design Y, drift X, drift Y) it finds:
        V_RS        base shear of the RS case (SpecX / SpecY), from "Base Reactions"
        factor_now  the scale factor on the RS case inside the scaled combination
        % of static = factor_now x V_RS / V_static
        the factor needed to reach 100 % (and 90 %) of the static base shear.
    Code basis: NSCP 208.5.4.5 (verify) / UBC 1631.5.4: irregular buildings need 100 % of the
    static base shear; regular buildings may use 90 %. The target is the engineer's judgment,
    so this step never FAILs on the fraction. It only WARNs ("BELOW CODE MINIMUM") or NOTEs.
    The tool never edits the model: put the factor you choose into the combination yourself.

RS case missing
    BLOCK only when step 5 found that a dynamic analysis is required (shared["dynamic_required"]).
    Otherwise the static procedure is permitted: NOTE "RS not checked".

Drift combinations and 0.7R (lead decision D3)
    A drift combination often has 0.7R built into its factor (so ETABS drifts are already the
    inelastic drift ΔM). The static drift base shear in `shared` is WITHOUT 0.7R. This is decided
    ONCE, here, with
        ratio = factor_now x V_RS / V_static_drift
        includes_0_7R = nscp2015.looks_like_0_7R(ratio, R)
    and stored in shared["rs_scaling"][key]["includes_0_7R"]. Step 7 only reads it.
    When it includes 0.7R, the factor is divided by 0.7R before comparing with V_static_drift,
    and the factors needed are reported WITH 0.7R, so you can type them in directly.

ETABS tables read
    "Base Reactions"                 (Output Case, Step Type, FX, FY)
    "Load Combination Definitions"   (Name, Load Name, SF)  - optional (etabs_tables.read_combo_factors)

`shared` keys
    reads  : rs_cases, scaled_combos, seismic_params["R"], static_V_design_x/y,
             static_V_drift_x/y, is_irregular; optional: dynamic_required
    writes : rs_scaling = {"design_x": {...}, "design_y": {...}, "drift_x": {...}, "drift_y": {...}}
             each: combo, rs_case, V_RS_kN, factor_now, factor_basis, includes_0_7R,
                   percent_of_static, factor_needed_100, factor_needed_90
             (a key is left out when its RS case has no results)
"""

import settings
import nscp2015
from etabs_tables import (read_table, select_rows, largest_abs, value_for_name, name_in_list, same_name,
                          read_combo_factors, COMBO_TABLE)
from log_file import log
from step_result import StepResult

TITLE = "6 - RS Base Shear Scaling"

NEEDS = ["rs_cases", "scaled_combos", "seismic_params", "static_V_design_x", "static_V_design_y",
         "static_V_drift_x", "static_V_drift_y", "is_irregular"]
WRITES = ["rs_scaling"]

# One dict per check. "key" is the key in shared["scaled_combos"] and shared["rs_scaling"].
CHECKS = [
    {"key": "design_x", "direction": "x", "column": "FX", "static_key": "static_V_design_x",
     "label": "Design X", "settings_name": settings.SCALED_RS_COMBO_DESIGN_X},
    {"key": "design_y", "direction": "y", "column": "FY", "static_key": "static_V_design_y",
     "label": "Design Y", "settings_name": settings.SCALED_RS_COMBO_DESIGN_Y},
    {"key": "drift_x", "direction": "x", "column": "FX", "static_key": "static_V_drift_x",
     "label": "Drift X", "settings_name": settings.SCALED_RS_COMBO_DRIFT_X},
    {"key": "drift_y", "direction": "y", "column": "FY", "static_key": "static_V_drift_y",
     "label": "Drift Y", "settings_name": settings.SCALED_RS_COMBO_DRIFT_Y},
]

TABLE_HEADERS = ["Check", "Combination", "RS case", "V_RS (kN)", "V_static (kN)", "Factor now",
                 "Factor basis", "% of static", "Factor 100 %", "Factor 90 %"]


def run(model, shared):
    """Step 6. Returns a StepResult."""
    result = StepResult(TITLE)
    base_rows = read_table(model, "Base Reactions", result)
    combo_factors = read_combo_factors(model, result)
    if combo_factors is None:
        result.add_message("WARN", f"Table '{COMBO_TABLE}' was not found. The factors were "
                                   f"estimated from Base Reactions (V_combo / V_RS). Export "
                                   f"'{COMBO_TABLE}' to read the exact factors.")
    shared["rs_scaling"] = {}
    table_rows = []
    for check in CHECKS:
        row = _check_one_combo(shared, result, base_rows, combo_factors, check)
        if row is not None:
            table_rows.append(row)
    result.add_table("RS scaling per direction", TABLE_HEADERS, table_rows)
    _two_direction_note(result, combo_factors, shared)
    _code_basis_note(result, shared)
    return result


# ----------------------------------------------------------------------------- one combination
def _check_one_combo(shared, result, base_rows, combo_factors, check):
    """Check one scaled combination. Returns its detail-table row (None if RS case missing)."""
    rs_case = shared["rs_cases"].get(check["direction"], "")
    V_RS_kN = _rs_base_shear_kN(base_rows, rs_case, check["column"])
    if not V_RS_kN:                                   # None (no rows / no case) or 0 kN
        _report_missing_rs(result, shared, rs_case, check["label"])
        return None
    combo = shared["scaled_combos"].get(check["key"], "")
    factor_now, basis = None, "no scaled combination found"
    if combo:
        factor_now, basis = _factor_now(combo_factors, base_rows, combo, rs_case,
                                        check["column"], V_RS_kN, _is_srss_combo(shared, combo_factors, combo))
    values = _scaling_values(check["key"], V_RS_kN, factor_now, shared[check["static_key"]],
                             shared["seismic_params"]["R"])
    values.update({"combo": combo, "rs_case": rs_case, "V_RS_kN": V_RS_kN,
                   "factor_basis": basis})
    shared["rs_scaling"][check["key"]] = values
    log(f"RS scaling {check['label']}: {values}")
    if factor_now is None:
        _report_missing_factor(result, check, combo, rs_case, basis)
    _report_one(result, check["label"], values, shared["is_irregular"])
    return _table_row(check["label"], values, shared[check["static_key"]])


def _report_missing_rs(result, shared, rs_case, label):
    """RS case has no results: BLOCK if a dynamic analysis is required, else NOTE (lead D2)."""
    name = rs_case or "(none found in step 0)"
    if shared.get("dynamic_required"):
        result.add_message("BLOCK", f"{label}: no 'Base Reactions' results for RS case '{name}', "
                                    f"and a dynamic analysis is required (step 5). Define and "
                                    f"run the response spectrum case, then Re-check.")
    else:
        result.add_message("NOTE", f"{label}: no results for RS case '{name}'. The static "
                                   f"procedure is permitted (step 5), so RS is not checked.")


def _report_missing_factor(result, check, combo, rs_case, basis):
    """WARN that the scale factor could not be found, and say how to fix it."""
    expected_name = combo or check["settings_name"]
    result.add_message("WARN", f"{check['label']}: scale factor not found ({basis}). Make a "
                               f"combination named '{expected_name}' = factor x {rs_case} (or "
                               f"change the name in settings.py), run, then Re-check.")


# ----------------------------------------------------------------------------- reading
def _rs_base_shear_kN(base_rows, case_name, column):
    """Largest |FX| or |FY| of an RS case / combination (Step Type 'Max'). None if no rows."""
    if not case_name:
        return None
    rows = select_rows(base_rows, case=case_name, step_type="Max")
    if not rows:
        rows = select_rows(base_rows, case=case_name)     # some exports leave Step Type blank
    return largest_abs(rows, column)


def _is_srss_combo(shared, combo_factors, combo):
    """
    True if the combination has BOTH RS cases in it (e.g. _SCALED_SPECXY = fx·SpecX SRSS fy·SpecY).
    Without the combination table we cannot look inside it, so the same combination being picked
    for design X AND design Y (or drift X AND drift Y) is taken as the sign of one.
    """
    if not combo:
        return False
    if combo_factors is not None:
        loads = value_for_name(combo_factors, combo) or {}
        has_x = value_for_name(loads, shared["rs_cases"].get("x", "")) is not None
        has_y = value_for_name(loads, shared["rs_cases"].get("y", "")) is not None
        return has_x and has_y
    scaled = shared["scaled_combos"]
    for kind in ("design", "drift"):
        if same_name(scaled.get(f"{kind}_x", ""), combo) and same_name(scaled.get(f"{kind}_y", ""), combo):
            return True
    return False


def _factor_now(combo_factors, base_rows, combo, rs_case, column, V_RS_kN, is_srss):
    """
    Scale factor on the RS case inside the combination, and where it came from.
    Returns (factor, basis text). factor is None if it cannot be found.
    For an SRSS combination (both SpecX and SpecY in it) the factor on THIS direction's RS case
    is read, e.g. the factor on SpecX for the X check.
    """
    if combo_factors is not None:
        loads = value_for_name(combo_factors, combo)
        if loads is None:
            return None, "combination not defined"
        factor = value_for_name(loads, rs_case)
        if factor is None:
            return None, f"'{rs_case}' is not in the combination"
        if is_srss:
            return factor, f"from Load Combination Definitions (factor on {rs_case} in the SRSS combination)"
        return factor, "from Load Combination Definitions"
    if is_srss:
        # V_combo / V_RS would be too high: the other direction's RS case adds to FX / FY too.
        return None, f"SRSS combination - export '{COMBO_TABLE}' to read the factor on {rs_case}"
    # No combination table: factor = V_combo / V_RS (exact for a one-case combination).
    V_combo_kN = _rs_base_shear_kN(base_rows, combo, column)
    if V_combo_kN is None:
        return None, "no base reactions for the combination"
    return V_combo_kN / V_RS_kN, "estimated = V_combo / V_RS from Base Reactions"


# ----------------------------------------------------------------------------- the numbers
def _scaling_values(key, V_RS_kN, factor_now, V_static_kN, R):
    """% of static and the factors needed for one combination. Returns the dict for shared."""
    factor_0_7R = 0.7 * R                    # ΔM = 0.7 R ΔS, NSCP Eq. 208-17 (verify)
    includes_0_7R = _includes_0_7R(key, V_RS_kN, factor_now, V_static_kN, R)
    factor_needed_100 = nscp2015.rs_factor_needed(V_static_kN, V_RS_kN, 1.00)
    factor_needed_90 = nscp2015.rs_factor_needed(V_static_kN, V_RS_kN, 0.90)
    elastic_factor = factor_now
    if includes_0_7R:
        elastic_factor = factor_now / factor_0_7R          # back to the V_static basis
        factor_needed_100 = factor_needed_100 * factor_0_7R
        factor_needed_90 = factor_needed_90 * factor_0_7R
    percent = None
    if elastic_factor is not None:
        fraction = nscp2015.rs_percent_of_static(V_RS_kN, elastic_factor, V_static_kN)
        percent = fraction * 100.0                         # nscp2015 gives a fraction
    return {"factor_now": factor_now, "includes_0_7R": includes_0_7R,
            "percent_of_static": percent, "factor_needed_100": factor_needed_100,
            "factor_needed_90": factor_needed_90}


def _includes_0_7R(key, V_RS_kN, factor_now, V_static_kN, R):
    """True if a DRIFT combination's factor carries 0.7R (decided once here, lead D3)."""
    if not key.startswith("drift") or factor_now is None:
        return False
    ratio = factor_now * V_RS_kN / V_static_kN       # V_combo / V_static_drift
    return nscp2015.looks_like_0_7R(ratio, R)


# ----------------------------------------------------------------------------- reporting
def _status_for_percent(percent, is_irregular):
    """PASS / NOTE / WARN and the words to show, for a % of static base shear."""
    tolerance = settings.RS_PERCENT_TOLERANCE
    target_percent = settings.RS_SCALING_DEFAULT_TARGET * 100.0
    code_minimum_percent = nscp2015.rs_code_minimum_fraction(is_irregular) * 100.0
    if percent >= target_percent - tolerance:
        return "PASS", f"meets {target_percent:.0f} % of static V"
    if is_irregular:
        return "WARN", "BELOW CODE MINIMUM (100% for irregular)"
    if percent >= code_minimum_percent - tolerance:
        return "NOTE", "90% is permitted for regular structures (engineer's judgment)"
    return "WARN", "BELOW CODE MINIMUM (90% for regular)"


def _report_one(result, label, values, is_irregular):
    """Add the lines and messages for one combination."""
    percent = values["percent_of_static"]
    needed = (f"{values['factor_needed_100']:.4f} (100 %) / "
              f"{values['factor_needed_90']:.4f} (90 %)")
    if percent is None:
        result.add_line(f"{label}: factor needed", needed, "", "", "WARN")
        return
    status, words = _status_for_percent(percent, is_irregular)
    result.add_line(f"{label}: {values['combo']} = {values['factor_now']:.4f} x "
                    f"{values['rs_case']}", round(percent, 1), "% of static V", ">= 100 %", status)
    result.add_line(f"{label}: factor needed", needed, "", "", "PASS")
    if status != "PASS":
        result.add_message(status, f"{label} ({values['combo']}): {percent:.1f} % of static V - "
                                   f"{words}. Factor for 100 %: {values['factor_needed_100']:.4f}.")
    if values["includes_0_7R"]:
        result.add_message("NOTE", f"{label}: the factor in {values['combo']} includes 0.7R "
                                   f"(V_combo / V_static_drift is about 0.7R), so it was divided by "
                                   f"0.7R before comparing. The factors needed above include 0.7R.")


def _table_row(label, values, V_static_kN):
    """One row of the detail table (same order as TABLE_HEADERS)."""
    factor_text = "-"
    if values["factor_now"] is not None:
        factor_text = round(values["factor_now"], 4)
    percent_text = "-"
    if values["percent_of_static"] is not None:
        percent_text = round(values["percent_of_static"], 1)
    return [label, values["combo"] or "-", values["rs_case"], round(values["V_RS_kN"], 1),
            round(V_static_kN, 1), factor_text, values["factor_basis"], percent_text,
            round(values["factor_needed_100"], 4), round(values["factor_needed_90"], 4)]


def _two_direction_note(result, combo_factors, shared):
    """NOTE the two-direction combinations (both SpecX and SpecY) that are NOT used here."""
    rs_x = shared["rs_cases"].get("x", "")
    rs_y = shared["rs_cases"].get("y", "")
    chosen = list(shared["scaled_combos"].values())       # the scaled combos checked above
    two_direction = []
    if combo_factors is not None and rs_x and rs_y:
        for combo, loads in combo_factors.items():
            has_x = value_for_name(loads, rs_x) is not None
            has_y = value_for_name(loads, rs_y) is not None
            if has_x and has_y and not name_in_list(combo, chosen):
                two_direction.append(combo)
    if two_direction:
        result.add_message("NOTE", "Other combinations with both RS cases (not checked here; pick one "
                                   "with 'Choose loads...' if it is your scaled combination): "
                                   + ", ".join(two_direction) + ".")


def _code_basis_note(result, shared):
    """NOTE the code basis of the target (engineer's judgment, the tool changes nothing)."""
    minimum = nscp2015.rs_code_minimum_fraction(shared["is_irregular"]) * 100.0
    result.add_message("NOTE", f"Code basis: 100 % of static V for irregular structures; 90 % is "
                               f"permitted for regular structures (NSCP 208.5.4.5 (verify)). "
                               f"Code minimum for this building: {minimum:.0f} %. Target used: "
                               f"{settings.RS_SCALING_DEFAULT_TARGET * 100:.0f} %. The tool does "
                               f"not edit the combinations.")
