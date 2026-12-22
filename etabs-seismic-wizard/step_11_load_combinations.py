"""
step_11_load_combinations.py - STEP 11: are the NSCP seismic load combinations in the model?

Used by: step_list.py (the wizard).

What it does (REPORT ONLY - it never creates or edits combinations)
    Reads "Load Combination Definitions" and looks for (NSCP 203.3 / 203.4 (verify)):
      1. 1.2D + 1.0E + f1 L         (dead factor about 1.2, with E and live)
      2. 0.9D +/- 1.0E              (dead factor about 0.9, with E)
      3. +X, -X, +Y, -Y             (static patterns used with + and - factors)
      4. eccentricity               (the 3 steps no e / +e / -e are inside ONE pattern; ETABS
                                     envelopes the steps in a combination - nothing to check)
      5. RS combinations            (RS case or scaled design RS combination in a strength combo)
      6. ρ                          (E factor >= ρ, from step 9)
      7. Ev = 0.5 Ca I D            (dead factors 1.2 + 0.5 Ca I and 0.9 - 0.5 Ca I)
      8. Ω0 combinations            (E factor >= 2.0, for collectors / discontinuous elements)
      9. ASD combinations           (E factor about 1/1.4 = 0.714, NSCP 203.4, for foundations)
    Items 1 and 2 only count a combination whose |E factor| is between 1.0 and 1.5 (E = ρ Eh,
    ρ <= 1.5), so an ASD combination (E/1.4) is never taken as a strength combination.
    FAIL only if NO seismic strength combination exists at all (lead D2). Everything else is
    WARN / NOTE, because factor choices (f1, Ω0, ASD) are the engineer's judgment.

How loads are recognised (not case sensitive)
    dead-type / live-type : etabs_tables.is_dead_load / is_live_load (word lists in settings.py)
    seismic E             : the design patterns, the RS cases, the scaled design RS combinations
    seismic strength list : etabs_tables.seismic_strength_combos (the same rule as step 10)

ETABS tables read
    "Load Combination Definitions" (Name, Load Name, SF) - optional (NOTE if missing)

`shared` keys
    reads  : patterns, rs_cases, scaled_combos, seismic_params (Ca, I);
             optional: redundancy_rho_x, redundancy_rho_y, dynamic_required
    writes : seismic_strength_combos (list of names; only when the table exists)
"""

import settings
from etabs_tables import (name_in_list, read_combo_factors, seismic_strength_combos,
                          is_dead_load, is_live_load, COMBO_TABLE)
from log_file import log
from step_result import StepResult

TITLE = "11 - Load Combinations"

NEEDS = ["patterns", "rs_cases", "scaled_combos", "seismic_params"]
WRITES = ["seismic_strength_combos"]

ASD_SEISMIC_FACTOR = 1.0 / 1.4    # E / 1.4, NSCP 203.4 (verify)
OMEGA_MINIMUM_FACTOR = 2.0        # an E factor this big is taken as an Ω0 combination
STRENGTH_E_LOW = 1.0              # strength combinations: 1.0 E ...
STRENGTH_E_HIGH = 1.5             # ... up to ρ E with ρ <= 1.5


def run(model, shared):
    """Step 11. Returns a StepResult."""
    result = StepResult(TITLE)
    combo_factors = read_combo_factors(model, result)
    if combo_factors is None:
        result.add_message("NOTE", f"Table '{COMBO_TABLE}' not found. Export it (or show it) to "
                                   f"check the load combinations, then Re-check.")
        return result
    seismic_names = _seismic_names(shared)
    strength = {}
    for combo in seismic_strength_combos(combo_factors, shared):
        strength[combo] = _describe(combo_factors[combo], seismic_names)
    shared["seismic_strength_combos"] = list(strength.keys())
    log(f"Load combinations: {len(combo_factors)} total, {len(strength)} seismic strength")
    _all_combos_table(result, combo_factors)
    if not strength:
        result.add_message("FAIL", "No seismic strength combination (dead + E) was found. Add "
                                   "the NSCP 203.3 combinations in ETABS, then Re-check.")
        return result
    _check_basic(result, strength, shared["seismic_params"])
    _check_signs(result, strength, shared)
    _check_rs(result, strength, combo_factors, shared)
    _check_rho(result, strength, shared)
    _check_special(result, strength, combo_factors, seismic_names)
    return result


# ----------------------------------------------------------------------------- names
def _seismic_names(shared):
    """{"x": [...], "y": [...]}: names that are earthquake load in each direction."""
    names = {}
    for direction in ("x", "y"):
        candidates = [shared["patterns"].get(f"design_{direction}", ""),
                      shared["rs_cases"].get(direction, ""),
                      shared["scaled_combos"].get(f"design_{direction}", "")]
        names[direction] = []
        for name in candidates:
            if name:
                names[direction].append(name)
    return names


# ----------------------------------------------------------------------------- one combination
def _describe(loads, seismic_names):
    """Summary of one combination: dead factor, has live, seismic factors per direction."""
    summary = {"dead": 0.0, "has_live": False, "E": {"x": [], "y": []}}
    for load_name, factor in loads.items():
        if is_dead_load(load_name):
            summary["dead"] = max(summary["dead"], factor)       # D factor (largest dead-type)
        if is_live_load(load_name) and factor != 0:
            summary["has_live"] = True
        for direction in ("x", "y"):
            if name_in_list(load_name, seismic_names[direction]):
                summary["E"][direction].append(factor)
    return summary


def _seismic_factors(summary):
    """All seismic factors of a combination (both directions) in one list."""
    return summary["E"]["x"] + summary["E"]["y"]


def _has_strength_E_factor(summary):
    """True if one |E factor| is between 1.0 and 1.5 (+/- tolerance): a STRENGTH level E."""
    tolerance = settings.COMBO_FACTOR_TOLERANCE
    for factor in _seismic_factors(summary):
        if STRENGTH_E_LOW - tolerance <= abs(factor) <= STRENGTH_E_HIGH + tolerance:
            return True
    return False


# ----------------------------------------------------------------------------- items 1, 2, 7
def _find(strength, dead_low, dead_high, needs_live):
    """Names of combos with dead factor in [dead_low, dead_high] and a strength-level E factor."""
    found = []
    for combo, summary in strength.items():
        if not dead_low <= summary["dead"] <= dead_high:
            continue
        if needs_live and not summary["has_live"]:
            continue
        if _has_strength_E_factor(summary):
            found.append(combo)
    return found


def _check_basic(result, strength, seismic_params):
    """Items 1, 2 and 7: 1.2D + 1.0E + f1L, 0.9D +/- 1.0E and Ev in the dead factor."""
    tolerance = settings.COMBO_FACTOR_TOLERANCE
    Ev_part = 0.5 * seismic_params["Ca"] * seismic_params["I"]   # Ev = 0.5 Ca I D, NSCP 208.5.1.1 (verify)
    gravity = _find(strength, 1.1, 1.2 + Ev_part + tolerance, True)
    uplift = _find(strength, 0.9 - Ev_part - tolerance, 1.0, False)
    _checklist_line(result, "1.2D + 1.0E + f1 L", gravity, "WARN")
    _checklist_line(result, "0.9D +/- 1.0E", uplift, "WARN")
    with_Ev = []
    for combo in gravity + uplift:
        dead = strength[combo]["dead"]
        if abs(dead - (1.2 + Ev_part)) <= tolerance or abs(dead - (0.9 - Ev_part)) <= tolerance:
            with_Ev.append(combo)
    result.add_message("NOTE", f"Ev = 0.5 Ca I D = {Ev_part:.3f} D: dead factors "
                               f"{1.2 + Ev_part:.3f} and {0.9 - Ev_part:.3f} include Ev.")
    _checklist_line(result, "Ev included in the dead factor", with_Ev, "WARN")


def _checklist_line(result, label, combos, status_if_missing):
    """One checklist line: PASS with the names, or the 'missing' status."""
    if combos:
        result.add_line(label, ", ".join(combos), "", "present", "PASS")
        return
    result.add_line(label, "not found", "", "present", status_if_missing)
    result.add_message(status_if_missing, f"No combination for '{label}' was found. Add it in "
                                          f"ETABS if your design needs it, then Re-check.")


# ----------------------------------------------------------------------------- items 3, 5, 6
def _check_signs(result, strength, shared):
    """Item 3: static patterns used with + and - factors."""
    for direction in ("x", "y"):
        pattern = shared["patterns"].get(f"design_{direction}", "")
        has_plus = False
        has_minus = False
        for summary in strength.values():
            for factor in summary["E"][direction]:
                has_plus = has_plus or factor > 0
                has_minus = has_minus or factor < 0
        status = "PASS" if has_plus and has_minus else "WARN"
        result.add_line(f"+/- {direction.upper()} ({pattern} and RS)",
                        f"+ {'yes' if has_plus else 'no'}, - {'yes' if has_minus else 'no'}",
                        "", "both", status)
    result.add_message("NOTE", "RS results are +/- envelopes (Max / Min), so a negative RS "
                               "factor is not needed. The eccentricity steps (no e, +e, -e) are "
                               "inside one pattern; ETABS envelopes them in a combination.")


def _check_rs(result, strength, combo_factors, shared):
    """Item 5: RS case or scaled design RS combination used in a strength combination."""
    rs_names = []
    for name in [shared["rs_cases"].get("x", ""), shared["rs_cases"].get("y", ""),
                 shared["scaled_combos"].get("design_x", ""),
                 shared["scaled_combos"].get("design_y", "")]:
        if name:
            rs_names.append(name)
    rs_combos = []
    for combo in strength:
        if _uses_any(combo_factors[combo], rs_names):
            rs_combos.append(combo)
    status = "WARN" if shared.get("dynamic_required") else "NOTE"
    _checklist_line(result, "RS in strength combinations", rs_combos, status)


def _uses_any(loads, names):
    """True if the combination's loads {name: factor} include any of `names`."""
    for load_name in loads:
        if name_in_list(load_name, names):
            return True
    return False


def _check_rho(result, strength, shared):
    """Item 6: E factor at least ρ (from step 9)."""
    for direction in ("x", "y"):
        rho = shared.get(f"redundancy_rho_{direction}")
        if rho is None:
            result.add_message("NOTE", f"rho {direction.upper()} not computed (step 9); "
                                       f"E factor = rho could not be checked.")
            continue
        largest_E = 0.0
        for summary in strength.values():
            for factor in summary["E"][direction]:
                largest_E = max(largest_E, abs(factor))
        status = "PASS" if largest_E >= rho - settings.COMBO_FACTOR_TOLERANCE else "WARN"
        result.add_line(f"E factor {direction.upper()} >= rho", round(largest_E, 3), "",
                        f">= {rho:.3f}", status)


# ----------------------------------------------------------------------------- items 8, 9
def _check_special(result, strength, combo_factors, seismic_names):
    """Items 8 and 9: Ω0 combinations and ASD combinations (judgment, WARN if missing)."""
    omega = []
    for combo, summary in strength.items():
        for factor in _seismic_factors(summary):
            if abs(factor) >= OMEGA_MINIMUM_FACTOR:
                omega.append(combo)
                break
    asd = []
    for combo, loads in combo_factors.items():
        for factor in _seismic_factors(_describe(loads, seismic_names)):
            if abs(abs(factor) - ASD_SEISMIC_FACTOR) <= settings.COMBO_FACTOR_TOLERANCE:
                asd.append(combo)
                break
    _checklist_line(result, "Omega_0 combinations (collectors, discontinuous elements)",
                    omega, "WARN")
    _checklist_line(result, "ASD combinations with E/1.4 (foundations, NSCP 203.4)", asd, "WARN")


def _all_combos_table(result, combo_factors):
    """Detail table: every combination and its loads."""
    rows = []
    for combo, loads in combo_factors.items():
        parts = []
        for load_name, factor in loads.items():
            parts.append(f"{factor:g} {load_name}")
        rows.append([combo, " + ".join(parts)])
    result.add_table("All load combinations", ["Combination", "Loads"], rows)
