"""
step_08_pdelta.py - STEP 8: P-delta stability coefficient θ, per story and direction.

Used by: step_list.py (the wizard).

What it does
    θ = Px Δ / (Vx hsx)          # NSCP 208.5.1.3 (verify) / UBC 1630.1.3
        Px  = unfactored gravity load (dead + floor live) AT AND ABOVE the story, kN
        Δ   = design-level ELASTIC story drift ΔS, m = ETABS drift ratio x story height
        Vx  = story shear of the design pattern, kN
        hsx = story height, m
        The worst of the 3 eccentricity steps (no e, +e, -e) is reported per story.
    θ <= 0.10 -> P-delta need not be considered.
    Zones 3 and 4: P-delta need not be considered when drift ratio <= 0.02 / R (exemption).
    θ > 0.10 and P-delta is OFF in ETABS -> FAIL (turn it on, re-run, Re-check).
    θ > 0.10 and P-delta is ON            -> WARN (review).
    θ > 0.10 and P-delta status unknown   -> WARN (export 'P-Delta Option Definition').

Gravity load Px
    From "Story Forces" at Location "Bottom": sum of |P| of the load patterns listed in
    "P-Delta Option Definition", each x 1.0 (UNFACTORED, even if ETABS uses 1.2 DEAD for its
    own P-delta analysis). If that is not possible, or the story's section cut looks wrong,
    the seismic weight at and above the story (story masses x g) is used instead.

Bad section cuts
    etabs_tables.section_cut_problems: the story shear of the design pattern drops going down,
    or the lateral case shows a big axial P. Those stories get a WARN ("UNRELIABLE").

ETABS tables read
    "P-Delta Option Definition" (Load Pattern, ScaleFactor, Automation Method) - optional
    "Story Forces" (Story, Output Case, Step Number, Location, P, VX, VY)
    "Story Drifts" (Story, Output Case, Step Number, Direction, Drift)

`shared` keys
    reads  : seismic_stories, story_height_m, patterns, seismic_params["R"];
             optional: story_mass_ton (fallback for Px), eccentricity_steps
    writes : pdelta_theta_max
"""

import settings
import nscp2015
from etabs_tables import (read_table, select_rows, largest_abs, value_for_name, name_in_list,
                          same_name, to_number, to_text, section_cut_problems,
                          eccentricity_label)
from log_file import log
from step_result import StepResult

TITLE = "8 - P-Delta Stability"

NEEDS = ["seismic_stories", "story_height_m", "patterns", "seismic_params"]
WRITES = ["pdelta_theta_max"]

STEP_NUMBERS = [1, 2, 3]          # no e, +e, -e

TABLE_HEADERS = ["Story", "Worst step", "P (kN)", "V (kN)", "Drift ratio", "h (m)", "theta",
                 "Drift <= 0.02/R?", "Section cut", "P from"]


def run(model, shared):
    """Step 8. Returns a StepResult."""
    result = StepResult(TITLE)
    pdelta = _pdelta_option(model, result)
    _report_pdelta_option(result, pdelta)
    force_rows = read_table(model, "Story Forces", result)
    drift_rows = read_table(model, "Story Drifts", result)
    tables = {"forces": force_rows, "drifts": drift_rows}
    largest_theta = 0.0
    for direction in ("x", "y"):
        stories = _theta_per_story(shared, result, tables, pdelta["patterns"], direction)
        result.add_table(f"P-delta theta {direction.upper()}", TABLE_HEADERS,
                         _table_rows(stories))
        theta = _judge(result, direction, stories, pdelta["is_on"])
        largest_theta = max(largest_theta, theta)
    shared["pdelta_theta_max"] = largest_theta
    log(f"P-delta: theta max = {largest_theta:.4f}")
    _closing_notes(result, shared)
    return result


# ----------------------------------------------------------------------------- P-delta option
def _pdelta_option(model, result):
    """
    {"is_on": True / False / None, "patterns": {pattern: ETABS scale factor}, "method": text}.
    is_on is None if the table is not exported (unknown).
    """
    rows = read_table(model, "P-Delta Option Definition", result, required=False)
    if not rows:
        return {"is_on": None, "patterns": {},
                "method": "unknown (export 'P-Delta Option Definition' to check)"}
    method = to_text(rows[0].get("Automation Method"))
    is_on = method != "" and method.lower() != "none"
    patterns = {}
    for row in rows:
        pattern = to_text(row.get("Load Pattern"))
        if pattern:
            patterns[pattern] = to_number(row.get("ScaleFactor"), default=1.0)
    return {"is_on": is_on, "patterns": patterns, "method": method or "None"}


def _report_pdelta_option(result, pdelta):
    """Line with the ETABS P-delta setting, and a NOTE with its load patterns."""
    result.add_line("P-delta in ETABS", pdelta["method"], "", "",
                    "PASS" if pdelta["is_on"] else "NOTE")
    if not pdelta["patterns"]:
        return
    parts = []
    for pattern, factor in pdelta["patterns"].items():
        parts.append(f"{factor:g} {pattern}")
    result.add_message("NOTE", "ETABS P-delta load: " + " + ".join(parts) +
                               ". theta uses these patterns UNFACTORED (x 1.0).")


# ----------------------------------------------------------------------------- per story
def _theta_per_story(shared, result, tables, pdelta_patterns, direction):
    """List of dicts (one per seismic story) with θ of the worst eccentricity step."""
    pattern = shared["patterns"][f"design_{direction}"]
    bad_cuts = section_cut_problems(tables["forces"], pattern, shared["seismic_stories"],
                                    direction)
    stories = []
    for story in shared["seismic_stories"]:
        height_m = value_for_name(shared["story_height_m"], story)
        if not height_m:
            result.add_message("WARN", f"{story}: story height unknown (step 0), theta not "
                                       f"computed. Check Story Definitions, then Re-check.")
            continue
        unreliable = name_in_list(story, bad_cuts)
        worst = _worst_step(shared, tables, pattern, story, direction)
        P_kN, P_basis = _gravity_P(shared, tables["forces"], pdelta_patterns, story, unreliable)
        if worst is None or P_kN is None:
            result.add_message("WARN", f"{direction.upper()} {story}: no story shear / drift / "
                                       f"gravity load found for '{pattern}', theta not computed.")
            continue
        stories.append(_theta_for_story(shared, story, height_m, worst, P_kN, P_basis,
                                        unreliable))
    return stories


def _theta_for_story(shared, story, height_m, worst, P_kN, P_basis, unreliable):
    """θ of one story as a dict."""
    R = shared["seismic_params"]["R"]
    story_drift_m = worst["drift_ratio"] * height_m                    # Δ = drift ratio x h
    theta = nscp2015.pdelta_theta(P_kN, story_drift_m, worst["V_kN"], height_m)  # θ = PΔ/(Vh)
    return {"story": story, "step": worst["step"], "P_kN": P_kN, "V_kN": worst["V_kN"],
            "drift_ratio": worst["drift_ratio"], "height_m": height_m, "theta": theta,
            "exempt": nscp2015.pdelta_exempt_zone_3_4(worst["drift_ratio"], R),
            "unreliable": unreliable, "P_basis": P_basis}


def _worst_step(shared, tables, pattern, story, direction):
    """
    The eccentricity step with the largest drift ratio / V (θ is proportional to it, P and h
    are the same for all steps). Returns {"V_kN", "drift_ratio", "step"} or None.
    """
    worst = None
    for step_number in STEP_NUMBERS:
        force_rows = select_rows(tables["forces"], case=pattern, story=story,
                                 step_number=step_number, location="Bottom")
        V_kN = largest_abs(force_rows, "V" + direction.upper())
        drift_rows = select_rows(tables["drifts"], case=pattern, story=story,
                                 step_number=step_number, direction=direction.upper())
        drift_ratio = largest_abs(drift_rows, "Drift")
        if not V_kN or drift_ratio is None:
            continue
        if worst is None or drift_ratio / V_kN > worst["drift_ratio"] / worst["V_kN"]:
            worst = {"V_kN": V_kN, "drift_ratio": drift_ratio,
                     "step": eccentricity_label(shared, pattern, step_number)}
    return worst


# ----------------------------------------------------------------------------- gravity load P
def _gravity_P(shared, force_rows, pdelta_patterns, story, unreliable):
    """Gravity Px at the story bottom (kN) and where it came from. (None, text) if unknown."""
    if pdelta_patterns and not unreliable:
        P_kN = _gravity_P_from_patterns(force_rows, pdelta_patterns, story)
        if P_kN is not None:
            return P_kN, "P-delta patterns x 1.0"
    return _gravity_P_from_mass(shared, story), "seismic weight (story masses x g)"


def _gravity_P_from_patterns(force_rows, pdelta_patterns, story):
    """
    Px = sum of |P| of the P-delta load patterns at the story bottom, kN, UNFACTORED
    (factor 1.0 - the code uses the unfactored dead + floor live load above the story).
    None if one pattern has no value (then the sum cannot be trusted).
    """
    total_P_kN = 0.0
    for pattern in pdelta_patterns:
        rows = select_rows(force_rows, case=pattern, story=story, location="Bottom")
        P_kN = largest_abs(rows, "P")
        if P_kN is None:
            return None
        total_P_kN = total_P_kN + P_kN
    return total_P_kN


def _gravity_P_from_mass(shared, story):
    """Fallback: Px = sum of story mass x g at and above the story, kN. None if a mass is missing."""
    story_mass_ton = shared.get("story_mass_ton", {})
    total_P_kN = 0.0
    for name in shared["seismic_stories"]:            # top first
        mass_ton = value_for_name(story_mass_ton, name)
        if mass_ton is None:
            return None
        total_P_kN = total_P_kN + mass_ton * settings.GRAVITY_G     # W = m g
        if same_name(name, story):
            return total_P_kN
    return None


# ----------------------------------------------------------------------------- reporting
def _table_rows(stories):
    """Detail table rows (same order as TABLE_HEADERS)."""
    rows = []
    for item in stories:
        rows.append([item["story"], item["step"], round(item["P_kN"], 1), round(item["V_kN"], 1),
                     round(item["drift_ratio"], 6), item["height_m"], round(item["theta"], 4),
                     "yes" if item["exempt"] else "no",
                     "UNRELIABLE" if item["unreliable"] else "ok", item["P_basis"]])
    return rows


def _judge(result, direction, stories, pdelta_is_on):
    """Status lines / messages for one direction (lead D2). Returns the largest θ."""
    largest_theta = 0.0
    for item in stories:
        largest_theta = max(largest_theta, item["theta"])
        if item["unreliable"]:
            result.add_message("WARN", f"{direction.upper()} {item['story']}: story shear or axial "
                                       f"force looks wrong (bad section cut). theta here uses Px "
                                       f"from the story masses and is less reliable.")
        if item["theta"] > settings.PDELTA_THETA_LIMIT:
            _theta_too_high(result, direction, item, pdelta_is_on)
    status = "PASS" if largest_theta <= settings.PDELTA_THETA_LIMIT else "WARN"
    result.add_line(f"theta max {direction.upper()}", round(largest_theta, 4), "",
                    f"<= {settings.PDELTA_THETA_LIMIT}", status)
    return largest_theta


def _theta_too_high(result, direction, item, pdelta_is_on):
    """θ > 0.10: FAIL if P-delta is off, WARN if it is on or unknown."""
    where = f"{direction.upper()} {item['story']}: theta = {item['theta']:.3f} > 0.10"
    if pdelta_is_on is None:
        result.add_message("WARN", f"{where}. P-delta status unknown: export 'P-Delta Option "
                                   f"Definition', then Re-check.")
    elif pdelta_is_on:
        result.add_message("WARN", f"{where}. P-delta is on in ETABS; review stability.")
    else:
        result.add_message("FAIL", f"{where} and P-delta is not on. Turn on P-delta in ETABS "
                                   f"(Define > P-Delta Options), re-run, then Re-check.")


def _closing_notes(result, shared):
    """NOTEs about the exemption and the drift used."""
    R = shared["seismic_params"]["R"]
    result.add_message("NOTE", f"Zones 3 and 4: P-delta need not be considered where the drift "
                               f"ratio <= 0.02/R = {0.02 / R:.5f} (column 'Drift <= 0.02/R?').")
    result.add_message("NOTE", "Δ is taken from the ETABS analysis, which already includes "
                               "P-delta when it is on, so theta is slightly conservative.")
