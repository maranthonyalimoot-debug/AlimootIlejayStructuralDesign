"""
step_09_redundancy.py - STEP 9: reliability / redundancy factor ρ, per direction.

Used by: step_list.py (the wizard). Step 11 reads the ρ values (E = ρ Eh + Ev).

What it does
    ρ = 2 - 6.1 / (r_max sqrt(A_B)),   1.0 <= ρ <= 1.5         # NSCP Eq. 208-3 (verify) / UBC Eq. 30-3
        r_i   = largest element shear / story shear, for each story in the LOWER 2/3 of the
                height (NSCP 208.5.1.1 (verify) / UBC 1630.1.1)
        walls : r_i = (V_wall / V_story) x (3.05 / l_w)  with l_w = wall length in m
                (UBC writes 10 / l_w with l_w in ft; 10 ft = 3.05 m)
                V_wall and V_story come from the SAME eccentricity step (no e, +e, -e);
                r_i is the largest over the 3 steps.
        r_max = largest r_i,   A_B = ground floor area in m² (you type it in)
    This step only uses wall piers ("Pier Forces"). Frame columns (r = 80 % of the sum of the
    shears in column pairs) are NOT computed: check frames yourself if they govern.
    Dual systems: r_i may be taken as 80 % of the value calculated (NOTE only, not applied).
    ρ is REPORTED (NOTE). SMRF: ρ must not exceed 1.25 (a requirement -> FAIL).

Pier direction
    Pier shear V2 is in the pier's own axis. Under the X pattern, piers that run in Y carry
    almost no V2, so taking |V2| of every pier under the X pattern is a fair simplification.

ETABS tables read
    "Pier Forces" (Story, Pier, Output Case, Step Number, V2)          - optional
    "Pier Section Properties" (Story, Pier, Width Bot, Thick Bot)      - optional
    "Story Forces" (Story, Output Case, Step Number, Location, VX, VY)

`shared` keys
    reads  : patterns, seismic_stories, story_elevation_m, base_story, hn_m;
             user_inputs["ground_floor_area_m2"], user_inputs["structural_system"]
    writes : redundancy_rho_x, redundancy_rho_y   (only when they can be computed)
"""

import nscp2015
from etabs_tables import (read_table, select_rows, largest_abs, value_for_name, same_name,
                          to_number, to_text, read_pier_sections, eccentricity_label)
from log_file import log
from step_result import StepResult

TITLE = "9 - Redundancy (rho)"

NEEDS = ["patterns", "seismic_stories", "story_elevation_m", "base_story", "hn_m"]
WRITES = ["redundancy_rho_x", "redundancy_rho_y"]

# 10 ft written in metres: the wall length factor 10 / l_w (ft) becomes 3.05 / l_w (m).
WALL_LENGTH_FACTOR_M = 3.05

STEP_NUMBERS = [1, 2, 3]          # no e, +e, -e

EXPORT_HELP = ("To compute rho, export (or show) the tables 'Pier Forces' and 'Pier Section "
               "Properties' for the design patterns, and type the ground floor area A_B (m²). "
               "Formula: rho = 2 - 6.1 / (r_max sqrt(A_B)), 1.0 <= rho <= 1.5, "
               "r_i = (V_wall / V_story)(3.05 / l_w) for walls in the lower 2/3 of the height.")


def run(model, shared):
    """Step 9. Returns a StepResult."""
    result = StepResult(TITLE)
    pier_rows = read_table(model, "Pier Forces", result, required=False)
    section_rows = read_table(model, "Pier Section Properties", result, required=False)
    if not pier_rows or not section_rows:
        result.add_message("NOTE", "Pier tables not found. " + EXPORT_HELP)
        return result
    area_m2 = to_number(shared["user_inputs"].get("ground_floor_area_m2"))
    if not area_m2:
        result.add_message("NOTE", "Type the ground floor area A_B (m²) in the Inputs... window to "
                                   "compute rho. " + EXPORT_HELP)
        return result
    stories = _lower_two_thirds_stories(shared, result)
    if stories is None:
        return result
    tables = {"piers": pier_rows, "sections": read_pier_sections(section_rows),
              "forces": read_table(model, "Story Forces", result)}
    for direction in ("x", "y"):
        _one_direction(shared, result, tables, stories, direction, area_m2)
    _closing_notes(result, shared)
    return result


# ----------------------------------------------------------------------------- stories
def _lower_two_thirds_stories(shared, result):
    """Seismic stories whose top is at or below 2/3 of hn above the base story. None = error."""
    base_elevation_m = value_for_name(shared["story_elevation_m"], shared["base_story"])
    if base_elevation_m is None:
        result.add_message("WARN", f"Elevation of the base story '{shared['base_story']}' is "
                                   f"unknown, so rho was not computed. Re-check from step 0.")
        return None
    limit_m = 2.0 / 3.0 * shared["hn_m"]               # lower 2/3 of the height, NSCP 208.5.1.1
    stories = []
    for name in shared["seismic_stories"]:
        elevation_m = value_for_name(shared["story_elevation_m"], name)
        if elevation_m is None:
            result.add_message("WARN", f"Story '{name}': elevation unknown, left out of rho.")
            continue
        if elevation_m - base_elevation_m <= limit_m + 0.001:
            stories.append(name)
    return stories


# ----------------------------------------------------------------------------- one direction
def _one_direction(shared, result, tables, stories, direction, area_m2):
    """Compute, report and store ρ for one direction."""
    pattern = shared["patterns"][f"design_{direction}"]
    story_results = []
    for story in stories:
        best = _r_for_story(shared, tables, pattern, story, direction)
        if best is not None:
            story_results.append(best)
    result.add_table(f"Redundancy r_i {direction.upper()}",
                     ["Story", "Step", "Story shear (kN)", "Governing pier", "l_w (m)", "r_i"],
                     _table_rows(story_results))
    r_max = 0.0
    for item in story_results:
        r_max = max(r_max, item["r_i"])
    if r_max <= 0:
        result.add_message("NOTE", f"{direction.upper()}: no pier with a known length and shear "
                                   f"was found in the lower 2/3. Check 'Pier Section Properties'.")
        return
    _report_rho(shared, result, direction, r_max, area_m2)


def _r_for_story(shared, tables, pattern, story, direction):
    """Largest r_i of one story over the 3 eccentricity steps, as a dict. None if no data."""
    best = None
    for step_number in STEP_NUMBERS:
        force_rows = select_rows(tables["forces"], case=pattern, story=story,
                                 step_number=step_number, location="Bottom")
        story_shear_kN = largest_abs(force_rows, "V" + direction.upper())
        if not story_shear_kN:
            continue
        pier_shears = _pier_shears_kN(tables["piers"], pattern, story, step_number)
        for pier, shear_kN in pier_shears.items():
            section = _section_for(tables["sections"], pier, story)
            if section is None:
                continue
            length_m = section["length_m"]
            r_i = (shear_kN / story_shear_kN) * (WALL_LENGTH_FACTOR_M / length_m)  # UBC 1630.1.1
            if best is None or r_i > best["r_i"]:
                best = {"story": story, "step": eccentricity_label(shared, pattern, step_number),
                        "story_shear_kN": story_shear_kN, "pier": pier,
                        "length_m": length_m, "r_i": r_i}
    return best


def _pier_shears_kN(pier_rows, pattern, story, step_number):
    """{pier: largest |V2|} at one story for one eccentricity step, any location."""
    shears = {}
    for row in select_rows(pier_rows, case=pattern, story=story, step_number=step_number):
        shear_kN = to_number(row.get("V2"))
        if shear_kN is None:
            continue
        pier = to_text(row.get("Pier"))
        shears[pier] = max(shears.get(pier, 0.0), abs(shear_kN))
    return shears


def _section_for(sections, pier, story):
    """The {"length_m", "thickness_m"} of (pier, story), names not case sensitive. None if not there."""
    for (section_pier, section_story), section in sections.items():
        if same_name(section_pier, pier) and same_name(section_story, story):
            return section
    return None


# ----------------------------------------------------------------------------- reporting
def _table_rows(story_results):
    """Detail table rows."""
    rows = []
    for item in story_results:
        rows.append([item["story"], item["step"], round(item["story_shear_kN"], 1),
                     item["pier"], item["length_m"], round(item["r_i"], 4)])
    return rows


def _report_rho(shared, result, direction, r_max, area_m2):
    """Compute ρ, store it, and add the line and messages (ρ > 1 = NOTE, lead D2)."""
    rho = nscp2015.redundancy_rho(r_max, area_m2)      # ρ = 2 - 6.1/(r_max sqrt(A_B)), Eq. 208-3
    shared[f"redundancy_rho_{direction}"] = rho
    log(f"Redundancy {direction}: r_max = {r_max:.4f}, rho = {rho:.3f}")
    system = shared["user_inputs"].get("structural_system", "")
    rho_limit = nscp2015.redundancy_rho_limit(system)
    status = "FAIL" if rho > rho_limit + 1e-9 else "NOTE"
    result.add_line(f"rho {direction.upper()} (r_max = {r_max:.3f})", round(rho, 3), "",
                    f"1.0 to {rho_limit}", status)
    if status == "FAIL":
        result.add_message("FAIL", f"rho {direction.upper()} = {rho:.3f} > {rho_limit} for "
                                   f"'{system}'. Add bays / walls so rho <= {rho_limit}, re-run, "
                                   f"then Re-check.")
    elif rho > 1.0:
        result.add_message("NOTE", f"rho {direction.upper()} = {rho:.3f} > 1.0: use E = "
                                   f"rho x Eh + Ev in the load combinations (step 11).")


def _closing_notes(result, shared):
    """NOTEs: only walls used; dual-system 0.8 r_i option."""
    result.add_message("NOTE", "Only wall piers are used. Frame columns are not included; "
                               "check them yourself if frames take a large share of the shear.")
    system = to_text(shared["user_inputs"].get("structural_system", ""))
    if "dual" in system.lower():
        result.add_message("NOTE", "Dual system: r_i may be taken as 80 % of the value "
                                   "calculated (0.8 r_i, NSCP 208.5.1.1 (verify)). Not applied "
                                   "here; engineer's judgment.")
