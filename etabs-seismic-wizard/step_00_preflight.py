"""
step_00_preflight.py - STEP 0: can the wizard read this model, and what is in it?

Used by: step_list.py (first step of the wizard).

What it does
    1. Checks that the analysis has been run.
    2. Reads the stories (names, heights, elevations). The ETABS default bottom story "Base" is
       not listed in "Story Definitions"; it is added at elevation 0 m.
    3. Finds the auto-seismic load patterns (EX, EY and the optional drift patterns),
       their "(1/3)", "(2/3)", "(3/3)" eccentricity variants, and the seismic story range
       (Top Story / Bottom Story of the design X pattern, reported as set in ETABS).
    4. Finds the response spectrum cases (SpecX, SpecY). Missing = NOTE (step 6 decides).
    5. Finds the scaled RS combinations and tells ETABS to show them in the result tables.
    The wizard only reports what it finds. It never changes the model.

ETABS tables read
    "Story Definitions", "Load Pattern Definitions - Auto Seismic - UBC 97",
    "Load Pattern Definitions" (optional: load type Seismic / Seismic (Drift)), "Base Reactions"
    (optional), "Load Case Definitions - Response Spectrum" (optional)

`shared` keys read     none (this is the first step)
`shared` keys written  see WRITES below (described in step_list.py)
"""

import settings
from etabs_tables import (find_name, get_value, is_yes, largest_abs, read_table, rows_where, same_name,
                          select_rows, to_number, to_text)
from log_file import log
from step_result import StepResult

TITLE = "0 - Preflight"
NEEDS = []
WRITES = ["stories_top_down", "story_height_m", "story_elevation_m", "seismic_stories",
          "base_story", "hn_m", "patterns", "rs_cases", "scaled_combos", "auto_seismic",
          "eccentricity_steps"]

STORY_TABLE = "Story Definitions"
AUTO_SEISMIC_TABLE = "Load Pattern Definitions - Auto Seismic - UBC 97"
LOAD_PATTERNS_TABLE = "Load Pattern Definitions"
BASE_REACTIONS_TABLE = "Base Reactions"
RS_CASE_TABLE = "Load Case Definitions - Response Spectrum"
ETABS_BASE_STORY = "Base"          # ETABS default bottom story, not in "Story Definitions"

# The eccentricity flag columns, in the order ETABS numbers the steps (Step Number 1, 2, 3).
ECCENTRICITY_FLAGS = {
    "x": [{"column": "X Dir?", "label": "no e"},
          {"column": "X Dir Plus Ecc?", "label": "+e"},
          {"column": "X Dir Minus Ecc?", "label": "-e"}],
    "y": [{"column": "Y Dir?", "label": "no e"},
          {"column": "Y Dir Plus Ecc?", "label": "+e"},
          {"column": "Y Dir Minus Ecc?", "label": "-e"}],
}

# What to look for: key in shared["patterns"] -> name in settings.py, direction, drift or not.
PATTERNS_WANTED = {
    "design_x": {"settings_name": settings.SEISMIC_PATTERN_X, "direction": "x", "is_drift": False,
                 "label": "EQ design X"},
    "design_y": {"settings_name": settings.SEISMIC_PATTERN_Y, "direction": "y", "is_drift": False,
                 "label": "EQ design Y"},
    "drift_x": {"settings_name": settings.DRIFT_PATTERN_X, "direction": "x", "is_drift": True,
                "label": "EQ drift X"},
    "drift_y": {"settings_name": settings.DRIFT_PATTERN_Y, "direction": "y", "is_drift": True,
                "label": "EQ drift Y"},
}

SCALED_COMBOS_WANTED = {
    "design_x": settings.SCALED_RS_COMBO_DESIGN_X,
    "design_y": settings.SCALED_RS_COMBO_DESIGN_Y,
    "drift_x": settings.SCALED_RS_COMBO_DRIFT_X,
    "drift_y": settings.SCALED_RS_COMBO_DRIFT_Y,
}


def run(model, shared):
    """Run the preflight checks. Returns a StepResult."""
    result = StepResult(TITLE)
    if not model.analysis_has_run():
        result.add_message("BLOCK", "The model has not been analysed. Run the analysis in ETABS "
                                    "(F5), then press Re-check.")
        return result
    result.add_line("Analysis has been run", "Yes")

    found_rows = []          # rows for the "What the wizard found" table
    if not _read_stories(model, shared, result):
        return result
    if not _read_seismic_patterns(model, shared, result, found_rows):
        return result
    if not _read_story_range(shared, result):
        return result
    base_reaction_rows = read_table(model, BASE_REACTIONS_TABLE, result, required=False)
    _find_rs_cases(model, shared, result, found_rows, base_reaction_rows)
    _find_scaled_combos(model, shared, result, found_rows, base_reaction_rows)
    result.add_table("What the wizard found in the model",
                     ["Item", "ETABS name", "How it was found"], found_rows)
    return result


# ----------------------------------------------------------------------------- stories
def _read_stories(model, shared, result):
    """Read "Story Definitions" (listed top to bottom). Returns False (BLOCK) if it cannot."""
    rows = read_table(model, STORY_TABLE, result)
    stories_top_down = _stories_from_rows(rows, result)
    if not stories_top_down:
        return False
    _add_elevations(stories_top_down)

    story_height_m = {}
    story_elevation_m = {}
    for story in stories_top_down:
        story_height_m[story["name"]] = story["height_m"]
        story_elevation_m[story["name"]] = story["elevation_m"]
    shared["stories_top_down"] = stories_top_down
    shared["story_height_m"] = story_height_m
    shared["story_elevation_m"] = story_elevation_m
    result.add_line("Number of stories in the model (with the base)", len(stories_top_down))
    log(f"Stories (top first): {list(story_elevation_m.items())}")
    return True


def _stories_from_rows(rows, result):
    """List of {"name", "height_m", "elevation_m"} (top first), plus "Base" at the bottom.
    [] with a BLOCK message if a height is blank or text."""
    if not rows:
        result.add_message("BLOCK", f"Table '{STORY_TABLE}' is empty. Check the model, then Re-check.")
        return []
    stories_top_down = []
    for row in rows:
        name = to_text(row.get("Name"))
        height_m = to_number(row.get("Height"))
        if height_m is None:
            result.add_message("BLOCK", f"Story '{name}': the 'Height' in table '{STORY_TABLE}' is "
                                        "blank or not a number. Check the story data, then Re-check.")
            return []
        stories_top_down.append({"name": name, "height_m": height_m, "elevation_m": 0.0})

    names = []
    for story in stories_top_down:
        names.append(story["name"])
    if find_name(names, ETABS_BASE_STORY) is None:
        # ETABS always has a bottom story "Base" at elevation 0 that is not in the table.
        stories_top_down.append({"name": ETABS_BASE_STORY, "height_m": 0.0, "elevation_m": 0.0})
    return stories_top_down


def _add_elevations(stories_top_down):
    """Elevation of each story = sum of the heights from the bottom (the base is at 0 m)."""
    elevation_m = 0.0
    for story in reversed(stories_top_down):
        elevation_m = elevation_m + story["height_m"]
        story["elevation_m"] = round(elevation_m, 6)


def _find_story_index(stories_top_down, story_name):
    """Position of a story in the top-down list, or None if not found."""
    for index, story in enumerate(stories_top_down):
        if same_name(story["name"], story_name):
            return index
    return None


def _read_story_range(shared, result):
    """Seismic story range = Top Story down to (not including) Bottom Story of the design X pattern."""
    stories = shared["stories_top_down"]
    design_x = shared["patterns"]["design_x"]
    parent_row = shared["auto_seismic"][design_x]["parent"]
    top_story = to_text(parent_row.get("Top Story"))
    bottom_story = to_text(parent_row.get("Bottom Story"))
    top_index = _find_story_index(stories, top_story)
    bottom_index = _find_story_index(stories, bottom_story)
    if top_index is None or bottom_index is None or top_index >= bottom_index:
        result.add_message("BLOCK", f"Pattern '{design_x}': Top Story '{top_story}' / Bottom Story "
                                    f"'{bottom_story}' were not found in '{STORY_TABLE}'. Check the "
                                    "auto-seismic pattern in ETABS, then Re-check.")
        return False

    seismic_stories = []
    for story in stories[top_index:bottom_index]:
        seismic_stories.append(story["name"])
    # hn = height from the seismic base (Bottom Story) up to the Top Story, m
    hn_m = stories[top_index]["elevation_m"] - stories[bottom_index]["elevation_m"]
    shared["seismic_stories"] = seismic_stories
    shared["base_story"] = stories[bottom_index]["name"]
    shared["hn_m"] = round(hn_m, 6)
    result.add_line("Top Story (as set in ETABS)", stories[top_index]["name"])
    result.add_line("Bottom Story / seismic base (as set in ETABS)", stories[bottom_index]["name"])
    result.add_line("Height hn", round(hn_m, 3), "m")
    result.add_line("Number of stories in the seismic range", len(seismic_stories))
    _check_ey_range_is_the_same(shared, result, top_story, bottom_story)
    return True


def _check_ey_range_is_the_same(shared, result, top_story, bottom_story):
    """WARN if the design Y pattern has another Top/Bottom Story than the design X pattern."""
    design_y = shared["patterns"]["design_y"]
    parent_row = shared["auto_seismic"][design_y]["parent"]
    same_top = same_name(parent_row.get("Top Story"), top_story)
    same_bottom = same_name(parent_row.get("Bottom Story"), bottom_story)
    if not (same_top and same_bottom):
        result.add_message("WARN", f"Pattern '{design_y}' has a different Top/Bottom Story from "
                                   f"'{shared['patterns']['design_x']}'. The wizard uses the X pattern's "
                                   "range. Make both the same in ETABS if that was not intended.")


# ----------------------------------------------------------------------------- auto-seismic patterns
def _split_variant_name(name):
    """
    {"parent": "EX", "number": 2} for "EX(2/3)".   {"parent": "EX", "number": None} for "EX".
    The "(n/3)" rows are the eccentricity variants ETABS makes for one auto-seismic pattern.
    """
    text = to_text(name)
    not_a_variant = {"parent": text, "number": None}
    if not text.endswith(")") or "(" not in text:
        return not_a_variant
    open_position = text.rfind("(")
    inside = text[open_position + 1:-1]            # e.g. "2/3"
    if "/" not in inside:
        return not_a_variant
    number_text = inside.split("/")[0]
    if not number_text.isdigit():
        return not_a_variant
    return {"parent": text[:open_position].strip(), "number": int(number_text)}


def _group_auto_seismic_rows(rows):
    """Returns {parent name: {"parent": row, "variants": [rows in order 1, 2, 3]}}."""
    groups = {}
    variants_by_number = {}                         # parent name -> {number: row}
    for row in rows:
        split = _split_variant_name(row.get("Name"))
        if split["number"] is None:
            groups[split["parent"]] = {"parent": row, "variants": []}
            variants_by_number[split["parent"]] = {}
    for row in rows:
        split = _split_variant_name(row.get("Name"))
        parent_name = find_name(list(groups.keys()), split["parent"])
        if split["number"] is not None and parent_name is not None:
            variants_by_number[parent_name][split["number"]] = row

    for parent_name, group in groups.items():
        numbers = sorted(variants_by_number[parent_name].keys())
        for number in numbers:
            group["variants"].append(variants_by_number[parent_name][number])
    return groups


def _pattern_direction(parent_row):
    """'x', 'y' or '' from the direction flags of the parent row."""
    for direction in ("x", "y"):
        for flag in ECCENTRICITY_FLAGS[direction]:
            if is_yes(parent_row.get(flag["column"])):
                return direction
    return ""


def _read_seismic_patterns(model, shared, result, found_rows):
    """
    Find the design and drift seismic patterns for X and Y from what is defined in ETABS:
    every UBC 97 auto-seismic pattern, its direction (X Dir? / Y Dir? flags) and its load type
    ("Seismic" = design, "Seismic (Drift)" = drift). Names like EX or EQX do not matter.
    BLOCK if no design pattern is found for X or Y.
    """
    rows = read_table(model, AUTO_SEISMIC_TABLE, result)
    groups = _group_auto_seismic_rows(rows)
    pattern_types = _read_pattern_types(model, result)
    patterns = {}
    for key, wanted in PATTERNS_WANTED.items():
        patterns[key] = _pick_pattern(groups, pattern_types, wanted, found_rows, result)
    if patterns["design_x"] == "" or patterns["design_y"] == "":
        _block_no_design_pattern(groups, pattern_types, result)
        return False

    shared["patterns"] = patterns
    shared["auto_seismic"] = {}
    shared["eccentricity_steps"] = {}
    for pattern_name in patterns.values():
        if pattern_name == "":
            continue
        group = groups[pattern_name]
        shared["auto_seismic"][pattern_name] = group
        direction = _pattern_direction(group["parent"])
        shared["eccentricity_steps"][pattern_name] = _eccentricity_steps(group, direction, result)
    log(f"Seismic patterns: {patterns}")
    return True


def _read_pattern_types(model, result):
    """
    {pattern name: load type text} from "Load Pattern Definitions", e.g. {"EQX": "Seismic",
    "EQX_DRIFT": "Seismic (Drift)"}. {} if the table is not available (then the name is used).
    """
    pattern_types = {}
    for row in read_table(model, LOAD_PATTERNS_TABLE, result, required=False):
        name = to_text(get_value(row, "Name", "Load Pattern", "LoadPat"))
        load_type = to_text(get_value(row, "Type", "Load Type", "Design Type"))
        if name:
            pattern_types[name] = load_type
    return pattern_types


def _is_drift_pattern(pattern_name, pattern_types):
    """
    True for a drift-level seismic pattern. Uses the ETABS load type "Seismic (Drift)" when known,
    otherwise the word DRIFT in the name.
    """
    real_name = find_name(list(pattern_types.keys()), pattern_name)
    if real_name is not None and pattern_types[real_name]:
        return "drift" in pattern_types[real_name].lower()
    return "DRIFT" in pattern_name.upper()


def _how_type_was_found(pattern_name, pattern_types):
    """Text for the 'How it was found' column."""
    if find_name(list(pattern_types.keys()), pattern_name) is not None:
        return "detected: auto-seismic UBC 97, direction flags and load type"
    return "detected: auto-seismic UBC 97, direction flags and name"


def _pattern_candidates(groups, pattern_types, wanted):
    """Auto-seismic patterns with the wanted direction and the wanted type (design or drift)."""
    candidates = []
    for parent_name, group in groups.items():
        same_direction = _pattern_direction(group["parent"]) == wanted["direction"]
        same_kind = _is_drift_pattern(parent_name, pattern_types) == wanted["is_drift"]
        if same_direction and same_kind:
            candidates.append(parent_name)
    return candidates


def _pick_pattern(groups, pattern_types, wanted, found_rows, result):
    """
    One pattern for this direction and type. If ETABS has several, the name in settings.py
    decides; otherwise the first one is used with a WARN. Returns the real name or ''.
    """
    label = wanted["label"]
    candidates = _pattern_candidates(groups, pattern_types, wanted)
    if not candidates:
        found_rows.append([label, "(none)", "not found"])
        return ""
    if len(candidates) == 1:
        chosen = candidates[0]
        found_rows.append([label, chosen, _how_type_was_found(chosen, pattern_types)])
        return chosen

    chosen = find_name(candidates, wanted["settings_name"])
    if chosen is not None:
        found_rows.append([label, chosen, "several found; settings.py name used"])
        return chosen
    chosen = candidates[0]
    found_rows.append([label, chosen, "several found; first one used"])
    result.add_message("WARN", f"Several patterns could be {label}: {', '.join(candidates)}. "
                               f"'{chosen}' was used. Put the one you want in settings.py.")
    return chosen


def _block_no_design_pattern(groups, pattern_types, result):
    """BLOCK message that lists what WAS found, so the engineer can see what is wrong."""
    found = []
    for parent_name, group in groups.items():
        direction = _pattern_direction(group["parent"]).upper() or "no direction"
        kind = "drift" if _is_drift_pattern(parent_name, pattern_types) else "design"
        found.append(f"{parent_name} ({direction}, {kind})")
    found_text = ", ".join(found) if found else "none"
    result.add_message("BLOCK", "A UBC 97 auto-seismic DESIGN pattern (load type 'Seismic') is needed "
                                f"for both X and Y. Auto-seismic patterns found: {found_text}. "
                                "Define the missing one in ETABS, run, then Re-check.")


def _eccentricity_steps(group, direction, result):
    """{1: "no e", 2: "+e", 3: "-e"} from the parent's flags, in ETABS step order."""
    steps = {}
    step_number = 1
    for flag in ECCENTRICITY_FLAGS.get(direction, []):
        if is_yes(group["parent"].get(flag["column"])):
            steps[step_number] = flag["label"]
            step_number = step_number + 1

    pattern_name = to_text(group["parent"].get("Name"))
    if len(steps) < 3:
        result.add_message("WARN", f"Pattern '{pattern_name}' does not have all three eccentricity cases "
                                   "(no e, +e, -e) ticked. Tick all three in ETABS, run, then Re-check.")
    if len(group["variants"]) != len(steps):
        result.add_message("WARN", f"Pattern '{pattern_name}': found {len(group['variants'])} '(n/3)' rows "
                                   f"but {len(steps)} ticked eccentricity cases. Re-run the analysis.")
    return steps


# ----------------------------------------------------------------------------- response spectrum
def _add_unique_name(names, name):
    """Add a name to the list if it is not blank and not there yet (not case sensitive)."""
    if name and find_name(names, name) is None:
        names.append(name)


def _rs_case_candidates(model, result, base_reaction_rows):
    """Names of RS cases: from the RS case definition table if exported, else from Base Reactions."""
    names = []
    for row in read_table(model, RS_CASE_TABLE, result, required=False):
        _add_unique_name(names, to_text(row.get("Name")))
    if names:
        return names
    for row in rows_where(base_reaction_rows, "Case Type", "LinRespSpec"):
        _add_unique_name(names, to_text(row.get("Output Case")))
    return names


def _find_rs_cases(model, shared, result, found_rows, base_reaction_rows):
    """Find SpecX / SpecY. Missing = NOTE: step 6 decides if they are needed (dynamic analysis)."""
    candidates = _rs_case_candidates(model, result, base_reaction_rows)
    rs_cases = {
        "x": _pick_rs_case(candidates, "x", settings.RS_CASE_X, base_reaction_rows, found_rows, result),
        "y": _pick_rs_case(candidates, "y", settings.RS_CASE_Y, base_reaction_rows, found_rows, result),
    }
    shared["rs_cases"] = rs_cases
    if rs_cases["x"] == "" or rs_cases["y"] == "":
        result.add_message("NOTE", f"Response spectrum case '{settings.RS_CASE_X}' or "
                                   f"'{settings.RS_CASE_Y}' was not found. It is only needed when dynamic "
                                   "analysis is required (step 5 decides, step 6 checks). To use it, "
                                   "define it (or set its name in settings.py), run, then Re-check.")


def _pick_rs_case(candidates, direction, settings_name, base_reaction_rows, found_rows, result):
    """The RS case for one direction: the settings.py name, else the one that pushes this way."""
    item_label = f"RS case {direction.upper()}"
    real_name = find_name(candidates, settings_name)
    if real_name is not None:
        found_rows.append([item_label, real_name, "settings.py"])
        return real_name

    for name in candidates:
        if _main_direction_of_case(base_reaction_rows, name) == direction:
            found_rows.append([item_label, name, "auto-detected (largest base shear direction)"])
            result.add_message("NOTE", f"'{settings_name}' was not found, so '{name}' was auto-detected as "
                                       f"{item_label}. Change the name in settings.py if this is wrong.")
            return name
    found_rows.append([item_label, "(none)", "not found"])
    return ""


def _main_direction_of_case(base_reaction_rows, case_name):
    """'x' if |FX| > |FY| in Base Reactions for this case, 'y' if smaller, '' if no numbers."""
    rows = select_rows(base_reaction_rows, case=case_name)
    force_x_kN = largest_abs(rows, "FX")
    force_y_kN = largest_abs(rows, "FY")
    if force_x_kN is None or force_y_kN is None:
        return ""
    if force_x_kN > force_y_kN:
        return "x"
    return "y"


# ----------------------------------------------------------------------------- scaled combinations
def _all_combo_names(model, base_reaction_rows):
    """Combination names from ETABS, plus any "Combination" rows already in Base Reactions."""
    names = []
    for name in model.combo_names():
        _add_unique_name(names, to_text(name))
    for row in rows_where(base_reaction_rows, "Case Type", "Combination"):
        _add_unique_name(names, to_text(row.get("Output Case")))
    return names


def _find_scaled_combos(model, shared, result, found_rows, base_reaction_rows):
    """Find the 4 scaled RS combos (missing ones are only a NOTE here; step 6 checks them)."""
    combo_names = _all_combo_names(model, base_reaction_rows)
    scaled_combos = {}
    missing_names = []
    for key, wanted_name in SCALED_COMBOS_WANTED.items():
        real_name = find_name(combo_names, wanted_name)
        if real_name is None:
            scaled_combos[key] = ""
            missing_names.append(wanted_name)
            found_rows.append([f"Scaled RS combo ({key})", "(none)", "not found"])
        else:
            scaled_combos[key] = real_name
            found_rows.append([f"Scaled RS combo ({key})", real_name, "settings.py"])
    shared["scaled_combos"] = scaled_combos
    if missing_names:
        _note_missing_scaled_combos(missing_names, combo_names, result)

    combos_to_show = []
    for name in scaled_combos.values():
        if name:
            combos_to_show.append(name)
    model.show_combos(combos_to_show)


def _note_missing_scaled_combos(missing_names, combo_names, result):
    """NOTE the missing names, and list the combinations that have "SCALED" in their name."""
    look_alikes = []
    for name in combo_names:
        if "SCALED" in name.upper():
            look_alikes.append(name)
    text = (f"Combination(s) {', '.join(missing_names)} were not found. They are checked in step 6 "
            "(RS scaling).")
    if look_alikes:
        text = text + (f" Combinations with 'SCALED' in the name: {', '.join(look_alikes)}. If one of "
                       "them is meant, name it as in settings.py (or change the name in settings.py), "
                       "run, then Re-check.")
    result.add_message("NOTE", text)
