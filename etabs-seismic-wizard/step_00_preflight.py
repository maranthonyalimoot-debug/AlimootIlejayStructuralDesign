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
          "eccentricity_steps", "load_options", "pattern_story_range"]

STORY_TABLE = "Story Definitions"
AUTO_SEISMIC_TABLE = "Load Pattern Definitions - Auto Seismic - UBC 97"
LOAD_PATTERNS_TABLE = "Load Pattern Definitions"
BASE_REACTIONS_TABLE = "Base Reactions"
RS_CASE_TABLE = "Load Case Definitions - Response Spectrum"
NONE_CHOICE = "(none)"              # what the "Choose loads..." window shows for "nothing"

# The items you can pick in the "Choose loads..." window (window.py shows one drop-down each).
# options = which list from shared["load_options"] fills the drop-down.
LOAD_CHOICES = [
    {"key": "pattern_design_x", "label": "Seismic pattern - design X", "options": "patterns"},
    {"key": "pattern_design_y", "label": "Seismic pattern - design Y", "options": "patterns"},
    {"key": "pattern_drift_x", "label": "Seismic pattern - drift X", "options": "patterns"},
    {"key": "pattern_drift_y", "label": "Seismic pattern - drift Y", "options": "patterns"},
    {"key": "rs_x", "label": "Response spectrum case X", "options": "rs_cases"},
    {"key": "rs_y", "label": "Response spectrum case Y", "options": "rs_cases"},
    {"key": "combo_design_x", "label": "Scaled RS combination - design X", "options": "combos"},
    {"key": "combo_design_y", "label": "Scaled RS combination - design Y", "options": "combos"},
    {"key": "combo_drift_x", "label": "Scaled RS combination - drift X", "options": "combos"},
    {"key": "combo_drift_y", "label": "Scaled RS combination - drift Y", "options": "combos"},
]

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
    shared["load_options"] = {"patterns": [], "rs_cases": [], "combos": []}   # for "Choose loads..."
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


def _story_range_of(shared, pattern_name):
    """
    The story range of one auto-seismic pattern, as set in ETABS (Top Story / Bottom Story):
    {"top_story", "base_story", "stories" (top first, base not included), "hn_m"}.
    None if the Top / Bottom Story is not in "Story Definitions".
    """
    stories = shared["stories_top_down"]
    parent_row = shared["auto_seismic"][pattern_name]["parent"]
    top_index = _find_story_index(stories, to_text(parent_row.get("Top Story")))
    bottom_index = _find_story_index(stories, to_text(parent_row.get("Bottom Story")))
    if top_index is None or bottom_index is None or top_index >= bottom_index:
        return None
    story_names = []
    for story in stories[top_index:bottom_index]:
        story_names.append(story["name"])
    # hn = height from the seismic base (Bottom Story) up to the Top Story, m
    hn_m = stories[top_index]["elevation_m"] - stories[bottom_index]["elevation_m"]
    return {"top_story": stories[top_index]["name"], "base_story": stories[bottom_index]["name"],
            "stories": story_names, "hn_m": round(hn_m, 6)}


def _read_story_range(shared, result):
    """
    The story range of every seismic pattern. The design X range is the building's seismic
    range (seismic_stories, base_story, hn_m). Other patterns may have their own range, e.g. a
    drift pattern from Ground to Lower Roof while the design pattern goes to Upper Roof:
    each pattern is then checked with its own range (steps 1, 4 and 7).
    """
    design_x = shared["patterns"]["design_x"]
    design_range = _story_range_of(shared, design_x)
    if design_range is None:
        parent_row = shared["auto_seismic"][design_x]["parent"]
        result.add_message("BLOCK", f"Pattern '{design_x}': Top Story '{to_text(parent_row.get('Top Story'))}' / "
                                    f"Bottom Story '{to_text(parent_row.get('Bottom Story'))}' were not found "
                                    f"in '{STORY_TABLE}'. Check the auto-seismic pattern in ETABS, then Re-check.")
        return False
    shared["seismic_stories"] = design_range["stories"]
    shared["base_story"] = design_range["base_story"]
    shared["hn_m"] = design_range["hn_m"]
    result.add_line("Top Story (as set in ETABS)", design_range["top_story"])
    result.add_line("Bottom Story / seismic base (as set in ETABS)", design_range["base_story"])
    result.add_line("Height hn", round(design_range["hn_m"], 3), "m")
    result.add_line("Number of stories in the seismic range", len(design_range["stories"]))

    shared["pattern_story_range"] = {}
    table_rows = []
    for key, pattern_name in shared["patterns"].items():
        if pattern_name == "":
            continue
        story_range = _story_range_of(shared, pattern_name)
        if story_range is None:
            result.add_message("WARN", f"Pattern '{pattern_name}': its Top / Bottom Story was not found in "
                                       f"'{STORY_TABLE}', so the range of '{design_x}' is used for it.")
            story_range = design_range
        shared["pattern_story_range"][pattern_name] = story_range
        table_rows.append([PATTERNS_WANTED[key]["label"], pattern_name, story_range["top_story"],
                           story_range["base_story"], len(story_range["stories"]),
                           round(story_range["hn_m"], 3)])
    result.add_table("Story range of each seismic pattern (as set in ETABS)",
                     ["Item", "Pattern", "Top Story", "Bottom Story", "Stories", "hn (m)"], table_rows)
    _compare_story_ranges(shared, result)
    return True


def _same_range(range_a, range_b):
    return (same_name(range_a["top_story"], range_b["top_story"])
            and same_name(range_a["base_story"], range_b["base_story"]))


def _compare_story_ranges(shared, result):
    """
    Design X and design Y with different ranges = WARN (usually a slip).
    A drift pattern with its own range = NOTE only (allowed; it is checked with its own range).
    """
    patterns = shared["patterns"]
    ranges = shared["pattern_story_range"]
    design_x_range = ranges[patterns["design_x"]]
    if not _same_range(ranges[patterns["design_y"]], design_x_range):
        result.add_message("WARN", f"Pattern '{patterns['design_y']}' has a different Top/Bottom Story from "
                                   f"'{patterns['design_x']}'. Each is checked with its own range. Make both "
                                   "the same in ETABS if that was not intended.")
    for key in ("drift_x", "drift_y"):
        drift_pattern = patterns.get(key, "")
        if drift_pattern and not _same_range(ranges[drift_pattern], design_x_range):
            drift_range = ranges[drift_pattern]
            result.add_message("NOTE", f"Drift pattern '{drift_pattern}' covers {drift_range['base_story']} to "
                                       f"{drift_range['top_story']} (hn = {drift_range['hn_m']:.2f} m). Its W, "
                                       "hn and drift check use this range.")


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
    Find the design and drift seismic patterns for X and Y. Your choice in "Choose loads..." is
    used first; otherwise the wizard guesses from what is defined in ETABS: every UBC 97
    auto-seismic pattern, its direction (X Dir? / Y Dir? flags) and its load type ("Seismic" =
    design, "Seismic (Drift)" = drift). BLOCK if no design pattern is found for X or Y.
    """
    rows = read_table(model, AUTO_SEISMIC_TABLE, result)
    groups = _group_auto_seismic_rows(rows)
    pattern_types = _read_pattern_types(model, result)
    shared["load_options"]["patterns"] = list(groups.keys())
    patterns = {}
    for key, wanted in PATTERNS_WANTED.items():
        guess = _guess_pattern(groups, pattern_types, wanted, result)
        patterns[key] = _choose(shared, "pattern_" + key, list(groups.keys()), guess,
                                wanted["label"], found_rows, result)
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


def _guess_pattern(groups, pattern_types, wanted, result):
    """
    The wizard's guess for one direction and type: {"name", "how"} (name "" if none).
    If ETABS has several, the name in settings.py decides, else the first one (with a NOTE).
    """
    candidates = _pattern_candidates(groups, pattern_types, wanted)
    if not candidates:
        return {"name": "", "how": "not found"}
    if len(candidates) == 1:
        return {"name": candidates[0], "how": _how_type_was_found(candidates[0], pattern_types)}
    chosen = find_name(candidates, wanted["settings_name"])
    if chosen is not None:
        return {"name": chosen, "how": "several found; settings.py name used"}
    result.add_message("NOTE", f"Several patterns could be {wanted['label']}: {', '.join(candidates)}. "
                               f"'{candidates[0]}' was used. Press 'Choose loads...' to pick another.")
    return {"name": candidates[0], "how": "several found; first one used"}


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
                                "Pick them with 'Choose loads...', or define the missing one in ETABS, "
                                "run, then Re-check.")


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
    """Find the RS cases for X and Y (your choice first, else a guess). Missing = NOTE only:
    step 6 decides if they are needed (dynamic analysis)."""
    candidates = _rs_case_candidates(model, result, base_reaction_rows)
    shared["load_options"]["rs_cases"] = candidates
    rs_cases = {}
    for direction, settings_name in (("x", settings.RS_CASE_X), ("y", settings.RS_CASE_Y)):
        guess = _guess_rs_case(candidates, direction, settings_name, base_reaction_rows)
        rs_cases[direction] = _choose(shared, "rs_" + direction, candidates, guess,
                                      f"RS case {direction.upper()}", found_rows, result)
    shared["rs_cases"] = rs_cases
    if rs_cases["x"] == "" or rs_cases["y"] == "":
        result.add_message("NOTE", "A response spectrum case for X or Y was not found. It is only needed "
                                   "when dynamic analysis is required (step 5 decides, step 6 checks). "
                                   "Pick it with 'Choose loads...'.")


def _guess_rs_case(candidates, direction, settings_name, base_reaction_rows):
    """The wizard's guess: the settings.py name, else the RS case that pushes in this direction."""
    real_name = find_name(candidates, settings_name)
    if real_name is not None:
        return {"name": real_name, "how": "settings.py name"}
    for name in candidates:
        if _main_direction_of_case(base_reaction_rows, name) == direction:
            return {"name": name, "how": "detected: largest base shear direction"}
    return {"name": "", "how": "not found"}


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
    """Find the 4 scaled RS combos (your choice first, else a guess). Missing ones are only a
    NOTE here; step 6 checks them."""
    combo_names = _all_combo_names(model, base_reaction_rows)
    shared["load_options"]["combos"] = combo_names
    scaled_combos = {}
    for key, wanted_name in SCALED_COMBOS_WANTED.items():
        guess = _guess_scaled_combo(combo_names, key, wanted_name)
        scaled_combos[key] = _choose(shared, "combo_" + key, combo_names, guess,
                                     f"Scaled RS combo ({key})", found_rows, result)
    shared["scaled_combos"] = scaled_combos

    combos_to_show = []
    for name in scaled_combos.values():
        if name:
            combos_to_show.append(name)
    model.show_combos(combos_to_show)


def _guess_scaled_combo(combo_names, key, wanted_name):
    """
    The wizard's guess for one scaled RS combination, e.g. key "drift_x":
    the settings.py name if it exists, else a combination with SCALED in the name, the word
    DRIFT only for the drift ones, and the direction letter (X or Y) in the rest of the name
    (so "_SCALED_SPECXY" is a guess for both design X and design Y).
    """
    real_name = find_name(combo_names, wanted_name)
    if real_name is not None:
        return {"name": real_name, "how": "settings.py name"}
    wants_drift = key.startswith("drift")
    direction_letter = key[-1].upper()                     # "x" -> "X"
    for name in combo_names:
        upper_name = name.upper()
        if "SCALED" not in upper_name or ("DRIFT" in upper_name) != wants_drift:
            continue
        rest_of_name = upper_name.replace("SCALED", "").replace("DRIFT", "")
        if direction_letter in rest_of_name:
            return {"name": name, "how": "guessed from the name - check it"}
    return {"name": "", "how": "not found"}


# ----------------------------------------------------------------------------- your choices ("Choose loads...")
def _user_choice(shared, choice_key):
    """
    What you picked in the "Choose loads..." window for this item:
    None = nothing picked (use the guess), "" = you picked "(none)", else the name.
    """
    load_selection = shared["user_inputs"].get("load_selection") or {}
    choice = load_selection.get(choice_key)
    if choice is None:
        return None
    if choice == NONE_CHOICE:
        return ""
    return choice


def _choose(shared, choice_key, options, guess, label, found_rows, result):
    """
    Your choice if you made one (and it still exists in the model), else the wizard's guess.
    Adds a row to the "What the wizard found" table. Returns the ETABS name, or "".
    """
    choice = _user_choice(shared, choice_key)
    if choice == "":
        found_rows.append([label, "(none)", "selected by you"])
        return ""
    if choice is not None:
        real_name = find_name(options, choice)
        if real_name is not None:
            found_rows.append([label, real_name, "selected by you"])
            return real_name
        result.add_message("WARN", f"Your choice '{choice}' for {label} is not in the model any more, "
                                   "so the wizard's guess is used. Press 'Choose loads...' to pick again.")
    if guess["name"] == "":
        found_rows.append([label, "(none)", "not found - press 'Choose loads...'"])
    else:
        found_rows.append([label, guess["name"], guess["how"]])
    return guess["name"]
