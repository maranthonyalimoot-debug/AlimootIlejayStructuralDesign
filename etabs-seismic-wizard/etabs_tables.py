"""
etabs_tables.py - read ETABS tables and pick out the rows you need. Shared helpers for all steps.

Used by: every step file.
ETABS tables read: whatever a step asks for; read_combo_factors reads "Load Combination Definitions".
`shared` keys read: seismic_strength_combos() and eccentricity_label() read "patterns", "rs_cases",
"scaled_combos" and "eccentricity_steps". Nothing is written to shared here.

    from etabs_tables import read_table, select_rows, largest_abs

    rows    = read_table(model, "Story Drifts", result)                 # all rows (list of dicts)
    ex_rows = select_rows(rows, case="EX", story="L5", step_number=2)    # EX, story L5, +e only
    drift   = largest_abs(ex_rows, "Drift")                              # largest |Drift|, or None

read_table works the same for the live EtabsModel and the OfflineModel.
All name comparisons are NOT case sensitive ("specx" finds "SpecX").

Contents
    reading tables      TableMissing, read_table
    cells               to_number, to_text, is_yes, get_value
    names               same_name, find_name, name_in_list, value_for_name
    rows                rows_where, column_values, select_rows, largest_abs
    load combinations   read_combo_factors, is_dead_load, is_live_load, seismic_strength_combos
    piers               read_pier_sections
    story forces        section_cut_problems
    eccentricity        eccentricity_label
"""

import settings
from log_file import log

COMBO_TABLE = "Load Combination Definitions"


class TableMissing(Exception):
    """Raised when ETABS has no table with that name. The message says what to do."""


def read_table(model, table_name, result=None, required=True):
    """
    Read an ETABS table by its name (also tries the other names in settings.TABLE_ALIASES).
    result   : the step's StepResult. The table name is recorded in it for the raw-table export.
    required : True  -> raise TableMissing if it is not found
               False -> return [] if it is not found
    """
    names_to_try = [table_name] + settings.TABLE_ALIASES.get(table_name, [])
    for name in names_to_try:
        rows = model.read_raw(name)
        if rows is not None:
            log(f"Read table '{name}': {len(rows)} rows")
            if result is not None:
                result.used_table(name)
            return rows

    log(f"Table not found: '{table_name}'")
    if required:
        raise TableMissing(
            f"ETABS table '{table_name}' was not found. Check that the model is analysed "
            f"(and, offline, that this table is in the exported Excel file), then press Re-check.")
    return []


def to_number(value, default=None):
    """Turn a table cell into a float. Blank or text cells give `default`."""
    if value is None:
        return default
    if isinstance(value, (int, float)):
        return float(value)
    text = str(value).strip().replace(",", "")
    if text == "":
        return default
    try:
        return float(text)
    except ValueError:
        return default


def to_text(value):
    """Turn a table cell into clean text ('' for blank)."""
    if value is None:
        return ""
    return str(value).strip()


def same_name(name_a, name_b):
    """Compare two ETABS names without caring about upper/lower case or spaces at the ends."""
    return to_text(name_a).lower() == to_text(name_b).lower()


def rows_where(rows, column, value):
    """All rows where `column` equals `value` (not case sensitive for text)."""
    matching = []
    for row in rows:
        cell = row.get(column)
        if isinstance(value, str):
            if same_name(cell, value):
                matching.append(row)
        elif to_number(cell) == to_number(value):
            matching.append(row)
    return matching


def column_values(rows, column):
    """List of the values in one column, in table order."""
    values = []
    for row in rows:
        values.append(row.get(column))
    return values


def is_yes(value):
    """ETABS writes 'Yes' / 'No'. True for 'Yes'."""
    return to_text(value).lower() in ("yes", "true", "1")


def get_value(row, *possible_columns, default=None):
    """
    Value of the first column that exists in this row. Use it when the column name is not
    the same in every ETABS version, e.g. get_value(row, "Ecc Ratio", "Eccentricity Ratio").
    """
    for column in possible_columns:
        if column in row and row[column] not in (None, ""):
            return row[column]
    return default


# ============================================================================= names
def find_name(names, wanted):
    """
    The name in `names` that matches `wanted` (not case sensitive), written as in `names`.
    None if it is not there.
        find_name(["EQX", "EQY"], "eqx")  -> "EQX"
        find_name(["EQX", "EQY"], "EX")   -> None
    """
    for name in names:
        if same_name(name, wanted):
            return name
    return None


def name_in_list(name, names):
    """
    True if `name` is in `names` (not case sensitive).
        name_in_list("specx", ["SpecX", "SpecY"])  -> True
    """
    return find_name(names, name) is not None


def value_for_name(dictionary, wanted, default=None):
    """
    dictionary[key] for the key that matches `wanted` (not case sensitive), else `default`.
        value_for_name({"SpecX": 1.2}, "SPECX")        -> 1.2
        value_for_name({"SpecX": 1.2}, "SpecY", 0.0)   -> 0.0
    """
    key = find_name(list(dictionary.keys()), wanted)
    if key is None:
        return default
    return dictionary[key]


# ============================================================================= rows
def _matches_text(row, column, wanted):
    """True if wanted is None (no filter) or the cell in `column` has the same name."""
    if wanted is None:
        return True
    return same_name(row.get(column), wanted)


def _matches_step_number(row, step_number):
    """True if step_number is None (any row) or the row's Step Number equals it.
    A row with a blank Step Number does NOT match a given step_number."""
    if step_number is None:
        return True
    return to_number(row.get("Step Number")) == float(step_number)


def select_rows(rows, case=None, story=None, step_number=None, direction=None, location=None,
                step_type=None):
    """
    Rows that match ALL the filters given. A filter left as None is not applied.
        case        -> column "Output Case"      e.g. "EX", "SpecX", "_SCALED_SPECX"
        story       -> column "Story"
        step_number -> column "Step Number"      1 = no e, 2 = +e, 3 = -e (see eccentricity_label)
                       None = any row. A number only matches rows that HAVE that number.
        direction   -> column "Direction"        "X" or "Y" (Story Drifts, displacements)
        location    -> column "Location"         "Top" or "Bottom" (Story Forces)
        step_type   -> column "Step Type"        "Step By Step", "Max", "Min"
    Example:
        select_rows(rows, case="EX", story="L5", step_number=2, location="Bottom")
    """
    selected = []
    for row in rows:
        if not _matches_text(row, "Output Case", case):
            continue
        if not _matches_text(row, "Story", story):
            continue
        if not _matches_step_number(row, step_number):
            continue
        if not _matches_text(row, "Direction", direction):
            continue
        if not _matches_text(row, "Location", location):
            continue
        if not _matches_text(row, "Step Type", step_type):
            continue
        selected.append(row)
    return selected


def largest_abs(rows, column):
    """
    Largest |value| in `column` over `rows`. Blank or text cells are skipped.
    None if no row has a number there (so you can say "missing" instead of using 0.0).
        largest_abs([{"VX": -120.0}, {"VX": 80.0}], "VX")  -> 120.0
    """
    largest = None
    for row in rows:
        value = to_number(row.get(column))
        if value is None:
            continue
        if largest is None or abs(value) > largest:
            largest = abs(value)
    return largest


# ============================================================================= load combinations
def read_combo_factors(model, result=None):
    """
    Read "Load Combination Definitions" and return {combo name: {load/case name: factor}}.
    Returns None if the table is not in the model / export (it is optional).

    ETABS v23 writes one row per load in a combination. The combination "Name" is often only
    on the FIRST row of each combination and blank on the next rows, so the last Name seen is
    carried forward. A load that appears twice in one combination has its factors added.
    Example rows -> result:
        Name "U2",  Load Name "DEAD", SF 1.2
        Name "",    Load Name "EX",   SF 1.0      -> {"U2": {"DEAD": 1.2, "EX": 1.0}}
    """
    rows = read_table(model, COMBO_TABLE, result, required=False)
    if not rows:
        return None
    factors = {}
    current_name = ""
    for row in rows:
        name = to_text(row.get("Name"))
        if name != "":
            current_name = name
        load_name = to_text(row.get("Load Name"))
        if current_name == "" or load_name == "":
            continue
        factor = to_number(row.get("SF"), default=0.0)
        loads = factors.setdefault(current_name, {})
        loads[load_name] = loads.get(load_name, 0.0) + factor
    log(f"Load combinations read: {len(factors)}")
    return factors


def _name_matches_keywords(name, words, starts):
    """True if the name (upper case) contains one of `words` or starts with one of `starts`."""
    upper = to_text(name).upper()
    for word in words:
        if word in upper:
            return True
    for start in starts:
        if upper.startswith(start):
            return True
    return False


def is_dead_load(name):
    """
    True for dead-type load patterns, using settings.DEAD_LOAD_WORDS / DEAD_LOAD_STARTS.
        is_dead_load("SDL")   -> True        is_dead_load("LIVE") -> False
    """
    return _name_matches_keywords(name, settings.DEAD_LOAD_WORDS, settings.DEAD_LOAD_STARTS)


def is_live_load(name):
    """
    True for live-type load patterns, using settings.LIVE_LOAD_WORDS / LIVE_LOAD_STARTS.
        is_live_load("LL_ROOF") -> True
    """
    return _name_matches_keywords(name, settings.LIVE_LOAD_WORDS, settings.LIVE_LOAD_STARTS)


def _design_seismic_names(shared):
    """Names that mean 'earthquake load (design level)': design patterns, RS cases and the
    scaled DESIGN RS combinations. Blank names are left out."""
    candidates = []
    for direction in ("x", "y"):
        candidates.append(shared.get("patterns", {}).get("design_" + direction, ""))
        candidates.append(shared.get("rs_cases", {}).get(direction, ""))
        candidates.append(shared.get("scaled_combos", {}).get("design_" + direction, ""))
    names = []
    for name in candidates:
        if name:
            names.append(name)
    return names


def _has_seismic_and_dead(loads, seismic_names):
    """
    True if a combination's loads include a seismic name at STRENGTH level AND a dead-type load.
    loads = {load name: factor}. Strength level means |factor on E| >= 1.0 (NSCP 203.3).
    ASD combinations (E / 1.4 = 0.714, NSCP 203.4) are therefore not counted.
    """
    smallest_strength_factor = 1.0 - settings.COMBO_FACTOR_TOLERANCE
    has_seismic = False
    has_dead = False
    for load_name in loads:
        factor = to_number(loads[load_name], default=0.0)
        if name_in_list(load_name, seismic_names) and abs(factor) >= smallest_strength_factor:
            has_seismic = True
        if is_dead_load(load_name):
            has_dead = True
    return has_seismic and has_dead


def seismic_strength_combos(combo_factors, shared):
    """
    Names of the combinations that are SEISMIC STRENGTH combinations: they contain a design
    seismic pattern, an RS case or a scaled design RS combination, AND a dead-type load.
    The 4 scaled RS combinations themselves are left out (they define E, they are not U = ...).
    Used by step 10 (wall cracking) and step 11 (load combinations), so both use the same list.
    combo_factors: from read_combo_factors(). None or {} gives [].
    """
    if not combo_factors:
        return []
    seismic_names = _design_seismic_names(shared)
    scaled_names = list(shared.get("scaled_combos", {}).values())
    combos = []
    for combo, loads in combo_factors.items():
        if name_in_list(combo, scaled_names):
            continue
        if _has_seismic_and_dead(loads, seismic_names):
            combos.append(combo)
    return combos


# ============================================================================= piers
def read_pier_sections(rows):
    """
    Wall sizes from the "Pier Section Properties" rows.
    Returns {(pier, story): {"length_m": l_w, "thickness_m": t_w}} using the BOTTOM of the pier
    ("Width Bot", "Thick Bot"; other spellings are tried). Rows without both numbers are skipped.
    The key order (pier, story) is the same as shared["cracked_piers"].
    Example: {("P1", "L3"): {"length_m": 4.0, "thickness_m": 0.25}}
    """
    sections = {}
    for row in rows:
        length_m = to_number(get_value(row, "Width Bot", "Width Bottom", "Length Bot"))
        thickness_m = to_number(get_value(row, "Thick Bot", "Thickness Bot", "Thick Bottom"))
        if not length_m or not thickness_m:
            continue
        key = (to_text(row.get("Pier")), to_text(row.get("Story")))
        sections[key] = {"length_m": length_m, "thickness_m": thickness_m}
    return sections


# ============================================================================= story forces sanity check
def _story_value(story_forces_rows, pattern, story, column, step_number):
    """|value| of `column` at Location "Bottom" of one story, or None if missing."""
    rows = select_rows(story_forces_rows, case=pattern, story=story, step_number=step_number,
                       location="Bottom")
    return largest_abs(rows, column)


def _is_bad_cut(V_kN, V_above_kN, P_kN):
    """One rule: shear drops going down, or a lateral case shows a big axial force."""
    if V_kN is None:
        return False
    if V_above_kN is not None and V_kN < V_above_kN * (1.0 - settings.SECTION_CUT_SHEAR_DROP):
        return True
    return P_kN is not None and P_kN > settings.SECTION_CUT_AXIAL_LIMIT * V_kN


def section_cut_problems(story_forces_rows, pattern, stories, direction, step_number=1):
    """
    Stories where the "Story Forces" of a LATERAL load pattern look wrong (possible bad section
    cut / story definition). One rule for every step, at Location "Bottom":
        |V| smaller than the story above by more than settings.SECTION_CUT_SHEAR_DROP, or
        |P| > settings.SECTION_CUT_AXIAL_LIMIT x |V|  (a lateral case should give almost no P).
    stories   : story names, TOP FIRST (e.g. shared["seismic_stories"])
    direction : "x" or "y" (uses column VX or VY)
    Returns a list of story names (empty = nothing suspicious).
    """
    shear_column = "V" + direction.upper()
    problems = []
    V_above_kN = None
    for story in stories:
        V_kN = _story_value(story_forces_rows, pattern, story, shear_column, step_number)
        P_kN = _story_value(story_forces_rows, pattern, story, "P", step_number)
        if _is_bad_cut(V_kN, V_above_kN, P_kN):
            problems.append(story)
        if V_kN is not None:
            V_above_kN = V_kN
    return problems


# ============================================================================= eccentricity
DEFAULT_ECCENTRICITY_LABELS = {1: "no e", 2: "+e", 3: "-e"}


def eccentricity_label(shared, pattern, step_number):
    """
    Text for one Step Number of an auto-seismic pattern, from shared["eccentricity_steps"]
    (written by step 0). Falls back to 1 "no e", 2 "+e", 3 "-e", then to "step N".
        eccentricity_label(shared, "EX", 2)  -> "+e"
    """
    all_steps = shared.get("eccentricity_steps", {})
    steps = value_for_name(all_steps, pattern, DEFAULT_ECCENTRICITY_LABELS)
    number = int(to_number(step_number, default=0))
    if number in steps:
        return steps[number]
    return f"step {number}"
