"""
step_01_mass_source.py - STEP 1: mass source and seismic weight W.

Used by: step_list.py.

What it does
    1. Reports the mass source: every load pattern and its multiplier, as set in ETABS.
       It adds NOTES against the code basis (NSCP 208.5.1.1 (verify) / UBC 1630.1.1):
         - dead load and superimposed dead load at 1.0
         - permanent equipment at 1.0
         - 25 % of floor live load in storage / warehouse occupancies
         - where a partition load is used in floor design, at least 0.48 kPa
         - roof live load is not included
       The multipliers are the ENGINEER'S JUDGMENT: this step never fails them.
    2. Warns if self mass may be counted twice (Self Mass ticked AND a DEAD pattern listed).
    3. W = sum of (story mass x g) for the stories in the seismic range.
       A blank or text mass cell is a WARN (that story is left out of W, so check it).

ETABS tables read
    "Mass Source Definition" (optional), "Mass Summary by Story"

`shared` keys read     seismic_stories, pattern_story_range (optional)
`shared` keys written  story_mass_ton, seismic_weight_W_kN, seismic_weight_by_pattern
"""

import settings
from etabs_tables import (find_name, get_value, is_dead_load, is_live_load, is_yes, read_table,
                          to_number, to_text, value_for_name)
from log_file import log
from step_result import StepResult

TITLE = "1 - Mass Source"
NEEDS = ["seismic_stories"]
WRITES = ["story_mass_ton", "seismic_weight_W_kN", "seismic_weight_by_pattern"]

MASS_SOURCE_TABLE = "Mass Source Definition"
MASS_SUMMARY_TABLE = "Mass Summary by Story"
PARTITION_LOAD_MINIMUM_KPA = 0.48       # NSCP 208.5.1.1 item 2 (verify) / UBC 1630.1.1 item 2 (10 psf)


def run(model, shared):
    """Report the mass source and compute W. Returns a StepResult."""
    result = StepResult(TITLE)
    _report_mass_source(model, result)
    _compute_seismic_weight(model, shared, result)
    if "seismic_weight_W_kN" in shared:
        _weight_of_each_pattern(shared, result)
    return result


def _weight_of_each_pattern(shared, result):
    """
    W of each seismic pattern, from its own story range (step 0). A drift pattern that stops
    lower than the design pattern (e.g. at Lower Roof) has a smaller W: ETABS uses that W for it.
    """
    shared["seismic_weight_by_pattern"] = {}
    for pattern_name, story_range in shared.get("pattern_story_range", {}).items():
        total_mass_ton = 0.0
        for story_name in story_range["stories"]:
            total_mass_ton = total_mass_ton + (value_for_name(shared["story_mass_ton"], story_name) or 0.0)
        weight_kN = total_mass_ton * settings.GRAVITY_G             # W = Σm g over this pattern's stories
        shared["seismic_weight_by_pattern"][pattern_name] = weight_kN
        if abs(weight_kN - shared["seismic_weight_W_kN"]) > 0.5:    # kN: a different range
            result.add_line(f"Seismic weight W of '{pattern_name}' ({story_range['base_story']} to "
                            f"{story_range['top_story']})", round(weight_kN, 1), "kN")


# ----------------------------------------------------------------------------- mass source report
def _report_mass_source(model, result):
    """Report the default mass source with code-basis notes. Only NOTE / WARN, never FAIL."""
    rows = read_table(model, MASS_SOURCE_TABLE, result, required=False)
    if not rows:
        result.add_message("NOTE", f"Export table '{MASS_SOURCE_TABLE}' to check the mass source.")
        return
    sources = _group_mass_sources(rows)
    default_name = _default_source_name(sources)
    if default_name == "":
        result.add_message("WARN", "No default mass source was found. Set one as default in ETABS "
                                   "(Define > Mass Source).")
        return

    source = sources[default_name]
    _report_source_flags(default_name, source["first_row"], result)
    _add_pattern_table(default_name, source["patterns"], result)
    _check_self_mass_double_count(source["first_row"], source["patterns"], result)
    _list_other_sources(sources, default_name, result)
    result.add_message("NOTE", f"Where a partition load is used in the floor design, at least "
                               f"{PARTITION_LOAD_MINIMUM_KPA} kPa of partition load must be in the mass "
                               "(NSCP 208.5.1.1 item 2 (verify) / UBC 1630.1.1 item 2).")
    result.add_message("NOTE", "Mass source multipliers are the engineer's judgment. The notes above "
                               "only state the code basis; nothing here is a failure.")


def _group_mass_sources(rows):
    """
    ETABS writes one row per load pattern. The Name (and the Yes/No flags) are only on the first
    row of each mass source in some exports, so blank names belong to the source above.
    Returns {source name: {"first_row": row, "patterns": [{"pattern": ..., "multiplier": ...}]}}.
    multiplier is None when the cell is blank or text.
    """
    sources = {}
    current_name = ""
    for row in rows:
        name = to_text(row.get("Name"))
        if name:
            current_name = name
        if current_name not in sources:
            sources[current_name] = {"first_row": row, "patterns": []}
        pattern = to_text(row.get("Load Pattern"))
        if pattern:
            multiplier = to_number(row.get("Multiplier"))
            sources[current_name]["patterns"].append({"pattern": pattern, "multiplier": multiplier})
    return sources


def _default_source_name(sources):
    """The source with Is Default = Yes (or the only one). '' if none."""
    for name, source in sources.items():
        if is_yes(source["first_row"].get("Is Default")):
            return name
    if len(sources) == 1:
        return list(sources.keys())[0]
    return ""


def _report_source_flags(default_name, first_row, result):
    """The Yes/No flags of the default mass source, as set in ETABS."""
    result.add_line("Default mass source", default_name)
    result.add_line("Source: element self mass", to_text(first_row.get("Source Self Mass?")))
    result.add_line("Source: additional mass", to_text(first_row.get("Source Added Mass?")))
    result.add_line("Source: load patterns", to_text(first_row.get("Source Load Patterns?")))


def _add_pattern_table(default_name, patterns, result):
    """One table row per load pattern, with a code-basis note where there is one."""
    table_rows = []
    for item in patterns:
        pattern = item["pattern"]
        multiplier = item["multiplier"]
        if multiplier is None:
            result.add_message("WARN", f"Mass source '{default_name}', pattern '{pattern}': the "
                                       f"'Multiplier' in '{MASS_SOURCE_TABLE}' is blank or not a number. "
                                       "Check it in ETABS (Define > Mass Source).")
            table_rows.append([pattern, "blank", ""])
            continue
        note = _code_basis_note(pattern, multiplier)
        table_rows.append([pattern, multiplier, note])
        if note:
            result.add_message("NOTE", f"{pattern} x {multiplier}: {note}")
    result.add_table(f"Mass source '{default_name}' (as set in ETABS)",
                     ["Load pattern", "Multiplier", "Code basis note"], table_rows)


def _code_basis_note(pattern, multiplier):
    """Short note comparing one pattern's multiplier with the code basis. '' if nothing to say."""
    name = pattern.upper()
    if "ROOF" in name:
        return "Code basis: roof live load is not included in W."
    if "MECH" in name or "EQUIP" in name:
        if multiplier != 1.0:
            return "Code basis: permanent equipment at 1.0 (engineer's judgment)."
        return ""
    if is_live_load(pattern):
        return "Code basis: only 25% of storage/warehouse live load is required (engineer's judgment)."
    if is_dead_load(pattern) or "SUPER" in name:
        if multiplier != 1.0:
            return "Code basis: dead and superimposed dead load at 1.0."
        return ""
    return ""


def _check_self_mass_double_count(first_row, patterns, result):
    """Self Mass ticked AND a DEAD pattern listed: self weight may be counted twice."""
    if not is_yes(first_row.get("Source Self Mass?")):
        return
    for item in patterns:
        name = item["pattern"].upper()
        if "DEAD" in name or "SELF" in name:
            result.add_message("WARN", f"'Element self mass' is ticked AND pattern '{item['pattern']}' is "
                                       f"listed. If '{item['pattern']}' has a self-weight multiplier, the self "
                                       "weight is counted twice. Untick self mass or set that pattern's "
                                       "self-weight multiplier to 0.")
            return


def _list_other_sources(sources, default_name, result):
    """NOTE the other (not default) mass sources, so the engineer checks which one is used."""
    other_names = []
    for name in sources:
        if name != default_name:
            other_names.append(name)
    if other_names:
        result.add_message("NOTE", f"Other mass sources in the model: {', '.join(other_names)}. Check that "
                                   "the modal case and the EQ patterns use the default one.")


# ----------------------------------------------------------------------------- seismic weight W
def _read_story_masses(model, result):
    """{story name: mass in ton or None} from "Mass Summary by Story" (lateral mass, UX column).
    None = the cell is blank or text."""
    rows = read_table(model, MASS_SUMMARY_TABLE, result)
    story_mass_ton = {}
    for row in rows:
        story = to_text(row.get("Story"))
        if story:
            story_mass_ton[story] = to_number(get_value(row, "UX", "Mass X"))
    return story_mass_ton


def _compute_seismic_weight(model, shared, result):
    """W = sum of the seismic stories' mass x g. A missing story = BLOCK, a blank cell = WARN."""
    story_masses = _read_story_masses(model, result)
    table_rows = []
    total_mass_ton = 0.0
    for story_name in shared["seismic_stories"]:
        if find_name(list(story_masses.keys()), story_name) is None:
            result.add_message("BLOCK", f"Story '{story_name}' is not in '{MASS_SUMMARY_TABLE}'. "
                                        "Re-run the analysis, then Re-check.")
            return
        mass_ton = value_for_name(story_masses, story_name)
        if mass_ton is None:
            result.add_message("WARN", f"Story '{story_name}': the mass ('UX') in '{MASS_SUMMARY_TABLE}' is "
                                       "blank or not a number, so it is LEFT OUT of W below. Check the "
                                       "mass of that story in ETABS, then Re-check.")
            table_rows.append([story_name, "blank", "left out"])
            continue
        weight_kN = mass_ton * settings.GRAVITY_G          # w = m g
        total_mass_ton = total_mass_ton + mass_ton
        table_rows.append([story_name, round(mass_ton, 3), round(weight_kN, 1)])
    _save_seismic_weight(story_masses, total_mass_ton, table_rows, shared, result)


def _save_seismic_weight(story_masses, total_mass_ton, table_rows, shared, result):
    """Write story_mass_ton and W in shared and show them."""
    story_mass_ton = {}
    for story, mass_ton in story_masses.items():
        if mass_ton is not None:
            story_mass_ton[story] = mass_ton                # only the stories with a number
    seismic_weight_W_kN = total_mass_ton * settings.GRAVITY_G   # W = Σm g   (NSCP 208.5.1.1 (verify))
    shared["story_mass_ton"] = story_mass_ton
    shared["seismic_weight_W_kN"] = seismic_weight_W_kN
    log(f"Seismic weight W = {total_mass_ton:.3f} ton x {settings.GRAVITY_G} = {seismic_weight_W_kN:.1f} kN")

    table_rows.append(["TOTAL", round(total_mass_ton, 3), round(seismic_weight_W_kN, 1)])
    result.add_table("Story masses and weights (seismic range)",
                     ["Story", "Mass (ton)", "Weight (kN)"], table_rows)
    result.add_line("Seismic mass", round(total_mass_ton, 3), "ton")
    result.add_line(f"Seismic weight W (g = {settings.GRAVITY_G} m/s²)", round(seismic_weight_W_kN, 1), "kN")
