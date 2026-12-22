# How to add a step

A step is **one Python file**. Every step file has the same layout, in this order:

```python
"""docstring: what it checks (with the code clause), Used by, ETABS tables read, shared keys"""

TITLE = "12 - My New Check"          # shown in the window and the reports
NEEDS = ["patterns", "seismic_stories"]   # shared keys this step READS (from earlier steps)
WRITES = ["my_new_value"]                 # shared keys this step WRITES (for later steps)


def run(model, shared):              # run() comes FIRST, the helpers below it
    ...
    return result

# ----------------------------------------------------------------------------- helpers
def _my_helper(...):
    ...
```

The window, the Excel export, the PDF export and `--batch` all pick the new step up
automatically once it is in `step_list.STEPS`. You never touch `window.py`.

---

## Step 1 – Copy an existing step file

Pick the step that is most like yours (for example `step_02_modal.py`) and copy it:

```
step_12_story_shear_check.py
```

Keep the `step_NN_` prefix so the files stay in order in the folder.

## Step 2 – Write the docstring, NEEDS and WRITES first

At the top of the file say, in plain words:

- what the step checks, with the code clause,
- `Used by: step_list.py`,
- which ETABS tables it reads,
- which `shared` keys it **reads** and **writes**.

Then fill in the two lists:

- `NEEDS` – the `shared` keys the step cannot work without. **You do not check them yourself:**
  `wizard_runner.run_step` checks them before `run()` is called. If one is missing, the step shows
  BLOCK "Run step N first: missing ...". Optional keys (written only sometimes, such as
  `"redundancy_rho_x"`) are read with `shared.get(...)` and are **not** put in `NEEDS`.
- `WRITES` – every key your step puts in `shared`. The runner removes these keys just before the
  step runs (so an old value can never be used by mistake). Write **only** these keys.

Add the keys you write to the list in the docstring of `step_list.py`, so the next person knows
they exist.

## Step 3 – Write `run(model, shared)`

Rules (the same for every step):

1. Read tables only with `read_table(model, "Table Name", result)`. Passing `result` records the
   table name, so "Export ETABS tables used" includes it. If a needed table is missing,
   `read_table` raises `TableMissing`; the runner turns that into a BLOCK with a clear message,
   so you do not need a try/except.
2. For a table that is nice to have but not needed, use `required=False` and add a NOTE telling the
   engineer which table to export: `"Export table 'Story Forces' to run this check."`
3. Pick rows with the shared helpers in `etabs_tables.py`, not with your own loops:
   `select_rows(rows, case=..., story=..., step_number=..., location=...)`,
   `largest_abs(rows, "VX")`, `find_name`, `name_in_list`, `value_for_name`,
   `read_combo_factors`, `section_cut_problems`, `eccentricity_label`.
4. **Names are not case sensitive.** ETABS may write "specx" or "SpecX". Compare names with
   `same_name(a, b)` and look them up with `find_name` / `value_for_name`, never with `==` or
   `dictionary[name]`.
5. Only use the **seismic stories** (`shared["seismic_stories"]`, top first) for seismic checks.
   They are the stories from the Top Story down to (not including) the Bottom Story of the
   auto-seismic pattern, reported as set in ETABS.
6. Read numbers with `to_number(cell, default=None)` and, when a number is missing, give a WARN or
   BLOCK that names the story, table and column. Never use a silent 0.0.
7. Put every formula on its own line with the equation and clause in a comment, e.g.
   `V = Cv * I * W / (R * T)   # NSCP Eq. 208-8 (UBC Eq. 30-4)`. Put code formulas in `nscp2015.py`.
8. Fill the `StepResult` with `add_line`, `add_message` and `add_table`. The status becomes the worst
   status you add, by itself.
9. Use `log("...")` for numbers you may want to trace later. They go to `log/wizard_log.txt`
   (not to the terminal).
10. **Never change the ETABS model.** The tool only reads.
11. Keep functions short (about 30 lines), one job each.

Which status to use:

| Status | Use it when |
|--------|-------------|
| PASS   | the check is satisfied |
| NOTE   | information, or the engineer's judgment (nothing wrong) |
| WARN   | something to look at; the engineer can continue |
| FAIL   | a code check is not met; shown red, but the engineer can continue |
| BLOCK  | later steps would be meaningless until the model is fixed |

## Step 4 – Add it to `step_list.py`

```python
import step_12_story_shear_check      # at the top, with the other imports

STEPS = [
    step_00_preflight,
    ...
    step_11_load_combinations,
    step_12_story_shear_check,          # <- new
]
```

## Step 5 – Try it without ETABS

```
py main.py --offline my_exported_tables.xlsx --batch
```

You will see one line per step with its status. If your step crashes, the wizard does not stop:
the step shows **BLOCK** with "Unexpected error in step 12 ..." and the full Python traceback is in
`log/wizard_log.txt`. Read it from the bottom up: the last lines show the file and line number.

## Step 6 – Add a test with made-up numbers

Make `tests/test_step_12.py`. Use small numbers you can check by hand (never real project numbers).
Use the one fake ETABS model of all tests, `tests/fake_model.py`:

```python
from fake_model import FakeModel

model = FakeModel({"Story Forces": [{"Story": "L2", "Output Case": "EX", ...}]})
```

---

## Full example: `step_12_story_shear_check.py`

This made-up check warns when the story shear of the X seismic pattern gets **smaller** going down
the building (usually a sign of a bad section cut).

```python
"""
step_12_story_shear_check.py - STEP 12: story shear should not decrease going down.

Used by: step_list.py.

What it does
    For the X seismic pattern (no eccentricity, step 1), lists the shear VX at the bottom of each
    seismic story and WARNs where the shear is smaller than the story above
    (etabs_tables.section_cut_problems).

ETABS tables read
    "Story Forces" (optional: NOTE if it is not exported)

`shared` keys read
    "patterns"          (step 0) real ETABS name of the X seismic pattern
    "seismic_stories"   (step 0) story names in the seismic range, top first
`shared` keys written
    "story_shear_problems"   list of story names with a possible bad section cut
"""

from etabs_tables import largest_abs, read_table, section_cut_problems, select_rows
from log_file import log
from step_result import StepResult

TITLE = "12 - Story Shear Check"
NEEDS = ["patterns", "seismic_stories"]
WRITES = ["story_shear_problems"]

STORY_FORCES_TABLE = "Story Forces"


def run(model, shared):
    """Returns a StepResult."""
    result = StepResult(TITLE)
    pattern_x = shared["patterns"]["design_x"]          # e.g. "EX"
    stories = shared["seismic_stories"]

    rows = read_table(model, STORY_FORCES_TABLE, result, required=False)
    if not rows:
        result.add_message("NOTE", f"Export table '{STORY_FORCES_TABLE}' to run this check.")
        return result

    problems = section_cut_problems(rows, pattern_x, stories, "x")
    shared["story_shear_problems"] = problems
    _report_problems(problems, pattern_x, result)
    _add_shear_table(rows, pattern_x, stories, result)
    return result


# ----------------------------------------------------------------------------- helpers
def _report_problems(problems, pattern_name, result):
    """One WARN per story with a possible bad section cut."""
    for story in problems:
        result.add_message("WARN", f"Story shear of '{pattern_name}' at {story} looks wrong (smaller "
                                   f"than the story above, or axial force in a lateral case). Check "
                                   f"the section cut and diaphragm assignment at {story}.")
    status = "PASS" if not problems else "WARN"
    result.add_line("Stories with decreasing shear", len(problems), "", "0", status)


def _add_shear_table(rows, pattern_name, stories, result):
    """Table: story, VX at the bottom of the story (no e)."""
    table_rows = []
    for story in stories:
        story_rows = select_rows(rows, case=pattern_name, story=story, step_number=1,
                                 location="Bottom")
        shear_kN = largest_abs(story_rows, "VX")          # None if the story has no row
        log(f"Step 12: {story} VX = {shear_kN} kN")
        table_rows.append([story, shear_kN])
    result.add_table("Story shear VX (bottom of story, no e)", ["Story", "VX (kN)"], table_rows)
```

That is all. Run `py main.py --offline ... --batch` and the new step appears last in the list,
in the Excel workbook (its own sheet) and in the PDF (its own section).
