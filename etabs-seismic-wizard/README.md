# ETABS Helper for NSCP 2015 – Seismic (step-by-step wizard)

A small program that reads your **analysed ETABS model** and walks you through the NSCP 2015
(UBC-97 basis) seismic checks **one step at a time**. Each step shows its result and a status:

| Status | Meaning |
|--------|---------|
| ✓ PASS  | check satisfied |
| i NOTE  | information / engineer's judgment, nothing wrong |
| ! WARN  | look at it, you can continue |
| ✗ FAIL  | code check not met (red in the report), you can continue |
| ■ BLOCK | fix the model in ETABS, re-run the analysis, then press **Re-check from here** |

**The program never changes your ETABS model.** It only reads tables and tells you the values you
need (required eccentricity, RS scale factor, and so on). You make the changes yourself.

At any time you can export an **Excel** workbook, a **PDF** report, and the **raw ETABS tables** the
steps used.

---

## 1. Install (once)

You need Python 3.10 or newer.

1. Download Python from python.org and run the installer. On the first screen tick
   **"Add python.exe to PATH"**, then press Install.
2. Open a command prompt **in this folder**: in Windows Explorer, open the folder, click in the
   address bar at the top, type `cmd` and press Enter.
3. Install the libraries the program needs:

```
py -m pip install -r requirements.txt
```

(`py` is the Python launcher for Windows. On other systems use `python3` instead of `py`.)

## 2. Run it with ETABS (live)

1. Open ETABS v23 with your model and **run the analysis**.
2. In this folder:

```
py main.py
```

3. Press **Inputs...** to check the wall cracking stress, Ct units, seismic zone, structural system
   and (optional) ground floor area.
4. Press **Run this step** for step 0, then **Next ▶** for each next step.
5. If a step is **BLOCK**: fix the model in ETABS, re-run the analysis, select the step and press
   **Re-check from here**.

The program switches ETABS to kN-m while it reads, and puts your own units back when you close it.

**If the program cannot attach to ETABS:** close ETABS, then run `RegisterETABS.exe` from the ETABS
program folder (for example `C:\Program Files\Computers and Structures\ETABS 23`) with a right-click
> **Run as administrator**, per CSI API documentation (verify). Open ETABS and your model again and
start the program.

## 3. Run it without ETABS (offline)

Useful at home, without a licence, or to debug a step.

**Export the tables from ETABS first:**
`File > Export > ETABS Tables to Excel`, select the tables (see the list below), keep **kN, m**
units, and save the .xlsx file. You can also put several .xlsx files in one folder.

Tables the steps read (export as many as you can; a missing optional table gives a NOTE that
names it):

| Table | Needed / optional |
|-------|-------------------|
| Story Definitions | needed |
| Load Pattern Definitions - Auto Seismic - UBC 97 | needed |
| Mass Source Definition | needed |
| Mass Summary by Story | needed |
| Modal Participating Mass Ratios | needed |
| Base Reactions | needed |
| Story Drifts | needed |
| Story Max Over Avg Drifts | needed (torsion) |
| Story Max Over Avg Displacements | needed (torsion Ax) |
| Story Forces | needed (P-delta, section-cut check) |
| Story Stiffness | needed (soft story) |
| Diaphragm Max Over Avg Drifts | optional |
| Load Case Definitions - Response Spectrum | optional (RS scale factor, CQC) |
| Functions - Response Spectrum - UBC 97 | optional (spectrum Ca / Cv) |
| Load Combination Definitions | optional (RS factors, load combinations, wall cracking) |
| P-Delta Option Definition | optional (is P-delta on?) |
| Pier Forces | optional (redundancy, wall cracking) |
| Pier Section Properties | optional (redundancy, wall cracking) |

(Each step's docstring lists exactly which tables it reads.)

**Load combinations in result tables:** when you export, also select the combinations
`_SCALED_SPECX`, `_SCALED_SPECY`, `_SCALED_SPECX_DRIFT`, `_SCALED_SPECY_DRIFT` and your seismic
**strength** combinations (for example 1.2D + 1.0E + L), so Base Reactions, Story Drifts and Pier
Forces contain their results.

**Then:**

```
py main.py --offline my_tables.xlsx                  window, same as live
py main.py --offline my_tables.xlsx --batch          no window: run all steps, write reports
py main.py --offline my_folder --batch --out reports
```

`--batch` runs the steps until the first BLOCK, prints one line per step, and writes three files to
the `output/` folder next to `main.py` (or the `--out` folder):

- `<model>_<date>_seismic_checks.xlsx` – Summary sheet + one sheet per step
- `<model>_<date>_seismic_checks.pdf` – the report
- `<model>_<date>_etabs_tables_used.xlsx` – the raw ETABS tables, in ETABS export layout.
  This file can be used again with `--offline`.

## 4. The steps

| # | Step | What it does |
|---|------|--------------|
| 0 | Preflight | finds stories, seismic patterns (EX/EY), RS cases (SpecX/SpecY), scaled combos |
| 1 | Mass Source | reports the mass source and seismic weight W (engineer's judgment: NOTE only) |
| 2 | Modal Results | mass participation ≥ 90 % in X and Y, periods |
| 3 | Seismic Parameters | Z, soil, Na, Nv, Ca, Cv, I, R, Ct read from the auto-seismic pattern |
| 4 | Base Shear | design and drift-level static base shear, compared with ETABS |
| 5 | Irregularities | vertical and plan irregularities, torsion Ax, required eccentricity |
| 6 | RS Base Shear Scaling | % of static V reached by each scaled RS combination |
| 7 | Story Drift | static and RS drift against 0.025h / 0.020h |
| 8 | P-Delta Stability | stability coefficient θ ≤ 0.10 |
| 9 | Redundancy (rho) | ρ factor |
| 10 | Wall Cracking | pier stress against the cracking stress you enter |
| 11 | Load Combinations | reports missing NSCP 203 combinations |

**Your load names do not have to match anything.** Step 0 guesses the seismic patterns (by load
type and direction), the RS cases and the scaled RS combinations, and shows its guesses in the
"What the wizard found" tab. If a guess is wrong or missing, press **Choose loads...** (top right),
pick from the drop-downs (they list what is in your model) and press OK: the wizard re-checks from
step 0 with your picks. Limits and default inputs are in **settings.py**.

## 5. Folder map

```
main.py                 START HERE: opens the window, or --offline / --batch
window.py               the window (tkinter): step list, result tabs, buttons
wizard_runner.py        runs the steps in order (no window) - used by window.py and --batch
settings.py             all names, limits and default inputs in one place
step_list.py            the ordered list of steps + what each step puts in `shared` (NEEDS / WRITES)
step_result.py          StepResult: the box every step puts its answer in
step_00_preflight.py    ... step_11_load_combinations.py: one file per step
nscp2015.py             the code formulas (no ETABS), easy to test
etabs_connect.py        attach to the running ETABS (Windows, comtypes)
offline_model.py        pretend to be ETABS using exported Excel tables
etabs_tables.py         read_table() and shared helpers: select_rows, largest_abs, read_combo_factors, ...
export_excel.py         Excel report
export_pdf.py           PDF report
export_raw_tables.py    raw ETABS tables used, in ETABS export layout
log_file.py             log() -> log/wizard_log.txt
tests/                  automatic tests (made-up numbers); tests/fake_model.py = pretend ETABS
HOW_TO_ADD_A_STEP.md    guide with a full example step
log/                    wizard_log.txt (made when you run the program)
output/                 reports from --batch (made when needed)
```

## 6. Reading the log

Every run writes `log/wizard_log.txt` (next to `main.py`): every table read (name and number of
rows), the key numbers each step computed, and each step's status. The log of the run before is kept
as `log/wizard_log_previous.txt`. The terminal only shows the important lines ("Running step N",
"Step N finished", errors, "report written"); everything else is only in the log file. If a step crashes, it shows **BLOCK** with
"Unexpected error in step N ..." and the full Python error is in the log. Read the error from the
**bottom up**: the last lines name the file and line number where it went wrong.

You can delete the log file at any time; a new one is made on the next run.

## 7. Running the tests

```
py -m pytest -q tests
```

All tests use small made-up numbers, so they run without ETABS. **All tests should pass**
(the last line says `... passed` and nothing failed).

## 8. Adding a step

See **HOW_TO_ADD_A_STEP.md**. In short: copy a step file, change `TITLE`, `NEEDS`, `WRITES` and
`run()`, add it to `STEPS` in `step_list.py`.
