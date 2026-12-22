# ETABS Helper for NSCP 2015 – Seismic (Procedural Wizard) — PLAN v4

Status: **planning only, no code yet.** Waiting for go signal.

> Clause numbers are given as *NSCP 2015 (UBC-97 equivalent)*. NSCP numbers marked "(verify)"
> must be confirmed against the code text before they appear in reports.

---

## 1. Concept

One dialog (wizard) that attaches to the **running ETABS model** and walks through the seismic
checks **one step at a time**:

- The tool **reads** everything from the model: stories, story range, eccentricity, R, I, Ca, Cv
  and the rest come from the existing auto-seismic load pattern. You don't set up levels or
  load combinations. The tool only reports them.
- Every step shows its result in the same dialog, with a status:
  - **PASS**: go on.
  - **WARN**: you can go on.
  - **FAIL**: code check not met. Shown in red in the report; you can still go on (see Gate philosophy, section 8).
  - **BLOCK**: you must fix the model first.
- **Read-only (decided v2):** the tool never edits the ETABS model, makes no backups and does not
  re-run the analysis. Where a fix is needed (eccentricity, RS scale factor, wall modifiers) it
  reports the **required value**. You change the model yourself, re-run ETABS, then press
  **Re-check**. The tool sees that the model changed (fingerprint) and marks the affected later
  steps **STALE**.
- At any time you can export:
  - **PDF**: calculation trace with equation, values and clause for each step, plus an audit log of model changes.
  - **Excel**: a summary sheet and one sheet per step.
  - **Raw ETABS tables used**: one sheet or CSV per table, with the exact table key and ETABS version.

## 2. Refined step list (changes from your draft are marked ◆)

| # | Step | What it checks | Gate |
|---|------|----------------|------|
| P ◆ | Preflight | Model analyzed? Units forced to kN-m (your units restored after). Diaphragms assigned. EQ patterns and RS cases found. ETABS version and tables available | BLOCK |
| 1 ◆ | Mass Source *(moved before Modal: mass drives the periods)* | Reports every pattern and multiplier, W per story, and the ratio to D+SDL. Notes the code basis: D+SDL at 1.0, permanent equipment at 1.0, 25% of storage live load, roof live excluded. Flags self-weight counted twice and modal/EQ cases using different mass sources. **Multipliers are the engineer's judgment: the tool notes, never fails** | NOTE / WARN only |
| 2 | Modal Results | ΣUX, ΣUY ≥ 90%. Periods, and the main direction of modes 1–3. WARN if mode 1 is torsional | BLOCK if < 90% |
| 3 | Seismic Parameters | Read from the auto-seismic pattern: Z, soil, Na, Nv, Ca, Cv, I, R, Ct, hn, story range, eccentricity. Compare with Tables 208-x. Check that the RS function matches the code spectrum (Ts, T0, scale g·I/R, CQC/SRSS). **Load combination report** (read-only) | BLOCK on mismatch |
| 4 ◆ | Base Shear: design **and** drift level *(your steps 2 and 5 merged into one table with two columns)* | V = CvIW/RT. Upper limit 2.5CaIW/R. Lower limit 0.11CaIW. Zone 4 lower limit 0.8ZNvIW/R. Design: T ≤ 1.3Ta (Zone 4). Drift level: may use the Method B period without the cap and without the 0.11CaIW limit. Ft and story forces. Compare with ETABS base reactions (±1%) | BLOCK if ETABS V < required |
| 5 | Irregularities → Torsion → Procedure | Vertical Types 1–5 and plan Types 1–5. Ax = (δmax/1.2δavg)² ≤ 3.0. Required eccentricity = 0.05·Ax, iterated. **If the ETABS eccentricity is below the required value → BLOCK** (reports the required eccentricity). Says whether **dynamic analysis is required** | BLOCK on eccentricity or missing RS / otherwise WARN |
| 6 ◆ | RS Base Shear Scaling *(moved before drift so RS drift uses the final scale)* | **Per direction and separately for design and drift combinations**: `_SCALED_SPECX` / `_SCALED_SPECY` (design) and `_SCALED_SPECX_DRIFT` / `_SCALED_SPECY_DRIFT` (drift), auto-detected by name with a drop-down to change them. Reports V_RS × the factor now in each combination as a % of static V, and the factor needed for 100%. Code basis note: 100% irregular, 90% allowed for regular (80% for a site-specific spectrum, regular only). **Target is the engineer's judgment: below the code minimum gets a WARN / “BELOW CODE MINIMUM” note, never a block** | WARN / NOTE |
| 7 | Drift: Static and RS | ΔM = 0.7RΔS ≤ 0.025h (T < 0.7 s) or ≤ 0.020h. Uses corner (max) drift, not drift at the center of mass. Shows the RS scale factor used | BLOCK |
| 8 ◆ | P-Delta Stability | θ = PΔ/(VhSx) ≤ 0.10, or drift ratio ≤ 0.02/R. Otherwise P-delta must be on in ETABS | WARN / BLOCK if needed but off |
| 9 ◆ | Redundancy ρ | ρ = 2 − 6.1/(rmax√AB), 1.0–1.5 (≤ 1.25 SMRF). Feeds the load combination check | WARN |
| 10 | Wall Cracking | Per pier and story: σt = −P/A + M/S vs a **cracking stress you enter** (default suggestion fr = 0.62√f'c). Reports which piers and stories are cracked and the modifier they should have. **The tool does not edit ETABS.** If you change the modifiers, re-check from step 2 | Loop |
| 11 ◆ | Load Combination Check | NSCP 203.3: 1.2D + 1.0E + f1L, 0.9D ± 1.0E, Ev = 0.5CaID, ρ, ±X/±Y and ±eccentricity, RS combinations. Ω0 combinations where needed. ASD combinations (203.4) for foundations. *Reports what is missing; does not create combinations* | BLOCK if missing |
| 12 | Report / Export | PDF, Excel, raw ETABS tables | — |

### Model conventions (from your answers)
- ETABS **v23**.
- Seismic patterns: **EX** = one UBC97 auto-seismic pattern with all three eccentricity cases
  (no ecc, +e, −e) ticked. **EY** is the same. RS cases: **SpecX**, **SpecY**.
- The tool finds these automatically, and you can change the picks in a drop-down.

### Loop-back rules (after you change the model)
| Change | Re-check from |
|--------|---------------|
| Loads or mass | Step 1 |
| Stiffness or modifiers (step 10) | Step 2 |
| Eccentricity (step 5) | Step 5 |
| RS scale factor (step 6) | Step 7 |

The model is fingerprinted (file time, W, T1, mass source, modifiers, eccentricity) so the tool can
tell when you edited the model yourself in ETABS.

## 3. Architecture (simplified in v4 for a beginner to read, maintain and debug)

### Technology: keep it plain
- **Python + tkinter** (built into Python, the same as your old script). PySide6 was dropped:
  it is more to learn and to install.
- **No threads.** ETABS is called directly. While a step reads tables, the dialog shows
  "Reading ETABS…" and may pause for a few seconds. That's acceptable, and it is far easier to debug.
- Libraries: `comtypes` (ETABS), `openpyxl` (Excel), `reportlab` (PDF). No pandas: rows are
  plain lists of dicts, so you can `print()` them and see exactly what ETABS gave.
- Run it with `python main.py`. A packaged `.exe` comes later, as an optional extra.

### Folder layout: one job per file, flat
```
etabs-seismic-wizard/
  main.py               start here: opens the window
  window.py             the dialog: list of steps, result area, Next / Re-check / Export buttons
  etabs_connect.py      attach to running ETABS, set kN-m, restore units
  etabs_tables.py       read_table("Story Drifts") -> list of rows (from old script, cleaned up)
  nscp2015.py           ALL code formulas as small functions, no ETABS: base_shear(), drift_limit(), ax_factor()...
  step_00_preflight.py
  step_01_mass_source.py
  step_02_modal.py
  ...                   one file per step, same shape every time (see below)
  step_11_load_combinations.py
  step_list.py          the ordered list of steps (a new step is added HERE) + the `shared` contract
  wizard_runner.py      runs the steps (NEEDS / WRITES checks), used by the window and --batch
  offline_model.py      --offline: reads an ETABS "Export Tables to Excel" .xlsx instead of live ETABS
  export_excel.py  export_pdf.py  export_raw_tables.py
  settings.py           all names/defaults in one place: "EX", "EY", "SpecX", "_SCALED_SPECX", 0.62, 0.90...
  tests/                test_nscp2015.py (made-up hand-calc examples), fake_model.py (one fake ETABS for all tests)
  log/                  wizard_log.txt written every run
```

### Every step file looks the same
```python
"""STEP 2 - MODAL RESULTS
Checks: sum of UX and UY mass participation >= 90%  (NSCP 208.6.5.2 / UBC 1631.5.2)
Reads ETABS table: "Modal Participating Mass Ratios"
"""
from etabs_tables import read_table
import nscp2015

def run(model):
    rows = read_table(model, "Modal Participating Mass Ratios")
    last = rows[-1]
    sum_ux = float(last["SumUX"])
    sum_uy = float(last["SumUY"])

    result = StepResult("2 - Modal Results")
    result.add_line("Sum UX", sum_ux, ">= 0.90")
    result.add_line("Sum UY", sum_uy, ">= 0.90")
    if sum_ux < 0.90 or sum_uy < 0.90:
        result.status = "BLOCK"
        result.message = "Add modes until both sums reach 90%."
    else:
        result.status = "PASS"
    result.tables_used.append("Modal Participating Mass Ratios")
    return result
```
- One `run()` function per step: read tables, compute with `nscp2015`, fill a `StepResult`.
- No classes to inherit from and no decorators. The only class is `StepResult`, a simple container.
- `StepResult` holds the status (PASS / WARN / FAIL / BLOCK / NOTE), the result lines, a table to
  display, messages, and the ETABS tables used. The window and both exports only read
  `StepResult`, so a step never deals with the user interface or file formats.

### Code style rules (the checking team enforces these)
1. **Descriptive names that match the code symbols:** `seismic_weight_W`, `period_T`, `Ca`, `Cv`,
   `importance_I`. No one-letter names except where they match a code symbol (Z, R, I).
2. **Every formula has a comment with its equation and clause**, e.g.
   `V = Cv * I * W / (R * T)   # NSCP Eq. 208-8`.
3. **Short functions** (about 30 lines or fewer), one job each. No clever one-liners or nested comprehensions.
4. **Units in names or comments**, e.g. `height_m` and `force_kN`. kN and m everywhere.
5. **Clear error messages** that say what to do, e.g. "Table 'Story Drifts' not found. Run the
   analysis in ETABS, then press Re-check." Not a Python traceback.
6. **Logging:** every table read (name, row count) and every computed value goes to
   `log/wizard_log.txt`, so you can find where a number came from.
7. **Debug without ETABS:** `python main.py --offline sample_tables/` runs every step from exported
   CSV/Excel tables. You can test any formula at home without an ETABS license.
8. **Tests are readable examples:** `assert round(base_shear(...), 0) == 187457  # sample hand calc`.
9. Each file starts with a docstring that says what it does and which file calls it.
10. A `HOW_TO_ADD_A_STEP.md` guide: copy a step file, rename it, add it to the list in `window.py`.

## 4. Team workflow (after go signal)

- **Planning team:** done (this document). One agent reviewed the engineering per NSCP 2015,
  one reviewed the ETABS API and architecture.
- **Writing team:** builds the code in this order:
  1. `code/nscp2015.py` with tests.
  2. ETABS layer.
  3. Steps P–4.
  4. Steps 5–11.
  5. Reports.
  6. User interface.
- **Checking team:**
  - An independent reviewer checks each piece. The engineering reviewer checks formulas and clauses against hand calculations.
  - The code reviewer checks ETABS API use, rollback safety and units.
  - Tests run against tables you export from real models, since ETABS can't run in this cloud sandbox.

## 5. Decisions (your answers, v2)

| # | Question | Answer |
|---|----------|--------|
| 1 | ETABS version | v23 |
| 2 | Patterns | EX and EY, each with no ecc / +e / −e; RS cases SpecX, SpecY |
| 3 | Previous script | Uploaded: `etabs-lateral-checks.py` (tkinter + openpyxl, builds an Excel workbook with formulas) |
| 4 | RS scaling | 100% default for regular and irregular, superseded in v3: report + note only (see section 8) |
| 5 | Wall cracking | Cracking stress is entered by you; report only, no ETABS edits |
| 6 | Model edits / backups / auto re-run | **No.** The tool is read-only |
| 7 | Added steps (P-delta, ρ, load combinations) | Yes, include now |
| 8 | Test data | Previous workbook (sample project) uploaded. You're unsure it's correct, so it is being audited before it is used as test data |

## 6. Reuse from the previous script (`etabs-lateral-checks.py`)
- **Reuse as-is:** the ETABS connection (`connect`), the COM result splitting (`_seqs`, `_split_array`, `_parse_csv`), the whole `read_table` fallback chain (array → CSV string → CSV file), `combo_factor`, `stories_from_api`, `case_status`, and `diag` as the Preflight connection test.
- **Fix:**
  - `auto_row` reads the parent EX row, where Na and Nv are placeholder 1.0. It must read the `EX(1/3)` child rows instead, which hold the real 1.32 / 1.76 and the Period/Coeff/Weight/Base Shear Used values.
  - Ct needs an explicit unit choice (ft vs SI) in place of the `< 0.04` guess.
  - Units must be restored in a `try/finally`.
  - The table-name match should be exact, and log any fallback it uses.
- **ETABS 23 conventions found:**
  - EX result rows are "Step By Step" steps 1/2/3, mapped to no e / +e / −e using the pattern's Dir / Plus / Minus flags.
  - RS cases report as "Max".
  - The "Diaphragm Max Over Avg Displacements" table does not exist, so Ax uses "Story Max Over Avg Displacements".
  - Stories come from the Top Story / Bottom Story fields of the auto-seismic pattern. The Bottom Story itself is excluded.
- **Drop:** the embedded Excel template with formulas, the multi-page Tk window, the 0.7R Y/N flags (the tool will read the factor from the load case or combination instead), and the Excel-COM PDF.

## 7. Lessons from the workbook audit, built into the new tool
1. RS scaling: the tool reports the % of static V reached by the factor in each combination and notes the code basis (100% irregular; 90% allowed for regular). Below the code minimum: WARN "BELOW CODE MINIMUM". No override needed, because nothing blocks.
2. Scaling is checked **per direction**, using the SpecX/SpecY base reactions × the combination factor. An SRSS combination such as `_SCALED_SPECXY` is reported separately, not used for the scaling check.
3. Ax is computed on the **5% accidental eccentricity basis** (Ax = 1, no iteration): the no-e and ±e displacements are interpolated linearly to e = 0.05 (nscp2015.displacement_at_5_percent), so a model that already has e ≠ 5% does not change the result.
4. Procedure test: stories counted within the seismic range; **AND** logic for the ≤ 5 stories / 20 m limit.
5. Roof story is exempt from the mass irregularity check.
6. **Sanity flag on Story Forces:** warn when shear decreases going down or a lateral case shows axial P (bad section cuts, as at L2/Mezz).
7. Check that the SpecX/SpecY cases carry accidental eccentricity (diaphragm eccentricity).
8. Mass source step: reports the multipliers as they are, with notes against the code basis (25% storage live, roof live excluded, permanent equipment at 1.0). No changes and no fail: the engineer decides.
9. Seismic base and story range: read from the auto-seismic pattern (Top / Bottom Story) and **reported as set in ETABS**. No commentary, warnings or extra labels on stories outside the range.

## 8. Decisions (v3)

| # | Question | Answer |
|---|----------|--------|
| 1 | LIVE_MECH / live % in mass source | LIVE_MECH is permanent. Mass source and scaling fraction are **engineer's judgment**: the tool **reports and adds a warning or note, never changes or fails them** |
| 2 | Accidental eccentricity on SpecX/SpecY | Yes, diaphragm eccentricity is assigned. The tool reads it and reports it in step 5 |
| 3 | Seismic base | Already set in ETABS (pattern Top / Bottom Story). **Report only, no comments** |
| 4 | Scaled combinations | Separate per direction **and** separate for drift/design: `_SCALED_SPECX`, `_SCALED_SPECY`, `_SCALED_SPECX_DRIFT`, `_SCALED_SPECY_DRIFT` |

### Gate philosophy (v3)
- **BLOCK** only where you asked for it, or where later steps would be meaningless:
  - tool can't read the model (Preflight)
  - modal mass participation < 90%
  - ETABS eccentricity below the required value ("can't proceed")
  - drift fails ("proceed when drift passes")
  - required RS case missing
- **FAIL**: code check not met. Shown in red in the report; does not block.
- **WARN / NOTE** for anything that is the engineer's judgment: mass source multipliers, RS scaling fraction, f1, choice of combinations. The tool states the code basis and leaves the decision to you.
- The tool never edits the model.

Ready for the go signal.
