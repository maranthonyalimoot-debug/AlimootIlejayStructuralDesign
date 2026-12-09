# ETABS lateral checks

`etabs_lateral_checks.py` is a single-file tool. It reads the results of an analysed ETABS model through the ETABS API
and writes an Excel workbook of lateral-analysis checks to NSCP 2015 Sec. 208 (UBC 97 Ch. 16). It can also write a PDF
report of the checks. The empty checks workbook (template) is built into the script.

## Requirements

- Windows with ETABS v23 (the analysed model open, one ETABS window only)
- Python from python.org (includes tkinter for the window)
- `pip install comtypes openpyxl pywin32`
- Desktop Excel, only for the PDF report

## Usage

Run these in Command Prompt, in the folder that holds the script:

| Command | What it does |
|---|---|
| `python etabs_lateral_checks.py` | Window: connect → pick load cases and stories → run → open the workbook |
| `python etabs_lateral_checks.py export [--out file.xlsx] [--template file] [--no-inputs] [--list]` | No window: uses the case names already on the template's Inputs sheet |
| `python etabs_lateral_checks.py diag` | Tests the ETABS connection and every table it reads → `etabs_diag.txt` |
| `python etabs_lateral_checks.py report "workbook.xlsx" [--out report.pdf]` | PDF of all check sheets (desktop Excel; close the workbook first) |

The output is `<model>_Lateral_Checks_<date>.xlsx`, saved next to the ETABS model, plus a `_log.txt`. The ETABS model
file name is used as the title of the Summary and README sheets.

### Load cases chosen in the window

| Group | Cases | Used by |
|---|---|---|
| Design | Modal, static seismic X / Y (ELF), RS load cases X / Y (unscaled), RS design combination | C1, C2a, C3, C5, C8 table A, C9 |
| Drift | Static drift case X / Y (ELF), RS drift case X / Y (load case **or load combination**) | C2b, C4.1a–c, C8 table B |
| Other | Wind | C4.2 |

The window has two tick boxes: one says whether the static drift cases include 0.7R, the other whether the RS drift
cases do. Load combinations chosen here are selected for the ETABS tables, so their drifts and base reactions are read, and the
factors on the RS load cases inside them are read from the combination definitions (Inputs section 6).
Other design combinations are left out to keep the tables small.

To use your own template (for example a macro-enabled one), put `Lateral_Checks_TEMPLATE.xlsm` (or `.xlsx`) next to the
script. It is then used instead of the built-in one.

## Workbook

| Sheet | Content |
|---|---|
| Summary | Status, periods, static base shear (design and drift), RS scaling (design and drift), then the checks grouped as modal and torsion, story drift, irregularity and procedure, P-Delta and mass |
| Inputs | 1 status · 2 seismic parameters (from ETABS) · 3 building and stories · 4 design load cases · 5 drift load cases · 6 RS scaling options · 7 torsion · 8 drift, wind and tolerances · 9 P-Delta gravity cases. Yellow = you enter, blue = from ETABS |
| C1_Modal | Periods, mass participation ≥ 90%, first modes translational |
| C2a_Design_Base_Shear | T = min(T_B, 1.3·Ta / 1.4·Ta) and V with Eq. 208-8 to 208-11, compared with ETABS |
| C2b_Drift_Base_Shear | T = T_B (not capped), Eq. 208-10 waived, Eq. 208-11 not applied unless switched on on Inputs (default N). ETABS drift reaction ÷ 0.7R is compared with the hand calculation |
| C3.1 / C3.2 | Torsional irregularity (Plan Type 1), Ax and the required accidental eccentricity, from the static design cases with ±e (story / diaphragm tables) |
| C4.1a / C4.1b | ELF story drift Δm ≤ 0.025h / 0.020h per eccentricity step (story / diaphragm tables) |
| C4.1c_Drift_RS | RS drift per story: X case drift in X, Y case drift in Y, with DCR and OK / FAIL. Orthogonal effects need an RS drift combination that includes them |
| C4.2 | Wind drift (serviceability) |
| C5_Vert_Irreg | Separate tables for Type 1 soft story, Type 2 weight, Type 3 geometric, the 1.3× drift-ratio exception, Types 4 / 5 (manual), then a results table |
| C6 / C7 | Plan irregularities; regularity (computed once on C7) and the required analysis procedure |
| C8_RS_Scaling | RS load cases stay unscaled (I·g/R); scaling is done in load combinations. A – design: factor needed on SPECX/SPECY in the design combination (e.g. `_SCALED_SPECXY`) = 90%·V(C2a) ÷ RS base shear. B – drift: factor needed in the drift combination = 90%·V(C2b) ÷ RS base shear × 0.7R. Each is compared with the factor now in the combination, read from ETABS. Minimum 90% regular / 100% irregular / 80% site-specific, or a 100% / 90% / 80% override |
| C9 / C10 | C9 P-Delta θ is **hidden by default** and left out of the Summary and PDF (right-click a sheet tab > Unhide to show it); C10 mass source vs code W. Mark load patterns that carry permanent equipment Y on C10 (patterns named *EQUIP* are pre-marked) – their code multiplier becomes 1.0 |
| Stories, Header_Map, Raw_* | Story data, ETABS column lookup, and the ETABS tables as read. Raw_StoryDrifts also lists the rows of the chosen static drift cases and RS drift combinations, each checked (Δm/h, DCR, OK / FAIL); the C4 sheets summarise them. Raw_StoryForces is the last sheet |

## Copy-paste version (no API, no script)

`Lateral_Checks_Paste.xlsx` does the same checks without Python or the ETABS API. Copy each ETABS table (with its
header row) and paste it into the yellow paste area on the sheet that uses it. The results on the left of that sheet
update. Columns are found by their header names, so a pasted `TABLE: …` title row or units row is fine. Each paste
area shows a status (OK / MISSING COLUMNS / EMPTY).

| Sheet | Paste here | Results |
|---|---|---|
| Inputs | – (type the code parameters and case / combination names) | – |
| 1_Design_Base_Shear | Story Definitions, Mass Summary by Story, Modal Participating Mass Ratios, Base Reactions | Periods, mass participation, design base shear, story list (Include Y/N) |
| 2_Drift_Base_Shear | – (uses sheet 1) | Drift base shear (T not capped, Eq. 208-10 waived, Eq. 208-11 off by default, switchable) |
| 3_Torsion | Story Max Over Avg Drifts, Story Max Over Avg Displacements | Plan Type 1, Ax, required eccentricity |
| 4_Story_Drift | Story Drifts | ELF drift and RS drift (DCR per story) |
| 5_Vertical_Irreg | Story Stiffness | Types 1–5 in separate tables, 1.3× drift exception |
| 6_Plan_Irreg_Procedure | – | Plan Types 1–5, regularity, required procedure |
| 7_P-Delta | Story Forces | Stability coefficient θ |
| 8_RS_Scaling | Load Combination Definitions (optional) | Factor needed vs factor now in the design / drift combinations |

Needs Excel 2019 or Microsoft 365 (MAXIFS / MINIFS). The workbook is generated by `tools/build_paste_workbook.py`.

## Code notes

- **Drift base shear (Sec. 208.5.10.3 / UBC 1630.10.3):** the period may be used without the cap, and only Eq. 208-10
  (0.11·Ca·I·W) may be disregarded. The Zone 4 minimum, Eq. 208-11 (0.8·Z·Nv·I·W/R), is not applied to the drift
  base shear by default (Inputs switch = N); set it to Y to apply it.
- **Story range of the drift pattern:** the drift base shear (W, hn) and the drift checks use the Top / Bottom Story of
  the drift load pattern (EQX_DRIFT), which can differ from the design pattern (EQX). The script reads both from the
  Auto Seismic table; in the copy-paste workbook type them on Inputs (blank = same as design).
- **Torsional irregularity** is checked with the static design cases with accidental eccentricity, not with the
  response spectrum. Response spectrum results are unsigned peak values per point, so a max/avg ratio from them is not
  meaningful.
- **Redundancy factor ρ** is not included.

## Changing the built-in template

Edit the workbook in Excel and save it as `Lateral_Checks_TEMPLATE.xlsx` next to the script; the script then uses it.
To change the built-in copy, base64-encode that file into `_TEMPLATE_B64` at the end of the script.
