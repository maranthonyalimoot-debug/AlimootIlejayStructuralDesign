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
| C2b_Drift_Base_Shear | T = T_B (not capped), Eq. 208-10 waived, Eq. 208-11 applied unless switched off on Inputs. ETABS drift reaction ÷ 0.7R is compared with the hand calculation |
| C3.1 / C3.2 | Torsional irregularity (Plan Type 1), Ax and the required accidental eccentricity, from the static design cases with ±e (story / diaphragm tables) |
| C4.1a / C4.1b | ELF story drift Δm ≤ 0.025h / 0.020h per eccentricity step (story / diaphragm tables) |
| C4.1c_Drift_RS | RS drift per story: X case drift in X, Y case drift in Y, with DCR and OK / FAIL. Orthogonal effects need an RS drift combination that includes them |
| C4.2 | Wind drift (serviceability) |
| C5_Vert_Irreg | Separate tables for Type 1 soft story, Type 2 weight, Type 3 geometric, the 1.3× drift-ratio exception, Types 4 / 5 (manual), then a results table |
| C6 / C7 | Plan irregularities; regularity (computed once on C7) and the required analysis procedure |
| C8_RS_Scaling | RS load cases stay unscaled (I·g/R); scaling is done in load combinations. A – design: factor needed on SPECX/SPECY in the design combination (e.g. `_SCALED_SPECXY`) = 90%·V(C2a) ÷ RS base shear. B – drift: factor needed in the drift combination = 90%·V(C2b) ÷ RS base shear × 0.7R. Each is compared with the factor now in the combination, read from ETABS. Minimum 90% regular / 100% irregular / 80% site-specific, or a 85% / 90% override |
| C9 / C10 | P-Delta stability coefficient; mass source vs code W |
| Stories, Header_Map, Raw_* | Story data, ETABS column lookup, and the ETABS tables as read |

## Code notes

- **Drift base shear (Sec. 208.5.10.3 / UBC 1630.10.3):** the period may be used without the cap, and only Eq. 208-10
  (0.11·Ca·I·W) may be disregarded. The Zone 4 minimum, Eq. 208-11 (0.8·Z·Nv·I·W/R), is not waived, so C2b applies it
  by default. A switch on Inputs turns it off.
- **Torsional irregularity** is checked with the static design cases with accidental eccentricity, not with the
  response spectrum. Response spectrum results are unsigned peak values per point, so a max/avg ratio from them is not
  meaningful.
- **Redundancy factor ρ** is not included.

## Changing the built-in template

Edit the workbook in Excel and save it as `Lateral_Checks_TEMPLATE.xlsx` next to the script; the script then uses it.
To change the built-in copy, base64-encode that file into `_TEMPLATE_B64` at the end of the script.
