# Dual System Checker

Scales response spectrum (RSA) results to the NSCP 2015 base shear, then checks
that the moment frames of a dual system resist 25% of the design shear.

**Status:** reads results directly from ETABS and prints a text report. The ETABS
connection has only been tested against a fake model, not real ETABS. A desktop
window and the `.exe` come later. The code rules in `codes/nscp2015.py` still need checking
against the printed NSCP before project use.

## Which factor goes where

| Item | Multiply RSA result by |
|---|---|
| Wall design forces | `SF` |
| Moment frame design forces | `SF x k` |
| Drift | drift factor (never includes `k`) |

`SF` scales the whole building to the required base shear. `k` raises only the
frames to 25%. Neither applies to gravity loads.

## Use with ETABS (Windows)

1. In ETABS, assign the moment frame columns to a group, such as `MOMENT FRAMES`.
   Leave out wall boundary columns and braces. Beams are ignored.
2. Have one single-step static seismic case and one RSA case per direction.
3. Run the analysis and leave the model open.
4. Install Python 3.11 or later, then in this folder run `pip install .`
5. Run `dual-system --list` to see the case, group and storey names.
6. Copy `examples/project.json`, fill it in, then run:

```bash
dual-system my_project.json --output report.txt
```

The tool never runs the analysis, edits or saves the model. It changes display
units and output selections while reading, then restores them.

### Settings

| Setting | Meaning |
|---|---|
| `spectrum` | `code` or `site_specific` |
| `basis` | `storey` (25% of each storey's shear) or `base` (25% of base shear) |
| `base_storey` | First storey above the seismic base; lower ones are left out |
| `exclude_storeys` | Storeys to skip, such as a penthouse. The report lists them |
| `height`, `weight` | `null` reads hn and W from ETABS; a number overrides |

### What it reads

| Value | Source |
|---|---|
| Storey shears | Story Forces table |
| Frame share | Column forces in the **static** case, summed in global X and Y |
| Periods | Mode with the most mass in each direction |
| W | Assembled joint mass above the base x g |

RSA column shears are not summed because they have lost their signs. The static
frame share is applied to the RSA storey shears instead.

## Run and test

```bash
pip install -e ".[dev]"
python examples/worked_example.py
pytest
```

## Where things are

| Path (`src/dual_system/`) | Purpose |
|---|---|
| `codes/nscp2015.py` | All code numbers, limits and base shear equations |
| `engine/scaling.py` | Step 1: `SF` and the drift factor |
| `engine/dual.py` | Step 2: 25% check, full model or frame-only model |
| `etabs/client.py` | The only code that calls ETABS |
| `etabs/columns.py` | Sums column shears at each storey |
| `project.py` | Project settings file |
| `analysis.py` | Joins the ETABS data to both steps |
| `report.py`, `cli.py` | Text report and command line |
| `models.py` | Inputs, results and input validation |
