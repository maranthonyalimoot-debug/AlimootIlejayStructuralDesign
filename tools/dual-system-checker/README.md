# Dual System Checker

Scales response spectrum (RSA) results to the NSCP 2015 base shear, then checks
that the moment frames of a dual system resist 25% of the design shear.

**Status:** calculation engine only. Excel input, reports, a desktop window and
the `.exe` come later. The code rules in `codes/nscp2015.py` still need checking
against the printed NSCP before project use.

## Which factor goes where

| Item | Multiply RSA result by |
|---|---|
| Wall design forces | `SF` |
| Moment frame design forces | `SF x k` |
| Drift | drift factor (never includes `k`) |

`SF` scales the whole building to the required base shear. `k` raises only the
frames to 25%. Neither applies to gravity loads.

## Input rules

- Units are kN, m and s. Run X and Y separately.
- Enter RSA shears with the spectrum already at I/R.
- Take frame shear from a section cut through the frame columns, or from a static
  case. Summed RSA column shears trigger a warning because they lose their signs.
- Leave out storeys below the seismic base.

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
| `models.py` | Inputs, results and input validation |
