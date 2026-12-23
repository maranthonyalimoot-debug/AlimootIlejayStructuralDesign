# ETABS sample models

Eight fictional reinforced concrete buildings as ETABS text files. All are special moment frames with no shear walls. Each `.png` shows the 3D view and framing plans.

| File | Building | Plan (m) | Storeys | Height (m) |
|---|---|---|---|---|
| `RES-01.e2k` | Townhouse row, six units | 30 x 11.5 | 3 | 9.2 |
| `RES-02.e2k` | Apartment building, central corridor | 42 x 15 | 6 | 18.5 |
| `COM-01.e2k` | Retail building with atrium | 48 x 32 | 3 | 12.9 |
| `MIX-01.e2k` | Retail podium with two residential towers | 64 x 32 | 2 + 5 | 24.7 |
| `RES-03.e2k` | L-shaped condominium | 42 x 30 | 5 | 15.5 |
| `COM-02.e2k` | Office building, end bays stop at the fifth floor | 45 x 24 | 6 | 23.5 |
| `COM-03.e2k` | U-shaped shopping strip | 56 x 30 | 2 | 8.7 |
| `MIX-02.e2k` | Retail base with apartments around a courtyard deck, unequal bays | 40 x 33 | 6 | 21.5 |

**To import:** ETABS, File > Import > ETABS .e2k Text File. Then run the analysis and start concrete frame design. The files are written in ETABS 22 format.

## Assumptions to replace with project data

- **Seismic (NSCP 2015, UBC 97 in ETABS):** Zone 4, soil SD, source type A at 15 km, I = 1.0, R = 8.5, Ct = 0.0731 (0.03 in ETABS). Redundancy factor 1.0.
- **Wind (ASCE 7-10 in ETABS):** 240 kph, exposure B.
- **Materials:** f'c 27.6 MPa (4000 psi); 34.5 MPa (5000 psi) for `MIX-01`, `MIX-02` and `COM-02` columns and girders; Grade 60 bars.
- **Stiffness:** beams 0.35, columns 0.70, beam torsion 0.10, slab bending 0.10. Rigid diaphragms.
- **Supports:** columns fixed at ground level. Tie beams, foundations and soil are not modelled.
- **Loads:** listed at the top of `generate.py`. Walls are 150 mm CHB at 3.0 kPa of wall area. Stairs are openings, with their loads on the two beams beside them.

## Load combinations

- `U`: gravity. `EA`, `EB`: static earthquake with 5% eccentricity and 30% orthogonal, including Ev = 0.22D. `RSA`, `RSB`: response spectrum. `WA`, `WB`: wind.
- `SVC`: service, for footings. `DRIFT`: inelastic drift (0.7R times elastic) from the `Seismic (Drift)` patterns, to compare with 0.020 h, or 0.025 h where T is under 0.7 s.
- The combination 1.2D + 1.6Lr + 0.5W is not included.
- `SPECX` and `SPECY` are scaled to the static base shear using the OpenSees results. Rescale them after the ETABS run.

## Check

`check.py` reads only the `.e2k` text, rebuilds each model in OpenSees and checks equilibrium, drift and preliminary member design. Results are in `check-results.json`. It leaves out wind, P-delta, torsion design and deflection, so ETABS results govern.

To change a model, edit `generate.py`, then run `python3 generate.py && python3 check.py && python3 generate.py && python3 draw.py`.
