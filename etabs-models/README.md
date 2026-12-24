# ETABS sample models

Thirteen reinforced concrete buildings as ETABS text files. `RES-04`, `RES-05`, `COM-04` and `MIX-03` are dual systems: special shear walls with special moment frames. The others are special moment frames with no shear walls. Each `.png` shows the 3D view and framing plans.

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
| `RES-04.e2k` | Condominium, central corridor, **shear walls** | 42 x 17 | 10 | 31.7 |
| `RES-05.e2k` | Point tower, central core and perimeter **shear walls** | 31 x 31 | 14 | 44.5 |
| `COM-04.e2k` | Office building, two C-shaped **shear wall** cores | 48 x 24 | 8 | 31.1 |
| `MIX-03.e2k` | Retail podium with residential tower, **shear walls** | 64 x 40 | 3 + 10 | 44.9 |
| `HOUSE-03.e2k` | Detached house with porch canopy and metal roof | 6.6 x 8 plus porch | 2 | 5.8 |

**To import:** ETABS, File > Import > ETABS .e2k Text File. Then run the analysis and start concrete frame design. The files are written in ETABS 22 format.

## Assumptions to replace with project data

- **Seismic (NSCP 2015, UBC 97 in ETABS):** Zone 4, soil SD, source type A at 15 km, I = 1.0, R = 8.5, Ct = 0.0731 (0.03 in ETABS); Ct = 0.0488 (0.02 in ETABS) with shear walls. Redundancy factor 1.0.
- **Wind (ASCE 7-10 in ETABS):** 240 kph, exposure B.
- **Materials:** f'c 27.6 MPa (4000 psi); 34.5 MPa (5000 psi) for `MIX-01`, `MIX-02`, `COM-02` and all shear wall models (columns, girders and walls); Grade 60 bars. `HOUSE-03` uses 20.7 MPa (3000 psi) and Grade 40 bars.
- **Stiffness:** beams 0.35, columns 0.70, beam torsion 0.10, slab bending 0.10. Rigid diaphragms.
- **Supports:** columns fixed at ground level. Tie beams, foundations and soil are not modelled.
- **Loads:** listed at the top of `generate.py`. Walls are 150 mm CHB at 3.0 kPa of wall area. Stairs are openings, with their loads on the two beams beside them.

## House model

- All dimensions of `HOUSE-03` are assumed. Measure the house and change the coordinates in `house03()`.
- The metal roof is a flat 10 mm membrane panel at roof beam level that only carries load and the diaphragm. It assumes the real roof is braced. Truss, purlin, anchorage and wind uplift design are not included.
- CHB walls are line loads, without deductions for windows, and add no stiffness.

## Shear wall models

- Walls are thin shells with cracked stiffness: 0.35 in plane (F11, F22), 0.25 out of plane, shear F12 not reduced. Every wall is one straight pier with its own label (`P1`, `P2`...) for the full height. The legs of a core are separate piers.
- Walls replace the columns at their ends. Floor beams run inside the walls to tie in slabs and girders. They are in group `05 BEAMS IN WALLS`; ignore their beam design. They add a little extra weight.
- The core openings are full height with no lintels. Add door and window openings to the walls to suit the architecture.
- **25% rule:** a dual system frame must resist 25% of the base shear without the walls. `check.py` does this. In ETABS, save a copy of the model, set the wall F11, F22 and F12 modifiers close to zero, apply 25% of the earthquake loads and design the frames again.
- After import, run Shear Wall Design, then check boundary elements at the lower storeys. `check-results.json` lists where they are likely (`boundary`).

## Load combinations

- `U`: gravity. `EQA`, `EQB`: static earthquake with 5% eccentricity and 30% orthogonal, including Ev = 0.22D. `EQSA`, `EQSB`: response spectrum. `WA`, `WB`: wind.
- `SVC`: service, for footings. `DRIFT`: inelastic drift (0.7R times elastic) from the `Seismic (Drift)` patterns, to compare with 0.020 h, or 0.025 h where T is under 0.7 s.
- The combination 1.2D + 1.6Lr + 0.5W is not included.
- `SPECX` and `SPECY` are scaled to the static base shear using the OpenSees results. Rescale them after the ETABS run.

## Sample forces, without ETABS

`python3 forces.py` writes a folder `forces/NAME/` for each model (about 420 MB for all, so it is not stored here). The layout follows the ETABS "Database Tables to Text" export, in kN and m:

1. `NAME-1-model.e2k`: the model.
2. `NAME-2-forces.e2k`: design forces of beams, columns and wall piers, beam forces per load case, slab loads, insertion points and end offsets.
3. `NAME-3-reactions-service.e2k` and `NAME-4-reactions-ultimate.e2k`: base reactions.

The numbers are calculated in OpenSees from the model file. They are **not ETABS results**; the header of each file says so. They are linear, without P-delta or live load reduction. The response spectrum combinations `EQSA` and `EQSB` are left out. A wind combination is listed only if it passes the other combinations by 5% in some member. Wind is ASCE 7-10 on flat vertical faces. Beams inside walls are not listed. Every run checks that the base forces match the applied loads.

## Check

`check.py` reads only the `.e2k` text, rebuilds each model in OpenSees and checks equilibrium, drift and preliminary member design. Results are in `check-results.json`. It leaves out wind, P-delta, torsion design and deflection, so ETABS results govern.

To change a model, edit `generate.py`, then run `python3 generate.py && python3 check.py && python3 generate.py && python3 draw.py`.
