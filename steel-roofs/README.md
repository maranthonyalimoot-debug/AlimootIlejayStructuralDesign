# Steel roof models for purlin tests

Two SAP2000 text files of roof framing with C-purlins to design. The main members suit design in SAP2000. The purlins are the part to test.

| | ROOF-01 | ROOF-02 |
|---|---|---|
| Main frames | Double-angle trusses, 19.2 m span | H-section rafters on steel pedestals, 12 m wide |
| Bays | 5 at 6 m | 4.5, 6, 6 and 3 m |
| Slope | 16.26° (7-24-25 triangle) | 22.62° (5-12-13 triangle) |
| Purlin | LC200x75x20x2.5 at 1.00 m | LC150x65x20x2 at 0.65 m |
| Purlin spans | Simple | Continuous over two bays, 0.6 m gable overhang |
| Sag rods in each span | 2 rows | 1 row |

## Files

| File | Use |
|---|---|
| `ROOF-0x.s2k` | Main members only. Add your own purlins to this one. Purlin reactions are already on it as loads. |
| `ROOF-0x-with-purlins.s2k` | The same roof with the purlins as members and the roof load on them. |
| `ROOF-0x-forces.s2k` | The main-member file plus calculated forces, reactions and movements, in SAP2000 table names. For testing without running SAP2000. |
| `ROOF-0x-purlin-check.csv` | Expected results for every purlin, load and combination. |
| `ROOF-0x.png` | 3D view, frame and purlin plan. |

If you draw purlins with loads into `ROOF-0x.s2k` in SAP2000, delete its joint and point loads first, or the roof load is counted twice.

## Where the purlins go

Distances are measured up the slope from the lower end of the top chord or rafter.

- **ROOF-01:** 0, 1, 2 ... 9 m and 9.8 m. The ridge is at 10 m. Each one except the last sits on a truss joint.
- **ROOF-02:** 0, 0.65, 1.30 ... 6.50 m and 7.00 m. The ridge is at 7.15 m. The rafters are not divided at the purlins in `ROOF-02.s2k`.

## Loads

| Pattern | ROOF-01 | ROOF-02 | Direction |
|---|---|---|---|
| `DEAD` | 0.10 kPa + steel weight | 0.10 kPa + steel weight | Down, on the slope |
| `COLL` (ceiling, services) | 0.10 kPa | 0.10 kPa | Down, on the slope |
| `LROOF` | 1.00 kPa | 0.75 kPa | Down, on plan |
| `WINDDN` | 0.78 kPa | 0.78 kPa | Square to the slope, pressing |
| `WINDUP` | 1.59 kPa | 1.59 kPa | Square to the slope, lifting |

Combinations: `LRFD1` 1.4D; `LRFD2` 1.2D + 1.6Lr + 0.5W; `LRFD3` 1.2D + 0.5Lr + 1.0W; `LRFD4-UPLIFT` 0.9D + 1.0W uplift, without `COLL`; `SERVICE-DL` D + Lr.

These are sample values. Wind is for 240 kph, exposure B, in the middle zone of the roof only. Eave, ridge and corner zones are higher. Confirm every load and combination against NSCP 2015 before using them on a project.

## Hand check

ROOF-01, any purlin from 1 m to 8 m, `LRFD2`:

- Purlin weight 0.071 kN/m. Vertical dead load = 1.2 x (0.10 + 0.10 + 0.071) = 0.325 kN/m. Roof live = 1.6 x 1.00 x 0.96 = 1.536 kN/m.
- Square to the roof: (0.325 + 1.536) x 0.96 + 0.5 x 0.78 = **2.18 kN/m**, so M = 2.18 x 6² / 8 = **9.80 kNm**.
- Down the slope: (0.325 + 1.536) x 0.28 = **0.52 kN/m**, carried by the sag rods at 2 m.

## What to expect

`gross_stress_MPa` is elastic stress on the full section, from both directions of bending added together. It is not a code check: local, distortional and lateral-torsional buckling lower the real strength, above all in uplift.

| Largest value | ROOF-01 | ROOF-02 |
|---|---|---|
| Field purlins, `LRFD2` | 191 MPa | 185 MPa |
| Ridge purlin, `LRFD2` | 237 MPa | **320 MPa, over Fy = 248 MPa** |
| Uplift, `LRFD4-UPLIFT` | 117 MPa | 124 MPa |
| Sag rod pull at the ridge, `LRFD2` | 11.5 kN | 13.9 kN |

The ridge purlin is worst because the sag rods bend there into a level tie and push on it. A purlin design that leaves out that push will miss it. The ROOF-02 ridge purlin should fail.

## Limits

- **Not opened in SAP2000 yet.** Table names follow the format from general knowledge. Read the import log.
- Main members were sized by elastic stress only (up to 205 MPa under `LRFD2`). Run the SAP2000 steel design.
- Sag rods are not in the SAP2000 files. There, the purlins bend sideways over the full span.
- Bracing in the roof plane is not modelled, because in a linear analysis it would pick up gravity load. Add it as tension-only.
- In ROOF-01 the bracing and struts have names starting with `W`, like the truss webs. One end of each truss is free to slide along its span.
- Cleats, bolts, gussets, base plates and anchors are not included.

## Checks done

`python generate.py` writes everything except the pictures (`python draw.py`). `python check.py ROOF-01` reads the file back and solves it in OpenSees. Loads balance, and member forces and movements agree to about 1 part in 100,000 on both roofs.
