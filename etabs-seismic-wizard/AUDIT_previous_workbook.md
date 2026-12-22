# Audit: previous lateral checks workbook (sample project, from the previous script)

Read-only audit. Key numbers were recomputed from the Raw_* sheets. The cached Excel values match the formulas.

## Verdict per sheet
| Sheet | Verdict | Notes |
|---|---|---|
| Inputs | Minor | Z, soil, Na 1.32, Nv 1.76, Ca 0.528, Cv 0.704, I 1.5, R 8.5 all consistent. Ct 0.02 is in ft units, which is 0.0488 SI. **RS fraction override 0.90 is wrong (see C8)** |
| C1 Modal | Correct | ΣUX 98.07%, ΣUY 97.98%. T_Bx 1.451 s, T_By 1.467 s. Mode 3 (1.047 s) is torsional |
| C2a Design V | Correct | hn 36 m, Ta 0.7172, cap 0.9324, W 1,406,844 kN, V = 187,457 kN (eq. 208-8). ETABS ratio 1.0006 |
| C2b Drift V | Correct | 208-11 governs: 139,824 kN. ETABS ÷ 5.95 ratio 0.9997 |
| C3 Torsion | Minor | Logic correct. Ax is computed from a model already at e = 0.08, so it never converges on the 5% basis. "step 1" label wrong; "mm" label wrong |
| C4.1a/b ELF drift | Correct (**FAIL**) | Max DCR X 2.05, Y 3.33 (Upper Roof, −e) |
| C4.1c RS drift | Minor | Max DCR X 1.57, Y 2.71 at 90% scaling. Check that the SPEC cases include accidental torsion |
| C4.2 Wind drift | Correct | 0.21 of h/500 |
| C5 Vert irreg | Minor | Upper Roof should be exempt from the mass check (roof). Drift-ratio exception (≤ 1.3) waives Types 1 and 2. **Story Forces at L2/Mezz look like bad section cuts**, so stiffness there is unreliable |
| C6 Plan irreg | Correct | Torsional Type 1 in both X and Y, even at no eccentricity |
| C7 Procedure | Minor | Result "DYNAMIC REQUIRED" is correct. Bugs: story count includes Parapet and Ground; OR should be AND in the ≤ 5 stories / 20 m test |
| C8 RS scaling | **ERROR** | Building is irregular, so 100% is required, but 90% was used and shown "OK". At 100% the factors need to be: Design X **1.855** (have 1.67), Design Y **1.959** (1.763), Drift X **8.223** (7.40), Drift Y **8.688** (7.82). All are about 10% short |
| C9 P-Delta | Correct | θmax 0.039 < 0.10 (values at L2/Mezz affected by the section-cut issue) |
| C10 Mass source | Minor | DEAD + SDL + 0.8 LIVE + 0.8 LIVE_MECH + 0.5 LIVE_OTHERS + 0.5 LIVE_ROOF. That is 1.68× D+SDL. NSCP needs only 25% of storage live load; roof live is excluded. If LIVE_MECH is permanent equipment, it should be at 1.0 |
| Summary | Correct links | B8 hard-codes 81 |

## Engineering takeaways for this building
- Plan torsional irregularity in both directions, so **dynamic analysis is required** and RS scaling must be **100%**.
- Required eccentricity in Y is about 0.085 on the current basis (0.08 used). This should be recomputed from a 5% eccentricity run.
- **Drift fails** (ELF and RS), worst at the Upper Roof level. The heavy mass source (1.68× D+SDL) is a major driver, so review it before stiffening.
- Check whether the base should be Ground or Raft (hn 36 vs 40 m, W +8.8%).

## Golden test values (trusted)
T_B 1.451 / 1.467 s. ΣU 0.9807 / 0.9798. Ta 0.71721, cap 0.93237. W 1,406,843.99 kN.
V: 208-8 = 187,456.66; Vmax = 327,711.89; 208-10 = 122,564.25; Z4 minimum = 139,823.74.
Drift-level 208-8: 120,454.64 / 119,140.88.
Ax(Y) = 1.6943 (old basis: from a model already at e = 0.08; the new tool computes Ax on the 5% basis (lead decision D1), so its Ax differs from the old 1.6943 by design). Max drift DCR 2.049 / 3.333. θmax 0.0394.
RS factor needed at 100%: 1.8545 / 1.9593 / 8.2228 / 8.6876.

**Do not use as test values:** C8 "OK", C7 story count, C5 and C9 values at L2/Mezz.
