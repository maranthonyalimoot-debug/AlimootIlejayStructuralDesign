# Bridge modeler: plan

Model a bridge completely in our own tool, then export a file that opens in CSiBridge or midas Civil, so a paid seat is used for checking, running and reading results, not for modelling.

**Status:** proposal, 22 Dec 2026. Nothing has been tested on a licensed machine. Items marked † are unproven or from memory. CSI, midas and DPWH sites were blocked during research, so sourced claims rest on search extracts, not full documents.

## 1. Decisions

| Question | Decision | Why |
|---|---|---|
| Is it feasible? | Yes, through text import | CSiBridge reads `.b2k` text tables; midas Civil reads `.mct` command files |
| First bridge type | Simple-span prestressed I-girder, RC deck, multi-column bents, bored piles; 20–40 m, 1–6 spans, skew up to 30° | Matches the DPWH standard plans for precast girders (DO 54 s.2018, DO 19 s.2020) |
| Analysis model | 3D grillage with frame substructure | Girder moments read directly, can be hand-checked, and both programs can represent it |
| What we export | Plain finite-element model, one per program | The only level both programs share |
| CSiBridge parametric "bridge object" | Later, as a separate file, for selected templates | Needed for CSiBridge's own superstructure design†. Cannot be merged with plain FEM: updating the linked model deletes and rebuilds the generated objects |
| First export target | Whichever program the firm uses most; midas if equal | `.mct` is the simpler format |
| Technology | TypeScript, running in the browser, with the same core as a command-line tool | Works offline; client models stay local by default |
| Repository | New private repo, not this one | This site's service worker caches files at `/` and could serve an outdated exporter; the modeler also needs a build step and tests |

## 2. What it really saves

Opening, importing, checking, running, reading results and re-running all hold the CSiBridge seat. Only modelling time is freed.

- **Floating licence:** modelling hours are freed for someone else. The research guess is 40–60% of seat hours; it is not measured.
- **Standalone licence with one user:** almost no licence saving. The case would rest on faster, more consistent modelling.
- **Licence terms:** no ban on generating input files was found, but the full CSI agreement was not read and the midas one was not found. CSI does prohibit others using the software indirectly through one licensed computer, so **a person must open and run each file; do not build a shared "run my model" server.** Get written confirmation from both vendors.

## 3. How it works

```
Bridge inputs -> analysis model -> checks -> exporter (program + version) -> file + fidelity report
```

- Engineers edit only the bridge inputs. The analysis model is always regenerated.
- Stored in kN, m, °C; each export states its units.
- Object IDs stay stable, so small edits do not renumber the model.
- Each exporter is pinned to a tested program version and refuses others.
- The **fidelity report** lists every feature as carried, approximated or omitted (with the manual step), plus expected weight, reactions and object counts.

**Screens:** Setup > Alignment and spans > Materials and sections > Superstructure > Substructure > Tendons > Loads and lanes > Stages > Combinations > Check > Export. Spreadsheet-style grids with Excel paste on the left, live 3D on the right, checks below.

### Modelling rules
- Composite action through a staged section change (girder alone, then composite). If a format cannot import that†, export separate bare-girder and composite models.
- Never combine composite section properties with an offset deck member; that double-counts stiffness.
- Bearings are links at true elevation with rigid arms, so braking and seismic moments are right.
- Foundations default to 6x6 springs entered by the engineer.
- Separate uncracked (service) and cracked (seismic) column stiffness.

### Criteria
DGCS Volume 5 (reported as based on AASHTO LRFD 2012), HL-93, and DPWH BSDS with the 2019 interim revisions. Confirm against the official PDFs before coding: load factors, seismic live-load factor, spectrum, temperature and wind. Sources conflict on the permit truck (P-7 or P-15), so it stays a required user choice.

### Out of the first release
Curved and box girders, segmental, steel, continuity for live load (next release), isolators, time history, code design checks, and reading solver edits back in.

## 4. Roadmap

Ordered by dependency. Tendons and stages come before the interface because a prestressed girder tool is not useful without them, and they are the likeliest import failure.

| Phase | Work | Done when |
|---|---|---|
| **0. Prove import** | On the seat, build a small two-span grillage with one tendon, two stages, a section change and HL-93. Export its text, re-import unedited, then hand-edit a span and a tendon and import again. Log seat hours on a real job. | Both imports run; we know what is carried; seat savings are measured |
| **1. Thin slice, no interface** | Input file to export for one simple span: dead load, live load, one combination | No import errors; reactions within 0.5%, dead load moment within 1% of hand calculation |
| **2. Full prestressed superstructure** | Multi-girder grillage, skew, bearings, lanes, tendons, stages, combinations | PCI Example 9.1a and one past firm project reproduced, differences explained |
| **3. Interface** | Template, grids, 3D, checks, export, local save | The principal who does not code completes a real bridge unaided |
| **4. Substructure and seismic** | Bents, pile springs, response spectrum, cracked stiffness | JICA/DPWH BSDS example reproduced; mass participation at least 90% each way |
| **5. Second program** | The other exporter | Same model agrees within 1% static, 3% modal, 5% time-dependent |
| **6. Team and breadth** | Cloud sync, revisions, live-load continuity, CSiBridge bridge object | Driven by named projects only |

Until Phase 4, the engineer adds substructure and seismic modelling in the solver, so early seat savings are partial.

## 5. Proving a model is right

A plausible but wrong model is the worst outcome.

1. **Blocked exports:** instability, missing sections, tendon outside concrete, load on an inactive element, missing cases. Warnings need a written reason.
2. **Automated tests:** stored reference exports, plus an in-house linear frame solver for equilibrium and simple moments. OpenSeesPy's terms for commercial use are unclear, so do not depend on it without clearance.
3. **Licensed round trip** for every exporter release and program version: import, run, compare. Only this proves compatibility.
4. **Benchmarks:** PCI Bridge Design Manual Example 9.1a (interior girder Strength I moment 9,316 k-ft); FHWA-NHI-04-043 (two 110 ft spans); JICA/DPWH BSDS design example.
5. **Audit trail:** source of each input, accepted defaults, waived warnings, tool version, file hash, designer and checker sign-off.

The signing engineer remains responsible for criteria, soil data, idealisation and results. Exports are labelled "analysis model, not a design approval".

## 6. Stop or change direction if

- Modelling proves a small part of seat time, or another seat costs less than building and maintaining this.
- Tendons, lanes or stages do not import, and fixing them by hand takes nearly as long as modelling. Fall back to scripts using the vendor API, which hold a seat but only briefly.
- Faster modelling is not itself valuable to the firm.

## 7. Needed to start

1. Program versions, licence levels and types (Help > License Information).
2. Phase 0 files: `.b2k` and/or `.mct` exports from the firm's own versions.
3. One completed I-girder project, anonymised, with its model and results.
4. Official DGCS Volume 5 and BSDS with 2019 interim PDFs.
5. Whether the firm uses CSiBridge's built-in superstructure design. If so, the bridge-object exporter moves up.

## Main sources

- [CSiBridge text export](https://docs.csiamerica.com/help-files/csibridge/Orb/Export/Export_Text.htm), [linked model update](https://docs.csiamerica.com/help-files/csibridge/Bridge_tab/Update/Update_Bridge_Structural_Model.htm)
- [CSI licence agreement](https://www.csiamerica.com/legal/software-license-agreement), [cloud sign-in licensing](https://web.wiki.csiamerica.com/wiki/spaces/kb/pages/2011355/Cloud+Sign-in+Licensing)
- [midas MCT import errors](https://support.midasuser.com/hc/en-us/articles/16143001999129-The-mct-file-cannot-be-imported), [official midas Python client](https://github.com/MIDASIT-Co-Ltd/midas-civil-python)
- [DPWH DO 54 s.2018](https://www.dpwh.gov.ph/DPWH/sites/default/files/issuances/DO_054_s2018.pdf), [DO 19 s.2020](https://www.dpwh.gov.ph/DPWH/sites/default/files/issuances/DO_19_s2020.pdf), [BSDS interim revisions](https://www.dpwh.gov.ph/DPWH/sites/default/files/Interim%20Revisions%20for%20LRFD%20Bridge%20Seismic%20Design%20Specifications.pdf)
- [PCI Example 9.1a](https://www.pci.org/Common/Uploaded%20files/PCI/Design_Resources/Guides_and_manuals/Bridge%20Design%20Manual%20Third%20Edition%20page%20562.pdf), [FHWA example](https://www.fhwa.dot.gov/bridge/Lrfd/pscus02.cfm)
