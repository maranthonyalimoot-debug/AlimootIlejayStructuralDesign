"""
step_list.py - the steps of the wizard, in order. Its docstring is the CONTRACT for `shared`.

Used by: window.py (shows them one by one), wizard_runner.py and main.py --batch (runs them all).
ETABS tables read: none.  `shared` keys: none itself (listed below for every step).

HOW A STEP WORKS
    Each step is one file with, in this order:
        docstring        what it checks, "Used by", ETABS tables read, shared keys read/written
        TITLE  = "2 - Modal Results"
        NEEDS  = ["seismic_stories", ...]      shared keys this step READS (written by earlier steps)
        WRITES = ["period_T_x", ...]           shared keys this step WRITES
        def run(model, shared):  ...  return StepResult      <- run() FIRST, helpers below it
    model  : EtabsModel or OfflineModel (use etabs_tables.read_table(model, ...))
    shared : one dict that all steps share. Earlier steps put values in it, later steps read them.

NEEDS / WRITES (checked by wizard_runner.run_step, so a step does NOT check them itself)
    - Every NEEDS key missing from shared -> BLOCK "Run step N first: missing ...", step not run.
      Put in NEEDS only keys the step cannot work without. Optional keys (e.g. "redundancy_rho_x",
      written only when it can be computed) are read with shared.get(...) and NOT put in NEEDS.
    - Every WRITES key is removed from shared just before the step runs, and when an earlier
      step is run again. So a step never sees its own old values, and a later step never uses
      values of a step that has to be run again.
    - A step must write ONLY the keys in its WRITES list (a test checks this).
    - A step file without NEEDS / WRITES is treated as [] (nothing checked, nothing removed).

TO ADD A STEP: copy a step file, rename it, change TITLE, NEEDS, WRITES and run(), then add it to
STEPS below and its keys to the list below. See HOW_TO_ADD_A_STEP.md.

VALUES IN `shared` (who writes them -> who reads them). Units in the names. Names of ETABS objects
are stored as ETABS writes them; compare them with etabs_tables.same_name (not case sensitive).
    "user_inputs"          window          dict, see settings.DEFAULT_USER_INPUTS
                                           (always there; never in NEEDS / WRITES)

    step 0 preflight
    "stories_top_down"     list of dicts {"name", "height_m", "elevation_m"}, ALL stories, top first
                           (the ETABS default bottom story "Base", which is not in Story Definitions,
                           is added with elevation 0)
    "story_height_m"       dict story name -> story height, m        (same numbers, quick lookup)
    "story_elevation_m"    dict story name -> story elevation, m
    "seismic_stories"      list of story names inside the seismic range, top first
                           (Top Story of the design X pattern down to, NOT including, its Bottom Story)
    "base_story"           Bottom Story name of the design X pattern (as set in ETABS)
    "hn_m"                 height from base_story to Top Story, m
    "patterns"             dict {"design_x", "design_y", "drift_x", "drift_y"} -> real ETABS names
                           (drift ones are "" if the model has none)
    "rs_cases"             dict {"x", "y"} -> real ETABS names ("" if missing: NOTE, see step 6)
    "scaled_combos"        dict {"design_x", "design_y", "drift_x", "drift_y"} -> real names or ""
    "auto_seismic"         dict pattern name -> {"parent": row, "variants": [row, row, row]}
                           variants = the "EX(1/3)", "EX(2/3)", "EX(3/3)" rows (they hold the
                           real Na, Nv, Period Used, Weight Used, Base Shear)
    "eccentricity_steps"   dict pattern name -> {1: "no e", 2: "+e", 3: "-e"} (Step Number -> label)
    "pattern_story_range"  dict pattern name -> {"top_story", "base_story", "stories" (top first), "hn_m"}:
                           each seismic pattern's own story range (a drift pattern may stop lower)
    "load_options"         dict {"patterns", "rs_cases", "combos"} -> lists of ETABS names, used to fill
                           the drop-downs of the "Choose loads..." window (window.py)
                           read it with etabs_tables.eccentricity_label(shared, pattern, step_number)

    step 1 mass source
    "story_mass_ton"       dict story -> mass (ton), from "Mass Summary by Story"
    "seismic_weight_W_kN"  W = sum of seismic_stories mass x g, kN
    "seismic_weight_by_pattern"  dict pattern name -> W of that pattern's own story range, kN

    step 2 modal
    "period_T_x", "period_T_y"      fundamental periods from modal analysis (Method B), s
    "modal_sum_ux", "modal_sum_uy"  cumulative mass participation (0 to 1)

    step 3 seismic parameters
    "seismic_params"       dict: Z, soil_type, Na, Nv, Ca, Cv, I, R, Ct_SI, eccentricity_ratio,
                           source_type, source_distance_km, zone

    step 4 base shear
    "period_T_design_x", "period_T_design_y"   T used for design (capped), s
    "static_V_design_x", "static_V_design_y"   hand-calculated design base shear, kN
    "static_V_drift_x",  "static_V_drift_y"    hand-calculated drift-level base shear, kN
    "etabs_V_design_x",  "etabs_V_design_y"    ETABS base shear of the design patterns, kN (step 1, no e)
    "etabs_V_drift_x",   "etabs_V_drift_y"     ETABS base shear of the drift patterns, kN, AS READ
                                               (NOT divided by 0.7R; step 4 only reports the implied
                                               ETABS scale factor V_ETABS / V_static as info)
    "etabs_base_shear_kN"  dict pattern name -> {1: kN, 2: kN, 3: kN}: |base shear| in the pattern's
                           direction per Step Number, raw from "Base Reactions". Step 7 uses it for
                           the exact drift scaling (lead decision D3):
                           ΔM / h = ETABS drift ratio x 0.7R x V_static_drift / V_ETABS

    step 5 irregularities
    "is_irregular"         True / False
    "irregularities"       list of text, e.g. ["Plan Type 1 - Torsional (Y)"]
    "Ax_x", "Ax_y"         torsional amplification factors on the 5% eccentricity basis (D1)
    "required_eccentricity" 0.05 x max Ax
    "dynamic_required"     True / False (nscp2015.dynamic_analysis_required, 75 m limit)

    step 6 RS scaling
    "rs_scaling"           dict combo key ("design_x", ...) -> {"factor_now", "factor_needed_100",
                           "factor_needed_90", "percent_of_static", "includes_0_7R", "V_RS_kN",
                           "combo", "rs_case", "factor_basis"}
                           "includes_0_7R" is decided ONCE here with nscp2015.looks_like_0_7R(
                           factor_now x V_RS / V_static_drift, R); step 7 only reads it.

    step 7 drift
    "drift_max_dcr"        largest drift demand/capacity ratio found

    step 8 P-delta
    "pdelta_theta_max"     largest stability coefficient θ

    step 9 redundancy      (only written when it can be computed -> read with shared.get)
    "redundancy_rho_x", "redundancy_rho_y"

    step 10 wall cracking
    "cracked_piers"        list of (pier, story) found cracked

    step 11 load combinations
    "seismic_strength_combos"  list of combination names that contain seismic load
                               (etabs_tables.seismic_strength_combos, the same rule as step 10)
"""

import step_00_preflight
import step_01_mass_source
import step_02_modal
import step_03_seismic_parameters
import step_04_base_shear
import step_05_irregularity
import step_06_rs_scaling
import step_07_drift
import step_08_pdelta
import step_09_redundancy
import step_10_wall_cracking
import step_11_load_combinations

STEPS = [
    step_00_preflight,
    step_01_mass_source,
    step_02_modal,
    step_03_seismic_parameters,
    step_04_base_shear,
    step_05_irregularity,
    step_06_rs_scaling,
    step_07_drift,
    step_08_pdelta,
    step_09_redundancy,
    step_10_wall_cracking,
    step_11_load_combinations,
]
