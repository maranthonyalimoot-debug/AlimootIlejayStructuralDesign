"""
settings.py - every name and default value the wizard uses, in ONE place.

If your model uses different names (for example "EQX" instead of "EX"), change them here.
Nothing else in the program should have these names typed in.

Units: the whole program works in kN, m, seconds. Mass from ETABS comes in ton (= kN·s²/m).

Used by: every file (import settings, then settings.SOME_NAME).
ETABS tables read: none.  `shared` keys: none.
"""

import os
import sys

# ----------------------------------------------------------------------------- ETABS units
# ETABS unit code 6 = kN, m, °C. The program switches ETABS to this while reading
# and puts your own units back when it disconnects.
ETABS_UNITS_KN_M_C = 6

# Gravity used to turn mass (ton) into weight (kN). ETABS itself uses 9.80665.
GRAVITY_G = 9.80665  # m/s²

# ----------------------------------------------------------------------------- load patterns / cases
# Auto-seismic load patterns. The wizard FINDS them by itself from ETABS (UBC 97 auto-seismic,
# X/Y direction flags, load type "Seismic" or "Seismic (Drift)"), whatever their names are.
# These names are only used to choose when ETABS has SEVERAL patterns of the same kind.
SEISMIC_PATTERN_X = "EX"
SEISMIC_PATTERN_Y = "EY"

# Drift-level seismic patterns, if the model has separate ones (leave "" if not).
DRIFT_PATTERN_X = "EX_DRIFT"
DRIFT_PATTERN_Y = "EY_DRIFT"

# Response spectrum load cases.
RS_CASE_X = "SpecX"
RS_CASE_Y = "SpecY"

# Scaled response spectrum combinations (one per direction, design and drift separate).
SCALED_RS_COMBO_DESIGN_X = "_SCALED_SPECX"
SCALED_RS_COMBO_DESIGN_Y = "_SCALED_SPECY"
SCALED_RS_COMBO_DRIFT_X = "_SCALED_SPECX_DRIFT"
SCALED_RS_COMBO_DRIFT_Y = "_SCALED_SPECY_DRIFT"

# Modal load case.
MODAL_CASE = "Modal"

# Name matching is NOT case sensitive ("specx" finds "SpecX").

# ----------------------------------------------------------------------------- ETABS table names
# ETABS v23 names. If ETABS cannot find a name, the extra names listed in TABLE_ALIASES are tried.
TABLE_ALIASES = {
    "Load Pattern Definitions - Auto Seismic - UBC 97": [
        "Auto Seismic - UBC 97",
        "Auto Seismic - UBC97",
    ],
    "Mass Source Definition": ["Mass Source Definitions"],
    "P-Delta Option Definition": ["P-Delta Options", "P-Delta Option Definitions"],
    "Diaphragm Max Over Avg Drifts": ["Diaphragm Max Over Average Drifts"],
}

# ----------------------------------------------------------------------------- user inputs
# Values the engineer types in the window. These are only the starting values.
DEFAULT_USER_INPUTS = {
    # Cracking stress used in the wall cracking check (step 10), in kPa (kN/m²).
    # Example: 0.62 * sqrt(28 MPa) = 3.28 MPa = 3280 kPa.
    "wall_cracking_stress_kPa": 3280.0,

    # Ct as typed in the ETABS auto-seismic pattern is in ft units (ETABS stores it that way).
    # True  -> convert to SI:  Ct_SI = Ct_ft / 0.3048**0.75   (0.020 ft -> 0.0488 SI)
    # False -> the value is already SI.
    "ct_is_in_ft_units": True,

    # Seismic zone (4 or 2). Zone 4 uses the 1.3·Ta cap and the 0.8·Z·Nv·I/R minimum.
    "seismic_zone": 4,

    # Structural system label, for the report only (R and Ω0 are read from / checked against ETABS).
    "structural_system": "Dual system",

    # Ground floor area A_B used in the redundancy factor ρ (step 9), m². None = not entered.
    "ground_floor_area_m2": None,

    # Loads you picked in the "Choose loads..." window, e.g. {"pattern_design_x": "EQX"}.
    # Empty = the wizard guesses everything. See step_00_preflight.LOAD_CHOICES for the keys.
    "load_selection": {},
}

# ----------------------------------------------------------------------------- checks
MODAL_MASS_MINIMUM = 0.90          # sum of mass participation, each direction
BASE_SHEAR_MATCH_TOLERANCE = 0.01  # ETABS vs hand calculation, 1 %
TORSION_IRREGULAR_RATIO = 1.2      # δmax / δavg above this = torsional irregularity (Table 208-10 Type 1)
CODE_MINIMUM_ECCENTRICITY = 0.05   # 5 % accidental eccentricity (NSCP 208.5.7 (verify), UBC 1630.6)
ECCENTRICITY_TOLERANCE = 1e-4      # ETABS Ecc Ratio may be this much below the required value
RS_SCALING_IRREGULAR = 1.00        # 100 % of static V (irregular) - code minimum
RS_SCALING_REGULAR = 0.90          # 90 % of static V allowed for regular structures
RS_SCALING_DEFAULT_TARGET = 1.00   # what the wizard checks against by default
RS_PERCENT_TOLERANCE = 0.05        # in % points: 99.95 % still counts as 100 %
PDELTA_THETA_LIMIT = 0.10          # stability coefficient θ limit

# Ca, Cv, Na, Nv typed in ETABS vs the code table value: within 0.5 % = the same.
SEISMIC_PARAMETER_MATCH_TOLERANCE = 0.005

# 0.7R factor detection: ratio = V_ETABS / V_static. If |ratio / 0.7R - 1| <= this, the load
# case (or scaled combination) is taken to include the 0.7R factor (used by nscp2015.looks_like_0_7R).
FACTOR_0_7R_TOLERANCE = 0.25

# Load combination factors within +/- this count as "the same" (step 11).
COMBO_FACTOR_TOLERANCE = 0.02

# ----------------------------------------------------------------------------- section cut sanity check
# A story is flagged "possible bad section cut" (etabs_tables.section_cut_problems) when:
#   - its story shear |V| is smaller than the story above by more than this fraction (0.1 %), or
SECTION_CUT_SHEAR_DROP = 0.001
#   - a LATERAL load case shows an axial force |P| bigger than this fraction of the story shear.
SECTION_CUT_AXIAL_LIMIT = 0.05

# ----------------------------------------------------------------------------- dead / live load names
# A load pattern is "dead type" if its name CONTAINS one of DEAD_LOAD_WORDS or STARTS WITH one of
# DEAD_LOAD_STARTS (not case sensitive). Same idea for live loads. Add your own names here.
DEAD_LOAD_WORDS = ["DEAD", "SDL"]
DEAD_LOAD_STARTS = ["SD", "SW", "SELF"]
LIVE_LOAD_WORDS = ["LIVE"]
LIVE_LOAD_STARTS = ["LL"]

# ----------------------------------------------------------------------------- files
# The program folder: where main.py is (or, for a compiled .exe, where the .exe is).
# log/ and output/ are always made there, wherever you start the program from.
if getattr(sys, "frozen", False):
    PROGRAM_FOLDER = os.path.dirname(os.path.abspath(sys.executable))
else:
    PROGRAM_FOLDER = os.path.dirname(os.path.abspath(__file__))

LOG_FILE = os.path.join(PROGRAM_FOLDER, "log", "wizard_log.txt")   # the old one is kept as wizard_log_previous.txt
OUTPUT_FOLDER = os.path.join(PROGRAM_FOLDER, "output")
