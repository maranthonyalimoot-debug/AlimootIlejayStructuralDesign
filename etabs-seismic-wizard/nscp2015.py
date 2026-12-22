"""
nscp2015.py - every NSCP 2015 Section 208 formula the wizard uses, as small "pure" functions.

"Pure" means: numbers in, number out. No ETABS, no tables, no files, no log.
(The only import is settings, for a few code constants such as the 1.2 torsion ratio.)
That makes each formula easy to test with a hand calculation (see tests/test_nscp2015.py).

Used by: the step files (step_03_seismic_parameters.py, step_04_base_shear.py,
step_05_irregularity.py, step_06_rs_scaling.py, step_07_drift.py, step_08_pdelta.py,
step_09_redundancy.py and the wall-cracking step).
ETABS tables read: none.
shared keys read/written: none.

Units: kN, m, s, kPa. Clause numbers are NSCP 2015 with the UBC-97 equivalent in brackets.
NSCP numbers marked "(verify)" should be checked against your copy of the code.
"""

import math

import settings

# ----------------------------------------------------------------------------- site coefficients

# Table 208-4 Near-source factor Na: (distance to source in km, Na)
NA_TABLE = {
    "A": [(2.0, 1.5), (5.0, 1.2), (10.0, 1.0)],
    "B": [(2.0, 1.3), (5.0, 1.0), (10.0, 1.0)],
    "C": [(2.0, 1.0), (5.0, 1.0), (10.0, 1.0)],
}

# Table 208-5 Near-source factor Nv: (distance to source in km, Nv)
NV_TABLE = {
    "A": [(2.0, 2.0), (5.0, 1.6), (10.0, 1.2), (15.0, 1.0)],
    "B": [(2.0, 1.6), (5.0, 1.2), (10.0, 1.0), (15.0, 1.0)],
    "C": [(2.0, 1.0), (5.0, 1.0), (10.0, 1.0), (15.0, 1.0)],
}

# Table 208-7 Seismic coefficient Ca. Zone 4 (Z = 0.4) values are multiplied by Na.
CA_ZONE_4_TIMES_NA = {"SA": 0.32, "SB": 0.40, "SC": 0.40, "SD": 0.44, "SE": 0.36}
CA_ZONE_2 = {"SA": 0.16, "SB": 0.20, "SC": 0.24, "SD": 0.28, "SE": 0.34}

# Table 208-8 Seismic coefficient Cv. Zone 4 (Z = 0.4) values are multiplied by Nv.
CV_ZONE_4_TIMES_NV = {"SA": 0.32, "SB": 0.40, "SC": 0.56, "SD": 0.64, "SE": 0.96}
CV_ZONE_2 = {"SA": 0.16, "SB": 0.20, "SC": 0.32, "SD": 0.40, "SE": 0.64}


def _interpolate(distance_km, table_points):
    """Straight-line interpolation in a list of (distance, factor) points.
    Closer than the first point -> first factor. Farther than the last point -> last factor."""
    if distance_km <= table_points[0][0]:
        return table_points[0][1]
    if distance_km >= table_points[-1][0]:
        return table_points[-1][1]
    for index in range(len(table_points) - 1):
        distance_1, factor_1 = table_points[index]
        distance_2, factor_2 = table_points[index + 1]
        if distance_1 <= distance_km <= distance_2:
            fraction = (distance_km - distance_1) / (distance_2 - distance_1)
            return factor_1 + fraction * (factor_2 - factor_1)
    return table_points[-1][1]   # not reached, kept so the function always returns a number


def _check_source_and_distance(source_type, distance_km):
    """Return the source type in capitals, or raise ValueError with a clear message."""
    source = str(source_type).strip().upper()
    if source not in NA_TABLE:
        raise ValueError(f"Seismic source type '{source_type}' is not A, B or C. "
                         "Enter the source type from Table 208-6.")
    if distance_km < 0:
        raise ValueError(f"Distance to the seismic source is {distance_km} km. "
                         "Enter the closest distance in km (0 or more).")
    return source


def na_near_source(source_type, distance_km):
    """Near-source factor Na. NSCP Table 208-4 (UBC Table 16-S). Linear interpolation.

    Source A: <=2 km 1.5, 5 km 1.2, >=10 km 1.0.  Source B: 1.3, 1.0, 1.0.  Source C: 1.0.
    Only used in Zone 4. Note: Na need not exceed 1.1 for some regular structures
    (NSCP 208.4.4.4 (verify), UBC 1629.4.2) - the engineer decides that.
    Example: na_near_source("A", 3.8) -> 1.32
    """
    source = _check_source_and_distance(source_type, distance_km)
    return _interpolate(distance_km, NA_TABLE[source])


def nv_near_source(source_type, distance_km):
    """Near-source factor Nv. NSCP Table 208-5 (UBC Table 16-T). Linear interpolation.

    Source A: <=2 km 2.0, 5 km 1.6, 10 km 1.2, >=15 km 1.0.  Source B: 1.6, 1.2, 1.0, 1.0.
    Source C: 1.0.  Only used in Zone 4.
    Example: nv_near_source("A", 3.8) -> 1.76
    """
    source = _check_source_and_distance(source_type, distance_km)
    return _interpolate(distance_km, NV_TABLE[source])


def _zone_table(Z, zone_4_table, zone_2_table, soil_type, coefficient_name):
    """Pick the table row for this zone factor and soil type. Returns (value, is_zone_4)."""
    soil = str(soil_type).strip().upper()
    if soil == "SF":
        raise ValueError(f"Soil type SF needs a site-specific study; {coefficient_name} "
                         "cannot be taken from the table. Enter the site-specific value.")
    if abs(Z - 0.4) < 1e-6:
        table, is_zone_4 = zone_4_table, True
    elif abs(Z - 0.2) < 1e-6:
        table, is_zone_4 = zone_2_table, False
    else:
        raise ValueError(f"Zone factor Z = {Z} is not 0.4 (Zone 4) or 0.2 (Zone 2). "
                         "The Philippines uses only these two values (Table 208-3).")
    if soil not in table:
        raise ValueError(f"Soil type '{soil_type}' is not SA, SB, SC, SD or SE. "
                         "Enter the soil profile type from Table 208-2.")
    return table[soil], is_zone_4


def ca_coefficient(soil_type, Z, Na):
    """Seismic coefficient Ca. NSCP Table 208-7 (UBC Table 16-Q).

    Z = 0.4: SA 0.32Na, SB 0.40Na, SC 0.40Na, SD 0.44Na, SE 0.36Na.
    Z = 0.2: SA 0.16, SB 0.20, SC 0.24, SD 0.28, SE 0.34 (Na not used).
    Example: ca_coefficient("SB", 0.4, 1.32) -> 0.528
    """
    value, is_zone_4 = _zone_table(Z, CA_ZONE_4_TIMES_NA, CA_ZONE_2, soil_type, "Ca")
    if is_zone_4:
        return value * Na
    return value


def cv_coefficient(soil_type, Z, Nv):
    """Seismic coefficient Cv. NSCP Table 208-8 (UBC Table 16-R).

    Z = 0.4: SA 0.32Nv, SB 0.40Nv, SC 0.56Nv, SD 0.64Nv, SE 0.96Nv.
    Z = 0.2: SA 0.16, SB 0.20, SC 0.32, SD 0.40, SE 0.64 (Nv not used).
    Example: cv_coefficient("SB", 0.4, 1.76) -> 0.704
    """
    value, is_zone_4 = _zone_table(Z, CV_ZONE_4_TIMES_NV, CV_ZONE_2, soil_type, "Cv")
    if is_zone_4:
        return value * Nv
    return value


# ----------------------------------------------------------------------------- period

def ct_ft_to_si(ct_ft):
    """Convert Ct from the feet form (T = Ct hn^0.75, hn in ft) to the SI form (hn in m).

    Ct_SI = Ct_ft / 0.3048^0.75, because hn_ft = hn_m / 0.3048.
    Example: ct_ft_to_si(0.020) -> 0.04876 (NSCP rounds this to 0.0488)
    """
    return ct_ft / 0.3048 ** 0.75


def period_method_a(Ct_SI, hn_m):
    """Approximate period, Method A.  T = Ct * hn^(3/4)   # NSCP Eq. 208-12 (UBC Eq. 30-8)

    Ct (SI): 0.0853 steel moment frames, 0.0731 concrete moment frames and EBF,
    0.0488 all other buildings.  hn = height above the seismic base, m.  Returns s.
    Example: period_method_a(0.0488, 36.0) -> 0.7172 s
    """
    return Ct_SI * hn_m ** 0.75


def period_cap(Ta, zone):
    """Upper limit on the period used for base shear, NSCP 208.5.2.2 item 2 (verify)
    (UBC 1630.2.2 item 2): Method B T may not exceed Method A T by more than
    30% in Zone 4 or 40% in Zone 2.
    Example: period_cap(0.7172, 4) -> 0.9324 s
    """
    if zone == 4:
        return 1.3 * Ta
    return 1.4 * Ta


def design_period(T_modal, Ta, zone):
    """Period used for the design base shear: the modal (Method B) period, but not more than
    the cap.  T = min(T_modal, 1.3 Ta (Zone 4) or 1.4 Ta (Zone 2)).
    Example: design_period(1.20, 0.7172, 4) -> 0.9324 s (cap governs)
    """
    return min(T_modal, period_cap(Ta, zone))


# ----------------------------------------------------------------------------- base shear

def base_shear_eq_208_8(Cv, I, W, R, T):
    """V = Cv I W / (R T)   # NSCP Eq. 208-8 (UBC Eq. 30-4). W in kN, T in s, returns kN.
    Example: base_shear_eq_208_8(0.704, 1.5, 1000, 8.5, 1.0) -> 124.24 kN
    """
    return Cv * I * W / (R * T)


def base_shear_eq_208_9(Ca, I, W, R):
    """Vmax = 2.5 Ca I W / R   # NSCP Eq. 208-9 (UBC Eq. 30-5). Upper limit, kN.
    Example: base_shear_eq_208_9(0.528, 1.5, 1000, 8.5) -> 232.94 kN
    """
    return 2.5 * Ca * I * W / R


def base_shear_eq_208_10(Ca, I, W):
    """Vmin = 0.11 Ca I W   # NSCP Eq. 208-10 (UBC Eq. 30-6). Lower limit, kN.
    Example: base_shear_eq_208_10(0.528, 1.5, 1000) -> 87.12 kN
    """
    return 0.11 * Ca * I * W


def base_shear_eq_208_11(Z, Nv, I, W, R):
    """Vmin (Zone 4 only) = 0.8 Z Nv I W / R   # NSCP Eq. 208-11 (UBC Eq. 30-7). kN.
    Example: base_shear_eq_208_11(0.4, 1.76, 1.5, 1000, 8.5) -> 99.39 kN
    """
    return 0.8 * Z * Nv * I * W / R


def _pick_governing(eq_208_8, eq_208_9, eq_208_10, eq_208_11):
    """Apply the limits in code order. A limit given as None is not applied.
    Returns (V, name of the governing equation)."""
    V, governing = eq_208_8, "208-8"
    if eq_208_9 < V:                         # not more than the upper limit 208-9
        V, governing = eq_208_9, "208-9"
    if eq_208_10 is not None and eq_208_10 > V:   # not less than 208-10
        V, governing = eq_208_10, "208-10"
    if eq_208_11 is not None and eq_208_11 > V:   # Zone 4: not less than 208-11
        V, governing = eq_208_11, "208-11"
    return V, governing


def design_base_shear(Cv, Ca, Z, Nv, I, R, W, T, zone):
    """Static design base shear, NSCP 208.5.2.1 (verify) (UBC 1630.2.1).

    V = min(Eq. 208-8, Eq. 208-9), then not less than Eq. 208-10,
    and in Zone 4 not less than Eq. 208-11.  T should be the capped design period.
    Returns dict: V, governing ("208-8" ...), eq_208_8, eq_208_9, eq_208_10,
    eq_208_11 (None when zone != 4). All kN.
    Example: design_base_shear(0.704, 0.528, 0.4, 1.76, 1.5, 8.5, 1000, 0.9324, 4)["V"] -> 133.25
    """
    eq_208_8 = base_shear_eq_208_8(Cv, I, W, R, T)
    eq_208_9 = base_shear_eq_208_9(Ca, I, W, R)
    eq_208_10 = base_shear_eq_208_10(Ca, I, W)
    eq_208_11 = None
    if zone == 4:
        eq_208_11 = base_shear_eq_208_11(Z, Nv, I, W, R)
    V, governing = _pick_governing(eq_208_8, eq_208_9, eq_208_10, eq_208_11)
    return {"V": V, "governing": governing, "eq_208_8": eq_208_8, "eq_208_9": eq_208_9,
            "eq_208_10": eq_208_10, "eq_208_11": eq_208_11}


def drift_base_shear(Cv, Ca, Z, Nv, I, R, W, T, zone):
    """Base shear for DRIFT, NSCP 208.5.9.3 (verify) (UBC 1630.10.3).

    For drift the code lets you ignore the minimum of Eq. 208-10 and use the period
    WITHOUT the 30%/40% cap (pass the modal T). Eq. 208-11 still applies in Zone 4.
    Same dict as design_base_shear; eq_208_10 is None (not applied).
    Example: drift_base_shear(0.704, 0.528, 0.4, 1.76, 1.5, 8.5, 1000, 1.60, 4)["governing"] -> "208-11"
    """
    eq_208_8 = base_shear_eq_208_8(Cv, I, W, R, T)
    eq_208_9 = base_shear_eq_208_9(Ca, I, W, R)
    eq_208_11 = None
    if zone == 4:
        eq_208_11 = base_shear_eq_208_11(Z, Nv, I, W, R)
    V, governing = _pick_governing(eq_208_8, eq_208_9, None, eq_208_11)
    return {"V": V, "governing": governing, "eq_208_8": eq_208_8, "eq_208_9": eq_208_9,
            "eq_208_10": None, "eq_208_11": eq_208_11}


def top_force_Ft(T, V):
    """Concentrated force at the top.  Ft = 0.07 T V <= 0.25 V; Ft = 0 when T <= 0.7 s.
    NSCP Eq. 208-15 (verify) (UBC Eq. 30-14). Returns kN.
    Example: top_force_Ft(1.0, 1000) -> 70.0 kN
    """
    if T <= 0.7:
        return 0.0
    return min(0.07 * T * V, 0.25 * V)


# ----------------------------------------------------------------------------- drift

def inelastic_drift_delta_M(delta_S, R):
    """Maximum inelastic response displacement.  ΔM = 0.7 R ΔS
    NSCP Eq. 208-17 (verify) (UBC Eq. 30-17). ΔS = elastic drift from the design forces, m.
    Example: inelastic_drift_delta_M(0.004, 8.5) -> 0.0238 m
    """
    return 0.7 * R * delta_S


def drift_limit_ratio(T):
    """Allowed ΔM / story height. NSCP 208.5.10.2 (verify) (UBC 1630.10.2):
    0.025 when T < 0.7 s, 0.020 when T >= 0.7 s.
    Example: drift_limit_ratio(1.2) -> 0.020
    """
    if T < 0.7:
        return 0.025
    return 0.020


# ----------------------------------------------------------------------------- torsion / irregularity

def is_torsionally_irregular(max_over_avg_ratio):
    """Plan irregularity Type 1 (torsional), NSCP Table 208-10 (UBC Table 16-M):
    max story drift at one end > 1.2 x average of the two ends (settings.TORSION_IRREGULAR_RATIO).
    Example: is_torsionally_irregular(1.25) -> True
    """
    return max_over_avg_ratio > settings.TORSION_IRREGULAR_RATIO


def torsional_amplification_Ax(delta_max, delta_avg):
    """Torsional amplification factor.  Ax = (δmax / (1.2 δavg))^2, 1.0 <= Ax <= 3.0
    NSCP Eq. 208-18 (verify) (UBC Eq. 30-16; ASCE 7-16 12.8.4.3).
    Use displacements WITH 5% accidental eccentricity (the code checks torsional irregularity
    "including accidental torsion", UBC Table 16-M Type 1), taken with Ax = 1 (no iteration).
    If the model eccentricity is not 5%, first convert the displacements with
    displacement_at_5_percent() (or use torsional_amplification_Ax_at_5_percent()).
    The code only gives the 3.0 upper limit; below 1.0 there is no amplification, so 1.0.
    Example: torsional_amplification_Ax(1.5, 1.0) -> 1.5625
    """
    if delta_avg <= 0:
        return 1.0                    # no movement -> nothing to amplify
    ratio_limit = settings.TORSION_IRREGULAR_RATIO                 # 1.2
    Ax = (delta_max / (ratio_limit * delta_avg)) ** 2
    return min(max(Ax, 1.0), 3.0)


def required_eccentricity(Ax):
    """Accidental eccentricity as a fraction of the building dimension: 0.05 x Ax.
    NSCP 208.5.7 (verify) (UBC 1630.6).
    Example: required_eccentricity(1.5625) -> 0.078125
    """
    return settings.CODE_MINIMUM_ECCENTRICITY * Ax


def displacement_at_5_percent(displacement_no_e, displacement_with_e, eccentricity_model):
    """
    Displacement the model WOULD give with exactly 5% accidental eccentricity.

    ETABS gives the displacement with no eccentricity (step "no e") and with the model's own
    eccentricity e_model (step "+e" or "-e"). Displacements are linear in the eccentricity, so:
        δ_5 = δ_0 + (0.05 / e_model) x (δ_e - δ_0)
    (Lead decision D1: Ax is computed on the 5% basis, Ax = 1, no iteration.)
    Use it for both δmax and δavg of a story, then call torsional_amplification_Ax(δmax_5, δavg_5).
    If e_model is 0.05 the result is simply δ_e.
    Example: displacement_at_5_percent(10.0, 13.0, 0.10) -> 11.5   (10 + 0.5 x 3)
    """
    if eccentricity_model <= 0:
        raise ValueError("The model eccentricity (Ecc Ratio) is zero, so the 5% displacement "
                         "cannot be found. Set the Ecc Ratio in the auto-seismic load pattern.")
    target = settings.CODE_MINIMUM_ECCENTRICITY                     # 0.05
    return displacement_no_e + (target / eccentricity_model) * (displacement_with_e - displacement_no_e)


def torsional_amplification_Ax_at_5_percent(max_no_e, avg_no_e, max_with_e, avg_with_e,
                                            eccentricity_model):
    """
    Ax of one story and one eccentricity step (+e or -e), on the 5% basis:
        δmax_5 = displacement_at_5_percent(δmax_0, δmax_e, e_model)
        δavg_5 = displacement_at_5_percent(δavg_0, δavg_e, e_model)
        Ax     = (δmax_5 / (1.2 δavg_5))^2, 1.0 <= Ax <= 3.0      # NSCP Eq. 208-18 (verify)
    Example: torsional_amplification_Ax_at_5_percent(10, 10, 16, 12, 0.10) -> 1.0
             (δmax_5 = 13, δavg_5 = 11, (13 / 13.2)^2 = 0.97 -> 1.0)
    """
    max_5 = displacement_at_5_percent(max_no_e, max_with_e, eccentricity_model)
    avg_5 = displacement_at_5_percent(avg_no_e, avg_with_e, eccentricity_model)
    return torsional_amplification_Ax(max_5, avg_5)


def is_soft_story(k, k_above, k_avg_3_above):
    """Vertical irregularity Type 1 (stiffness - soft story), NSCP Table 208-9 (UBC Table 16-L):
    stiffness < 70% of the story above, or < 80% of the average of the three stories above.
    Pass None for a value that does not exist (top stories).
    Example: is_soft_story(60, 100, None) -> True
    """
    if k_above is not None and k < 0.70 * k_above:
        return True
    if k_avg_3_above is not None and k < 0.80 * k_avg_3_above:
        return True
    return False


def is_mass_irregular(mass, mass_adjacent):
    """Vertical irregularity Type 2 (weight/mass), NSCP Table 208-9: mass > 150% of an adjacent
    story. A roof lighter than the floor below is not considered (the caller skips the roof).
    Example: is_mass_irregular(160, 100) -> True
    """
    return mass > 1.5 * mass_adjacent


def is_geometric_irregular(width, width_adjacent):
    """Vertical irregularity Type 3 (vertical geometric), NSCP Table 208-9: horizontal
    dimension of the lateral system > 130% of that in an adjacent story.
    Example: is_geometric_irregular(14, 10) -> True
    """
    return width > 1.3 * width_adjacent


def is_weak_story(strength, strength_above):
    """Vertical irregularity Type 5 (discontinuity in capacity - weak story), NSCP Table 208-9:
    story strength < 80% of the story above.
    Example: is_weak_story(70, 100) -> True
    """
    return strength < 0.80 * strength_above


def drift_ratio_exception_applies(drift_ratio, drift_ratio_above):
    """NSCP 208.4.5.3 Exception 1 (verify) (UBC 1629.5.3 Exception 1): a structure need not be
    considered vertically irregular Type 1 or 2 when no story drift ratio is greater than
    1.3 x the story drift ratio of the story above. (The top two stories need not be checked;
    the caller handles that.)  Returns True when THIS story satisfies the exception.
    Example: drift_ratio_exception_applies(0.0012, 0.0010) -> True
    """
    return drift_ratio <= 1.3 * drift_ratio_above


# The limits below are in the code in feet; NSCP uses the metric values.
# NSCP 2015 208.4.8.3 (verify) uses 75 m (UBC 240 ft = 73 m). Lead decision D4: 75 m.
HEIGHT_DYNAMIC_REQUIRED_M = 75.0
HEIGHT_IRREGULAR_STATIC_M = 20.0      # 65 ft
STORIES_IRREGULAR_STATIC = 5


def dynamic_analysis_required(zone, hn_m, number_of_stories, is_irregular,
                              has_vertical_type_1_2_3, soil_type, T):
    """Is the dynamic lateral-force procedure required? NSCP 208.4.8.3 / 208.4.8.4 (verify)
    (UBC 1629.8.3 / 1629.8.4). Returns (True/False, list of reasons).

    Reading used (UBC text):
      - Static is allowed for regular structures under 75 m, and for irregular structures
        of not more than 5 stories AND not more than 20 m (1629.8.3 item 3).
      - Dynamic is required for: hn >= 75 m; vertical irregularity Type 1, 2 or 3 (and any
        irregular structure) unless it is within the 5-story AND 20-m limit; soil SF with T > 0.7 s.
    The same rules are used for Zone 2 and Zone 4 (the Zone 2, occupancy 4/5 relief is not applied).
    Example: dynamic_analysis_required(4, 18, 6, True, False, "SD", 0.6) -> (True, [...])
    """
    reasons = []
    small_building = number_of_stories <= STORIES_IRREGULAR_STATIC and hn_m <= HEIGHT_IRREGULAR_STATIC_M
    if hn_m >= HEIGHT_DYNAMIC_REQUIRED_M:
        reasons.append(f"Height hn = {hn_m:.2f} m is {HEIGHT_DYNAMIC_REQUIRED_M:.0f} m or more "
                       "(NSCP 208.4.8.3 (verify)).")
    if has_vertical_type_1_2_3 and not small_building:
        reasons.append("Vertical irregularity Type 1, 2 or 3, and the building is over "
                       "5 stories or over 20 m.")
    elif is_irregular and not small_building:
        reasons.append("Irregular structure over 5 stories or over 20 m "
                       f"({number_of_stories} stories, {hn_m:.2f} m).")
    if str(soil_type).strip().upper() == "SF" and T > 0.7:
        reasons.append(f"Soil type SF with period T = {T:.3f} s > 0.7 s.")
    return len(reasons) > 0, reasons


# ----------------------------------------------------------------------------- response spectrum scaling

def rs_code_minimum_fraction(is_irregular):
    """Code minimum share of the static base shear for the scaled RS base shear,
    NSCP 208.5.4.5 (verify) (UBC 1631.5.4): 100% for irregular structures
    (settings.RS_SCALING_IRREGULAR), 90% for regular structures (settings.RS_SCALING_REGULAR).
    Returned as a fraction. Using 100% for a regular building is the engineer's choice
    (settings.RS_SCALING_DEFAULT_TARGET).
    Example: rs_code_minimum_fraction(True) -> 1.0;  rs_code_minimum_fraction(False) -> 0.9
    """
    if is_irregular:
        return settings.RS_SCALING_IRREGULAR
    return settings.RS_SCALING_REGULAR


def rs_factor_needed(V_static, V_rs, target_fraction):
    """Scale factor that brings the RS base shear up to the target share of the static V.
    factor = target_fraction x V_static / V_rs.  NSCP 208.5.4.5 (verify) (UBC 1631.5.4):
    100% for irregular structures; 90% allowed for regular structures (engineer decides).
    Example: rs_factor_needed(1000, 800, 1.0) -> 1.25
    """
    if V_rs <= 0:
        raise ValueError("Response spectrum base shear is zero. Run the analysis and check that "
                         "the RS case has a spectrum function and scale factor.")
    return target_fraction * V_static / V_rs


def rs_percent_of_static(V_rs, factor_now, V_static):
    """Share of the static base shear reached by the scaled RS case, as a FRACTION
    (0.95 = 95%; multiply by 100 to show %).  = V_rs x factor_now / V_static
    Example: rs_percent_of_static(800, 1.2, 1000) -> 0.96
    """
    if V_static <= 0:
        raise ValueError("Static base shear is zero. Check the auto-seismic load pattern.")
    return V_rs * factor_now / V_static


def looks_like_0_7R(ratio, R, tolerance=None):
    """
    Does a load case / combination already include the 0.7R factor used for drift?

    Some engineers multiply the drift-level seismic case (or the scaled RS drift combination) by
    0.7R, so ETABS displacements are directly ΔM. Then  V_ETABS / V_static ≈ 0.7R.
        ratio = V_ETABS / V_static_drift        (for an RS drift combo: factor_now x V_RS / V_static_drift)
    Returns True when |ratio / (0.7 R) - 1| <= tolerance (default settings.FACTOR_0_7R_TOLERANCE).
    ΔM = 0.7 R ΔS   # NSCP Eq. 208-17 (verify) (UBC Eq. 30-17)
    Example: looks_like_0_7R(5.6, 8.5) -> True   (0.7 x 8.5 = 5.95; 5.6 / 5.95 = 0.94)
             looks_like_0_7R(1.0, 8.5) -> False
    """
    if tolerance is None:
        tolerance = settings.FACTOR_0_7R_TOLERANCE
    factor_0_7R = 0.7 * R
    if factor_0_7R <= 0:
        return False
    return abs(ratio / factor_0_7R - 1.0) <= tolerance


# ----------------------------------------------------------------------------- P-delta

def pdelta_theta(P_kN, story_drift_m, V_kN, story_height_m):
    """Stability coefficient (secondary / primary moment).  θ = Px Δ / (Vx hsx)
    NSCP 208.5.1.3 (verify) (UBC 1630.1.3). P-delta need not be considered when θ <= 0.10.
    Px = total unfactored dead + floor live load AT AND ABOVE level x, kN.
    Δ = design-level ELASTIC story drift ΔS of that story (from the design seismic forces,
    not ΔM) - this is our reading of "the seismic drift in that story"; verify with your practice.
    Example: pdelta_theta(50000, 0.01, 2000, 3.0) -> 0.0833
    """
    if V_kN <= 0 or story_height_m <= 0:
        raise ValueError("Story shear and story height must be more than zero to compute θ. "
                         "Check the Story Forces table and the story heights.")
    return P_kN * story_drift_m / (V_kN * story_height_m)


def pdelta_exempt_zone_3_4(drift_ratio, R):
    """In Zones 3 and 4, P-delta need not be evaluated when the story drift ratio <= 0.02 / R.
    NSCP 208.5.1.3 (verify) (UBC 1630.1.3). drift_ratio = ΔS / story height (elastic).
    Example: pdelta_exempt_zone_3_4(0.002, 8.5) -> True   (limit 0.00235)
    """
    return drift_ratio <= 0.02 / R


# ----------------------------------------------------------------------------- redundancy / loads

def redundancy_rho(r_max, ground_floor_area_m2):
    """Reliability/redundancy factor.  ρ = 2 - 6.1 / (rmax sqrt(AB)), 1.0 <= ρ <= 1.5
    NSCP Eq. 208-3 (verify) (UBC Eq. 30-3, which has 20 with AB in ft²; 20/3.281 = 6.1 in m²).
    r_max = largest element-to-story shear ratio (fraction), AB = ground floor area, m².
    Example: redundancy_rho(0.25, 400) -> 1.0   (2 - 6.1/5 = 0.78, raised to 1.0)
    """
    if r_max <= 0 or ground_floor_area_m2 <= 0:
        raise ValueError("r_max and the ground floor area must be more than zero to compute ρ.")
    rho = 2.0 - 6.1 / (r_max * math.sqrt(ground_floor_area_m2))
    return min(max(rho, 1.0), 1.5)


def redundancy_rho_limit(system):
    """Upper value of ρ for the lateral system, NSCP 208.5.1.1 (verify) (UBC 1630.1.1).

    SMRF (Zone 4): ρ <= 1.25 is a REQUIREMENT - the frame must be laid out (enough bays) so that
    the computed ρ does not exceed 1.25. A larger ρ is a FAIL, not something to clamp to 1.25.
    Other systems: ρ need not be taken more than 1.5 (redundancy_rho already caps it at 1.5).
    Dual systems: r_i may be taken as 80% of the value calculated (0.8 r_i) - the caller NOTEs it.
    Example: redundancy_rho_limit("SMRF") -> 1.25
    """
    if "SMRF" in str(system).upper():
        return 1.25
    return 1.5


def vertical_seismic_Ev(Ca, I, D):
    """Vertical earthquake load effect.  Ev = 0.5 Ca I D   # NSCP 208.5.1.1 (verify) (UBC 1630.1.1)
    D = dead load effect (kN, kN-m, ...). Returns the same unit as D.
    Example: vertical_seismic_Ev(0.528, 1.5, 100) -> 39.6
    """
    return 0.5 * Ca * I * D


# ----------------------------------------------------------------------------- wall cracking

def cracking_stress_default_kPa(fc_MPa):
    """Suggested concrete cracking (rupture) stress.  fr = 0.62 sqrt(f'c)  (MPa)
    NSCP 419.2.3.1 (verify) (ACI 318-14 Eq. 19.2.3.1, λ = 1.0). Returned in kPa.
    Example: cracking_stress_default_kPa(28) -> 3280.7 kPa
    """
    return 0.62 * math.sqrt(fc_MPa) * 1000.0


def wall_extreme_tension_stress_kPa(P_kN, M_kNm, area_m2, section_modulus_m3):
    """Largest tension stress at the wall edge.  σ = P/A + |M|/S   (kPa)

    SIGN CONVENTION: P is the ETABS pier axial force as read - NEGATIVE in compression,
    positive in tension. The result is TENSION POSITIVE: compression (P < 0) lowers it.
    A positive result larger than the cracking stress means the wall edge likely cracks.
    Example: wall_extreme_tension_stress_kPa(-1000, 500, 1.0, 0.5) -> 0.0 kPa  (-1000 + 1000)
    """
    if area_m2 <= 0 or section_modulus_m3 <= 0:
        raise ValueError("Pier area and section modulus must be more than zero. "
                         "Check the Pier Section Properties table.")
    axial_stress_kPa = P_kN / area_m2                  # negative = compression
    bending_stress_kPa = abs(M_kNm) / section_modulus_m3
    return axial_stress_kPa + bending_stress_kPa
