"""
test_nscp2015.py - checks every formula in nscp2015.py against a hand calculation.

Run:  python3 -m pytest -q tests
All numbers are MADE UP (small examples) except the "generic building" test at the end,
which is just a set of round numbers worked through the whole base-shear chain.
pytest.approx(x) means "equal to x within a tiny rounding tolerance".
"""

import pytest

import nscp2015


# ----------------------------------------------------------------------------- near-source factors

def test_na_source_a_table_points():
    assert nscp2015.na_near_source("A", 2.0) == pytest.approx(1.5)
    assert nscp2015.na_near_source("A", 5.0) == pytest.approx(1.2)
    assert nscp2015.na_near_source("A", 10.0) == pytest.approx(1.0)


def test_na_outside_table_uses_end_values():
    # closer than 2 km -> 1.5, farther than 10 km -> 1.0
    assert nscp2015.na_near_source("A", 0.5) == pytest.approx(1.5)
    assert nscp2015.na_near_source("A", 25.0) == pytest.approx(1.0)


def test_na_interpolation():
    # Source A, 3.8 km: 1.5 + (3.8-2)/(5-2) x (1.2-1.5) = 1.5 - 0.18 = 1.32
    assert nscp2015.na_near_source("A", 3.8) == pytest.approx(1.32)
    # Source B, 3.5 km: 1.3 + 0.5 x (1.0-1.3) = 1.15
    assert nscp2015.na_near_source("B", 3.5) == pytest.approx(1.15)
    # Source C is always 1.0; lower-case letter is accepted
    assert nscp2015.na_near_source("c", 1.0) == pytest.approx(1.0)


def test_nv_interpolation_and_ends():
    # Source A, 3.8 km: 2.0 + 0.6 x (1.6-2.0) = 1.76
    assert nscp2015.nv_near_source("A", 3.8) == pytest.approx(1.76)
    # Source A, 12.5 km: 1.2 + 0.5 x (1.0-1.2) = 1.1
    assert nscp2015.nv_near_source("A", 12.5) == pytest.approx(1.1)
    assert nscp2015.nv_near_source("A", 20.0) == pytest.approx(1.0)
    # Source B, 7.5 km: 1.2 + 0.5 x (1.0-1.2) = 1.1
    assert nscp2015.nv_near_source("B", 7.5) == pytest.approx(1.1)
    assert nscp2015.nv_near_source("B", 1.0) == pytest.approx(1.6)


def test_near_source_bad_input_raises():
    with pytest.raises(ValueError):
        nscp2015.na_near_source("D", 3.0)
    with pytest.raises(ValueError):
        nscp2015.nv_near_source("A", -1.0)


# ----------------------------------------------------------------------------- Ca, Cv

def test_ca_zone_4_uses_na():
    # SD, Z=0.4, Na=1.2 -> 0.44 x 1.2 = 0.528
    assert nscp2015.ca_coefficient("SD", 0.4, 1.2) == pytest.approx(0.528)


def test_ca_zone_2_ignores_na():
    # Zone 2, SC -> 0.24 whatever Na is
    assert nscp2015.ca_coefficient("SC", 0.2, 1.5) == pytest.approx(0.24)


def test_cv_zone_4_and_zone_2():
    # SE, Z=0.4, Nv=1.2 -> 0.96 x 1.2 = 1.152
    assert nscp2015.cv_coefficient("SE", 0.4, 1.2) == pytest.approx(1.152)
    assert nscp2015.cv_coefficient("sd", 0.2, 2.0) == pytest.approx(0.40)


def test_ca_cv_soil_sf_or_unknown_raises():
    with pytest.raises(ValueError):
        nscp2015.ca_coefficient("SF", 0.4, 1.0)
    with pytest.raises(ValueError):
        nscp2015.cv_coefficient("SX", 0.4, 1.0)
    with pytest.raises(ValueError):
        nscp2015.ca_coefficient("SD", 0.3, 1.0)       # Z must be 0.2 or 0.4


# ----------------------------------------------------------------------------- period

def test_ct_ft_to_si():
    # 0.020 / 0.3048^0.75 = 0.020 / 0.41022 = 0.04876 (NSCP table value 0.0488)
    assert nscp2015.ct_ft_to_si(0.020) == pytest.approx(0.04876, abs=1e-4)
    # 0.035 (steel MRF) -> 0.0853
    assert nscp2015.ct_ft_to_si(0.035) == pytest.approx(0.0853, abs=1e-4)


def test_period_method_a():
    # Ct 0.0731, hn 16 m: 16^0.75 = 8 -> 0.0731 x 8 = 0.5848 s
    assert nscp2015.period_method_a(0.0731, 16.0) == pytest.approx(0.5848)


def test_period_cap_zone_4_and_zone_2():
    assert nscp2015.period_cap(0.5, 4) == pytest.approx(0.65)   # 1.3 x 0.5
    assert nscp2015.period_cap(0.5, 2) == pytest.approx(0.70)   # 1.4 x 0.5


def test_design_period_cap_governs():
    # modal 1.0 s > cap 1.3 x 0.5 = 0.65 s -> 0.65
    assert nscp2015.design_period(1.0, 0.5, 4) == pytest.approx(0.65)


def test_design_period_modal_governs():
    # modal 0.6 s < cap 0.65 s -> 0.6
    assert nscp2015.design_period(0.6, 0.5, 4) == pytest.approx(0.6)


# ----------------------------------------------------------------------------- base shear

def test_base_shear_equations():
    # W = 10,000 kN, Cv 0.5, Ca 0.4, I 1.0, R 8.0, T 1.0, Z 0.4, Nv 1.0
    assert nscp2015.base_shear_eq_208_8(0.5, 1.0, 10000, 8.0, 1.0) == pytest.approx(625.0)  # 5000/8
    assert nscp2015.base_shear_eq_208_9(0.4, 1.0, 10000, 8.0) == pytest.approx(1250.0)      # 2.5x0.4x10000/8
    assert nscp2015.base_shear_eq_208_10(0.4, 1.0, 10000) == pytest.approx(440.0)           # 0.11x0.4x10000
    assert nscp2015.base_shear_eq_208_11(0.4, 1.0, 1.0, 10000, 8.0) == pytest.approx(400.0) # 0.8x0.4x10000/8


def test_design_base_shear_208_8_governs():
    # values from the test above: min(625, 1250) = 625 > 440, 400 -> 625 (208-8)
    result = nscp2015.design_base_shear(0.5, 0.4, 0.4, 1.0, 1.0, 8.0, 10000, 1.0, 4)
    assert result["V"] == pytest.approx(625.0)
    assert result["governing"] == "208-8"


def test_design_base_shear_208_9_governs():
    # short period T = 0.2 s: 208-8 = 5000/(8x0.2) = 3125 > 208-9 = 1250 -> 1250 (208-9)
    result = nscp2015.design_base_shear(0.5, 0.4, 0.4, 1.0, 1.0, 8.0, 10000, 0.2, 4)
    assert result["V"] == pytest.approx(1250.0)
    assert result["governing"] == "208-9"


def test_design_base_shear_208_10_governs():
    # T = 2.0 s: 208-8 = 312.5; 208-10 = 440; 208-11 = 400 -> 440 (208-10)
    result = nscp2015.design_base_shear(0.5, 0.4, 0.4, 1.0, 1.0, 8.0, 10000, 2.0, 4)
    assert result["V"] == pytest.approx(440.0)
    assert result["governing"] == "208-10"


def test_design_base_shear_208_11_governs():
    # Nv 1.5: 208-11 = 0.8x0.4x1.5x10000/8 = 600; T 2.0: 208-8 = 312.5; 208-10 = 440 -> 600
    result = nscp2015.design_base_shear(0.5, 0.4, 0.4, 1.5, 1.0, 8.0, 10000, 2.0, 4)
    assert result["V"] == pytest.approx(600.0)
    assert result["governing"] == "208-11"


def test_design_base_shear_zone_2_has_no_208_11():
    result = nscp2015.design_base_shear(0.5, 0.4, 0.2, 1.0, 1.0, 8.0, 10000, 2.0, 2)
    assert result["eq_208_11"] is None
    assert result["V"] == pytest.approx(440.0)          # 208-10 still applies


def test_drift_base_shear_ignores_208_10():
    # Zone 2, T 2.0: 208-8 = 312.5 is below 208-10 = 440, but 208-10 is not applied for drift
    result = nscp2015.drift_base_shear(0.5, 0.4, 0.2, 1.0, 1.0, 8.0, 10000, 2.0, 2)
    assert result["V"] == pytest.approx(312.5)
    assert result["governing"] == "208-8"
    assert result["eq_208_10"] is None


def test_drift_base_shear_still_applies_208_11():
    # Zone 4, T 2.0: 208-8 = 312.5 < 208-11 = 400 -> 400
    result = nscp2015.drift_base_shear(0.5, 0.4, 0.4, 1.0, 1.0, 8.0, 10000, 2.0, 4)
    assert result["V"] == pytest.approx(400.0)
    assert result["governing"] == "208-11"


def test_top_force_Ft():
    assert nscp2015.top_force_Ft(0.7, 1000) == 0.0                     # T <= 0.7 -> 0
    assert nscp2015.top_force_Ft(1.0, 1000) == pytest.approx(70.0)     # 0.07 x 1.0 x 1000
    assert nscp2015.top_force_Ft(4.0, 1000) == pytest.approx(250.0)    # 0.07x4x1000 = 280 > 250 cap


# ----------------------------------------------------------------------------- drift

def test_inelastic_drift_delta_M():
    # 0.7 x 8 x 0.005 = 0.028 m
    assert nscp2015.inelastic_drift_delta_M(0.005, 8.0) == pytest.approx(0.028)


def test_drift_limit_ratio():
    assert nscp2015.drift_limit_ratio(0.5) == 0.025
    assert nscp2015.drift_limit_ratio(0.7) == 0.020     # exactly 0.7 s -> 0.020
    assert nscp2015.drift_limit_ratio(1.5) == 0.020


# ----------------------------------------------------------------------------- torsion

def test_is_torsionally_irregular():
    assert nscp2015.is_torsionally_irregular(1.21) is True
    assert nscp2015.is_torsionally_irregular(1.20) is False    # must be MORE than 1.2


def test_Ax_normal_value():
    # (1.44 / (1.2 x 1.0))^2 = 1.2^2 = 1.44
    assert nscp2015.torsional_amplification_Ax(1.44, 1.0) == pytest.approx(1.44)


def test_Ax_clamps():
    # (1.1/1.2)^2 = 0.84 -> raised to 1.0 ; (3.0/1.2)^2 = 6.25 -> capped at 3.0
    assert nscp2015.torsional_amplification_Ax(1.1, 1.0) == 1.0
    assert nscp2015.torsional_amplification_Ax(3.0, 1.0) == 3.0
    assert nscp2015.torsional_amplification_Ax(0.5, 0.0) == 1.0     # no average movement


def test_required_eccentricity():
    assert nscp2015.required_eccentricity(1.0) == pytest.approx(0.05)
    assert nscp2015.required_eccentricity(1.44) == pytest.approx(0.072)


# ----------------------------------------------------------------------------- vertical irregularities

def test_soft_story():
    assert nscp2015.is_soft_story(65, 100, None) is True         # 65 < 70
    assert nscp2015.is_soft_story(75, 100, 100) is True          # 75 > 70 but < 80
    assert nscp2015.is_soft_story(85, 100, 100) is False
    assert nscp2015.is_soft_story(50, None, None) is False       # nothing above to compare


def test_mass_geometric_weak():
    assert nscp2015.is_mass_irregular(151, 100) is True
    assert nscp2015.is_mass_irregular(150, 100) is False
    assert nscp2015.is_geometric_irregular(13.5, 10) is True
    assert nscp2015.is_geometric_irregular(13.0, 10) is False
    assert nscp2015.is_weak_story(79, 100) is True
    assert nscp2015.is_weak_story(80, 100) is False


def test_drift_ratio_exception():
    assert nscp2015.drift_ratio_exception_applies(0.0013, 0.0010) is True    # = 1.3x -> ok
    assert nscp2015.drift_ratio_exception_applies(0.0014, 0.0010) is False


# ----------------------------------------------------------------------------- static or dynamic

def test_regular_low_building_static_allowed():
    required, reasons = nscp2015.dynamic_analysis_required(4, 40.0, 12, False, False, "SD", 1.0)
    assert required is False
    assert reasons == []


def test_tall_building_needs_dynamic():
    required, reasons = nscp2015.dynamic_analysis_required(4, 80.0, 25, False, False, "SD", 2.0)
    assert required is True
    assert len(reasons) == 1


def test_irregular_uses_AND_not_OR():
    # 4 stories but 24 m tall: within 5 stories, NOT within 20 m -> dynamic required.
    # (The old tool used OR, which wrongly allowed static here.)
    required, reasons = nscp2015.dynamic_analysis_required(4, 24.0, 4, True, False, "SD", 0.5)
    assert required is True
    # 6 stories, 18 m: within 20 m but NOT within 5 stories -> dynamic required.
    required, reasons = nscp2015.dynamic_analysis_required(4, 18.0, 6, True, False, "SD", 0.5)
    assert required is True
    # 5 stories, 18 m: both within -> static allowed.
    required, reasons = nscp2015.dynamic_analysis_required(4, 18.0, 5, True, False, "SD", 0.5)
    assert required is False


def test_vertical_irregularity_needs_dynamic():
    required, reasons = nscp2015.dynamic_analysis_required(4, 30.0, 8, True, True, "SD", 0.8)
    assert required is True
    assert "Vertical" in reasons[0]


def test_soil_sf_long_period_needs_dynamic():
    required, reasons = nscp2015.dynamic_analysis_required(4, 15.0, 4, False, False, "SF", 0.8)
    assert required is True
    required, reasons = nscp2015.dynamic_analysis_required(4, 15.0, 4, False, False, "SF", 0.6)
    assert required is False


# ----------------------------------------------------------------------------- RS scaling

def test_rs_factor_needed():
    # 1.0 x 1000 / 800 = 1.25 ; 0.9 x 1000 / 800 = 1.125
    assert nscp2015.rs_factor_needed(1000, 800, 1.0) == pytest.approx(1.25)
    assert nscp2015.rs_factor_needed(1000, 800, 0.9) == pytest.approx(1.125)
    with pytest.raises(ValueError):
        nscp2015.rs_factor_needed(1000, 0, 1.0)


def test_rs_percent_of_static():
    # 800 x 1.2 / 1000 = 0.96 (= 96%)
    assert nscp2015.rs_percent_of_static(800, 1.2, 1000) == pytest.approx(0.96)


# ----------------------------------------------------------------------------- P-delta

def test_pdelta_theta():
    # 50,000 x 0.012 / (2,000 x 3.0) = 600 / 6000 = 0.10
    assert nscp2015.pdelta_theta(50000, 0.012, 2000, 3.0) == pytest.approx(0.10)
    with pytest.raises(ValueError):
        nscp2015.pdelta_theta(50000, 0.012, 0, 3.0)


def test_pdelta_exempt():
    # limit 0.02 / 8 = 0.0025
    assert nscp2015.pdelta_exempt_zone_3_4(0.0025, 8.0) is True
    assert nscp2015.pdelta_exempt_zone_3_4(0.0026, 8.0) is False


# ----------------------------------------------------------------------------- redundancy, Ev

def test_redundancy_rho_in_range():
    # r_max 0.9, A 100 m²: 2 - 6.1/(0.9 x 10) = 2 - 0.67778 = 1.32222
    assert nscp2015.redundancy_rho(0.9, 100) == pytest.approx(1.32222, abs=1e-4)


def test_redundancy_rho_floor():
    # r_max 0.5, A 100 m²: 2 - 6.1/(0.5 x 10) = 2 - 1.22 = 0.78 -> raised to 1.0
    assert nscp2015.redundancy_rho(0.5, 100) == 1.0


def test_redundancy_rho_cap():
    # r_max 1.0, A 10000: 2 - 6.1/100 = 1.939 -> capped at 1.5
    assert nscp2015.redundancy_rho(1.0, 10000) == 1.5


def test_redundancy_rho_limit():
    assert nscp2015.redundancy_rho_limit("SMRF") == 1.25
    assert nscp2015.redundancy_rho_limit("Shear wall") == 1.5


def test_vertical_seismic_Ev():
    # 0.5 x 0.4 x 1.0 x 100 = 20
    assert nscp2015.vertical_seismic_Ev(0.4, 1.0, 100) == pytest.approx(20.0)


# ----------------------------------------------------------------------------- wall cracking

def test_cracking_stress_default():
    # 0.62 x sqrt(25) = 3.1 MPa = 3100 kPa
    assert nscp2015.cracking_stress_default_kPa(25) == pytest.approx(3100.0)


def test_wall_stress_compression_reduces_tension():
    # P = -2000 kN (compression), A = 2 m², M = 3000 kN-m, S = 1 m³
    # σ = -2000/2 + 3000/1 = -1000 + 3000 = 2000 kPa tension
    assert nscp2015.wall_extreme_tension_stress_kPa(-2000, 3000, 2.0, 1.0) == pytest.approx(2000.0)
    # moment sign does not matter (we want the worse edge)
    assert nscp2015.wall_extreme_tension_stress_kPa(-2000, -3000, 2.0, 1.0) == pytest.approx(2000.0)


def test_wall_stress_tension_adds():
    # P = +500 kN (tension): 500/1 + 1000/0.5 = 500 + 2000 = 2500 kPa
    assert nscp2015.wall_extreme_tension_stress_kPa(500, 1000, 1.0, 0.5) == pytest.approx(2500.0)


# ----------------------------------------------------------------------------- made-up building, full chain

def test_made_up_building_full_chain():
    # Zone 4, soil SB, source A at 3.8 km
    Na = nscp2015.na_near_source("A", 3.8)
    Nv = nscp2015.nv_near_source("A", 3.8)
    Ca = nscp2015.ca_coefficient("SB", 0.4, Na)            # 0.40 x 1.32 = 0.528
    Cv = nscp2015.cv_coefficient("SB", 0.4, Nv)            # 0.40 x 1.76 = 0.704
    assert Na == pytest.approx(1.32)
    assert Nv == pytest.approx(1.76)
    assert Ca == pytest.approx(0.528)
    assert Cv == pytest.approx(0.704)

    # Period: Ct = 0.0488 (SI, = 0.020 in ft form), hn = 36 m
    assert nscp2015.ct_ft_to_si(0.020) == pytest.approx(0.04876, abs=1e-4)
    Ta = nscp2015.period_method_a(0.0488, 36.0)            # 0.0488 x 36^0.75 = 0.71721
    assert Ta == pytest.approx(0.71721, abs=1e-5)
    T_cap = nscp2015.period_cap(Ta, 4)                     # 1.3 x 0.71721 = 0.93237
    assert T_cap == pytest.approx(0.93237, abs=1e-5)
    T_design = nscp2015.design_period(1.60, Ta, 4)         # modal 1.60 > cap -> cap governs
    assert T_design == pytest.approx(T_cap)

    # Design base shear, I 1.5, R 8.5, W 50,000 kN (made up)
    W = 50000.0
    design = nscp2015.design_base_shear(Cv, Ca, 0.4, Nv, 1.5, 8.5, W, T_design, 4)
    # 208-8  = 0.704 x 1.5 x 50000 / (8.5 x 0.93237) = 52800 / 7.92518 = 6662.3 kN
    assert design["eq_208_8"] == pytest.approx(6662.31, rel=1e-5)
    # 208-9  = 2.5 x 0.528 x 1.5 x 50000 / 8.5 = 99000 / 8.5 = 11647.06 kN
    assert design["eq_208_9"] == pytest.approx(11647.06, rel=1e-6)
    # 208-10 = 0.11 x 0.528 x 1.5 x 50000 = 4356.0 kN
    assert design["eq_208_10"] == pytest.approx(4356.0, rel=1e-6)
    # 208-11 = 0.8 x 0.4 x 1.76 x 1.5 x 50000 / 8.5 = 42240 / 8.5 = 4969.41 kN
    assert design["eq_208_11"] == pytest.approx(4969.41, rel=1e-6)
    assert design["governing"] == "208-8"

    # Drift base shear: modal T 1.60 (no cap), 208-10 not applied, 208-11 governs
    drift = nscp2015.drift_base_shear(Cv, Ca, 0.4, Nv, 1.5, 8.5, W, 1.60, 4)
    # 208-8 = 52800 / (8.5 x 1.60) = 52800 / 13.6 = 3882.35 kN < 208-11 = 4969.41 kN
    assert drift["eq_208_8"] == pytest.approx(3882.35, rel=1e-6)
    assert drift["V"] == pytest.approx(4969.41, rel=1e-6)
    assert drift["governing"] == "208-11"


# ----------------------------------------------------------------------------- new helpers (D1, D3, D4)

def test_displacement_at_5_percent_interpolates():
    # δ0 = 10, δe = 13 at e = 0.10 -> δ5 = 10 + 0.5 x 3 = 11.5
    assert nscp2015.displacement_at_5_percent(10.0, 13.0, 0.10) == pytest.approx(11.5)
    # e = 0.05 -> δ5 = δe
    assert nscp2015.displacement_at_5_percent(10.0, 13.0, 0.05) == pytest.approx(13.0)
    # e = 0.025 -> extrapolate: 10 + 2 x 3 = 16
    assert nscp2015.displacement_at_5_percent(10.0, 13.0, 0.025) == pytest.approx(16.0)


def test_displacement_at_5_percent_zero_eccentricity_raises():
    with pytest.raises(ValueError):
        nscp2015.displacement_at_5_percent(10.0, 13.0, 0.0)


def test_Ax_at_5_percent():
    # e = 0.10: δmax5 = 10 + 0.5 x 6 = 13, δavg5 = 10 + 0.5 x 2 = 11 -> (13/13.2)^2 = 0.97 -> 1.0
    assert nscp2015.torsional_amplification_Ax_at_5_percent(10, 10, 16, 12, 0.10) == 1.0
    # e = 0.05: δmax5 = 18, δavg5 = 12 -> (18 / 14.4)^2 = 1.5625
    assert nscp2015.torsional_amplification_Ax_at_5_percent(10, 10, 18, 12, 0.05) == pytest.approx(1.5625)


def test_looks_like_0_7R():
    # R 8.5 -> 0.7R = 5.95. Default tolerance settings.FACTOR_0_7R_TOLERANCE = 0.25
    assert nscp2015.looks_like_0_7R(5.95, 8.5) is True
    assert nscp2015.looks_like_0_7R(5.0, 8.5) is True        # 5.0 / 5.95 = 0.84
    assert nscp2015.looks_like_0_7R(1.0, 8.5) is False
    assert nscp2015.looks_like_0_7R(5.0, 8.5, tolerance=0.05) is False


def test_dynamic_required_height_75_m():
    required, reasons = nscp2015.dynamic_analysis_required(4, 74.0, 20, False, False, "SD", 1.5)
    assert required is False                                 # 74 m < 75 m, regular
    required, reasons = nscp2015.dynamic_analysis_required(4, 75.0, 20, False, False, "SD", 1.5)
    assert required is True
    assert "75 m" in reasons[0]


def test_rs_code_minimum_fraction():
    assert nscp2015.rs_code_minimum_fraction(True) == 1.0
    assert nscp2015.rs_code_minimum_fraction(False) == 0.9
