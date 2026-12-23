// Nscp2015Tests.cs - checks every formula in Nscp2015.cs against a hand calculation.
// Port of tests/test_nscp2015.py (same tests, same numbers).
//
// All numbers are MADE UP (small examples) except the "made-up building" test at the end, which
// is just a set of round numbers worked through the whole base-shear chain.
// Approx.Equal(x, y) means "y equals x within a tiny rounding tolerance" (see Approx.cs).

namespace SeismicWizard.Tests;

public class Nscp2015Tests
{
    // ================================================================= near-source factors
    [Fact]
    public void Na_source_A_table_points()
    {
        Approx.Equal(1.5, Nscp2015.NaNearSource("A", 2.0));
        Approx.Equal(1.2, Nscp2015.NaNearSource("A", 5.0));
        Approx.Equal(1.0, Nscp2015.NaNearSource("A", 10.0));
    }

    [Fact]
    public void Na_outside_table_uses_end_values()
    {
        // closer than 2 km -> 1.5, farther than 10 km -> 1.0
        Approx.Equal(1.5, Nscp2015.NaNearSource("A", 0.5));
        Approx.Equal(1.0, Nscp2015.NaNearSource("A", 25.0));
    }

    [Fact]
    public void Na_interpolation()
    {
        // Source A, 3.8 km: 1.5 + (3.8-2)/(5-2) x (1.2-1.5) = 1.5 - 0.18 = 1.32
        Approx.Equal(1.32, Nscp2015.NaNearSource("A", 3.8));
        // Source B, 3.5 km: 1.3 + 0.5 x (1.0-1.3) = 1.15
        Approx.Equal(1.15, Nscp2015.NaNearSource("B", 3.5));
        // Source C is always 1.0; lower-case letter is accepted
        Approx.Equal(1.0, Nscp2015.NaNearSource("c", 1.0));
    }

    [Fact]
    public void Nv_interpolation_and_ends()
    {
        // Source A, 3.8 km: 2.0 + 0.6 x (1.6-2.0) = 1.76
        Approx.Equal(1.76, Nscp2015.NvNearSource("A", 3.8));
        // Source A, 12.5 km: 1.2 + 0.5 x (1.0-1.2) = 1.1
        Approx.Equal(1.1, Nscp2015.NvNearSource("A", 12.5));
        Approx.Equal(1.0, Nscp2015.NvNearSource("A", 20.0));
        // Source B, 7.5 km: 1.2 + 0.5 x (1.0-1.2) = 1.1
        Approx.Equal(1.1, Nscp2015.NvNearSource("B", 7.5));
        Approx.Equal(1.6, Nscp2015.NvNearSource("B", 1.0));
    }

    [Fact]
    public void Near_source_bad_input_throws()
    {
        Assert.Throws<ArgumentException>(() => Nscp2015.NaNearSource("D", 3.0));
        Assert.Throws<ArgumentException>(() => Nscp2015.NvNearSource("A", -1.0));
    }

    // ================================================================= Ca, Cv
    [Fact]
    public void Ca_zone_4_uses_Na()
    {
        // SD, Z=0.4, Na=1.2 -> 0.44 x 1.2 = 0.528
        Approx.Equal(0.528, Nscp2015.CaCoefficient("SD", 0.4, 1.2));
    }

    [Fact]
    public void Ca_zone_2_ignores_Na()
    {
        // Zone 2, SC -> 0.24 whatever Na is
        Approx.Equal(0.24, Nscp2015.CaCoefficient("SC", 0.2, 1.5));
    }

    [Fact]
    public void Cv_zone_4_and_zone_2()
    {
        // SE, Z=0.4, Nv=1.2 -> 0.96 x 1.2 = 1.152
        Approx.Equal(1.152, Nscp2015.CvCoefficient("SE", 0.4, 1.2));
        Approx.Equal(0.40, Nscp2015.CvCoefficient("sd", 0.2, 2.0));
    }

    [Fact]
    public void Ca_Cv_soil_SF_or_unknown_throws()
    {
        Assert.Throws<ArgumentException>(() => Nscp2015.CaCoefficient("SF", 0.4, 1.0));
        Assert.Throws<ArgumentException>(() => Nscp2015.CvCoefficient("SX", 0.4, 1.0));
        Assert.Throws<ArgumentException>(() => Nscp2015.CaCoefficient("SD", 0.3, 1.0));   // Z must be 0.2 or 0.4
    }

    // ================================================================= period
    [Fact]
    public void Ct_ft_to_SI()
    {
        // 0.020 / 0.3048^0.75 = 0.020 / 0.41022 = 0.04876 (NSCP table value 0.0488)
        Approx.Equal(0.04876, Nscp2015.CtFtToSi(0.020), absolute: 1e-4);
        // 0.035 (steel MRF) -> 0.0853
        Approx.Equal(0.0853, Nscp2015.CtFtToSi(0.035), absolute: 1e-4);
    }

    [Fact]
    public void Period_method_A()
    {
        // Ct 0.0731, hn 16 m: 16^0.75 = 8 -> 0.0731 x 8 = 0.5848 s
        Approx.Equal(0.5848, Nscp2015.PeriodMethodA(0.0731, 16.0));
    }

    [Fact]
    public void Period_cap_zone_4_and_zone_2()
    {
        Approx.Equal(0.65, Nscp2015.PeriodCap(0.5, 4));   // 1.3 x 0.5
        Approx.Equal(0.70, Nscp2015.PeriodCap(0.5, 2));   // 1.4 x 0.5
    }

    [Fact]
    public void Design_period_cap_governs()
    {
        // modal 1.0 s > cap 1.3 x 0.5 = 0.65 s -> 0.65
        Approx.Equal(0.65, Nscp2015.DesignPeriod(1.0, 0.5, 4));
    }

    [Fact]
    public void Design_period_modal_governs()
    {
        // modal 0.6 s < cap 0.65 s -> 0.6
        Approx.Equal(0.6, Nscp2015.DesignPeriod(0.6, 0.5, 4));
    }

    // ================================================================= base shear
    [Fact]
    public void Base_shear_equations()
    {
        // W = 10,000 kN, Cv 0.5, Ca 0.4, I 1.0, R 8.0, T 1.0, Z 0.4, Nv 1.0
        Approx.Equal(625.0, Nscp2015.BaseShearEq208_8(0.5, 1.0, 10000, 8.0, 1.0));     // 5000/8
        Approx.Equal(1250.0, Nscp2015.BaseShearEq208_9(0.4, 1.0, 10000, 8.0));         // 2.5x0.4x10000/8
        Approx.Equal(440.0, Nscp2015.BaseShearEq208_10(0.4, 1.0, 10000));              // 0.11x0.4x10000
        Approx.Equal(400.0, Nscp2015.BaseShearEq208_11(0.4, 1.0, 1.0, 10000, 8.0));    // 0.8x0.4x10000/8
    }

    [Fact]
    public void Design_base_shear_208_8_governs()
    {
        // values from the test above: min(625, 1250) = 625 > 440, 400 -> 625 (208-8)
        BaseShear result = Nscp2015.DesignBaseShear(0.5, 0.4, 0.4, 1.0, 1.0, 8.0, 10000, 1.0, 4);
        Approx.Equal(625.0, result.V);
        Assert.Equal("208-8", result.Governing);
    }

    [Fact]
    public void Design_base_shear_208_9_governs()
    {
        // short period T = 0.2 s: 208-8 = 5000/(8x0.2) = 3125 > 208-9 = 1250 -> 1250 (208-9)
        BaseShear result = Nscp2015.DesignBaseShear(0.5, 0.4, 0.4, 1.0, 1.0, 8.0, 10000, 0.2, 4);
        Approx.Equal(1250.0, result.V);
        Assert.Equal("208-9", result.Governing);
    }

    [Fact]
    public void Design_base_shear_208_10_governs()
    {
        // T = 2.0 s: 208-8 = 312.5; 208-10 = 440; 208-11 = 400 -> 440 (208-10)
        BaseShear result = Nscp2015.DesignBaseShear(0.5, 0.4, 0.4, 1.0, 1.0, 8.0, 10000, 2.0, 4);
        Approx.Equal(440.0, result.V);
        Assert.Equal("208-10", result.Governing);
    }

    [Fact]
    public void Design_base_shear_208_11_governs()
    {
        // Nv 1.5: 208-11 = 0.8x0.4x1.5x10000/8 = 600; T 2.0: 208-8 = 312.5; 208-10 = 440 -> 600
        BaseShear result = Nscp2015.DesignBaseShear(0.5, 0.4, 0.4, 1.5, 1.0, 8.0, 10000, 2.0, 4);
        Approx.Equal(600.0, result.V);
        Assert.Equal("208-11", result.Governing);
    }

    [Fact]
    public void Design_base_shear_zone_2_has_no_208_11()
    {
        BaseShear result = Nscp2015.DesignBaseShear(0.5, 0.4, 0.2, 1.0, 1.0, 8.0, 10000, 2.0, 2);
        Assert.Null(result.Eq208_11);
        Approx.Equal(440.0, result.V);                    // 208-10 still applies
    }

    [Fact]
    public void Drift_base_shear_ignores_208_10()
    {
        // Zone 2, T 2.0: 208-8 = 312.5 is below 208-10 = 440, but 208-10 is not applied for drift
        BaseShear result = Nscp2015.DriftBaseShear(0.5, 0.4, 0.2, 1.0, 1.0, 8.0, 10000, 2.0, 2);
        Approx.Equal(312.5, result.V);
        Assert.Equal("208-8", result.Governing);
        Assert.Null(result.Eq208_10);
    }

    [Fact]
    public void Drift_base_shear_still_applies_208_11()
    {
        // Zone 4, T 2.0: 208-8 = 312.5 < 208-11 = 400 -> 400
        BaseShear result = Nscp2015.DriftBaseShear(0.5, 0.4, 0.4, 1.0, 1.0, 8.0, 10000, 2.0, 4);
        Approx.Equal(400.0, result.V);
        Assert.Equal("208-11", result.Governing);
    }

    [Fact]
    public void Top_force_Ft()
    {
        Assert.Equal(0.0, Nscp2015.TopForceFt(0.7, 1000));             // T <= 0.7 -> 0
        Approx.Equal(70.0, Nscp2015.TopForceFt(1.0, 1000));            // 0.07 x 1.0 x 1000
        Approx.Equal(250.0, Nscp2015.TopForceFt(4.0, 1000));           // 0.07x4x1000 = 280 > 250 cap
    }

    // ================================================================= drift
    [Fact]
    public void Inelastic_drift_delta_M()
    {
        // 0.7 x 8 x 0.005 = 0.028 m
        Approx.Equal(0.028, Nscp2015.InelasticDriftDeltaM(0.005, 8.0));
    }

    [Fact]
    public void Drift_limit_ratio()
    {
        Assert.Equal(0.025, Nscp2015.DriftLimitRatio(0.5));
        Assert.Equal(0.020, Nscp2015.DriftLimitRatio(0.7));     // exactly 0.7 s -> 0.020
        Assert.Equal(0.020, Nscp2015.DriftLimitRatio(1.5));
    }

    // ================================================================= torsion
    [Fact]
    public void Is_torsionally_irregular()
    {
        Assert.True(Nscp2015.IsTorsionallyIrregular(1.21));
        Assert.False(Nscp2015.IsTorsionallyIrregular(1.20));    // must be MORE than 1.2
    }

    [Fact]
    public void Ax_normal_value()
    {
        // (1.44 / (1.2 x 1.0))^2 = 1.2^2 = 1.44
        Approx.Equal(1.44, Nscp2015.TorsionalAmplificationAx(1.44, 1.0));
    }

    [Fact]
    public void Ax_clamps()
    {
        // (1.1/1.2)^2 = 0.84 -> raised to 1.0 ; (3.0/1.2)^2 = 6.25 -> capped at 3.0
        Assert.Equal(1.0, Nscp2015.TorsionalAmplificationAx(1.1, 1.0));
        Assert.Equal(3.0, Nscp2015.TorsionalAmplificationAx(3.0, 1.0));
        Assert.Equal(1.0, Nscp2015.TorsionalAmplificationAx(0.5, 0.0));     // no average movement
    }

    [Fact]
    public void Required_eccentricity()
    {
        Approx.Equal(0.05, Nscp2015.RequiredEccentricity(1.0));
        Approx.Equal(0.072, Nscp2015.RequiredEccentricity(1.44));
    }

    // ================================================================= vertical irregularities
    [Fact]
    public void Soft_story()
    {
        Assert.True(Nscp2015.IsSoftStory(65, 100, null));         // 65 < 70
        Assert.True(Nscp2015.IsSoftStory(75, 100, 100));          // 75 > 70 but < 80
        Assert.False(Nscp2015.IsSoftStory(85, 100, 100));
        Assert.False(Nscp2015.IsSoftStory(50, null, null));       // nothing above to compare
    }

    [Fact]
    public void Mass_geometric_weak()
    {
        Assert.True(Nscp2015.IsMassIrregular(151, 100));
        Assert.False(Nscp2015.IsMassIrregular(150, 100));
        Assert.True(Nscp2015.IsGeometricIrregular(13.5, 10));
        Assert.False(Nscp2015.IsGeometricIrregular(13.0, 10));
        Assert.True(Nscp2015.IsWeakStory(79, 100));
        Assert.False(Nscp2015.IsWeakStory(80, 100));
    }

    [Fact]
    public void Drift_ratio_exception()
    {
        Assert.True(Nscp2015.DriftRatioExceptionApplies(0.0013, 0.0010));    // = 1.3x -> ok
        Assert.False(Nscp2015.DriftRatioExceptionApplies(0.0014, 0.0010));
    }

    // ================================================================= static or dynamic
    [Fact]
    public void Regular_low_building_static_allowed()
    {
        (bool required, List<string> reasons) = Nscp2015.DynamicAnalysisRequired(4, 40.0, 12, false, false, "SD", 1.0);
        Assert.False(required);
        Assert.Empty(reasons);
    }

    [Fact]
    public void Tall_building_needs_dynamic()
    {
        (bool required, List<string> reasons) = Nscp2015.DynamicAnalysisRequired(4, 80.0, 25, false, false, "SD", 2.0);
        Assert.True(required);
        Assert.Single(reasons);
    }

    [Fact]
    public void Irregular_uses_AND_not_OR()
    {
        // 4 stories but 24 m tall: within 5 stories, NOT within 20 m -> dynamic required.
        // (The old tool used OR, which wrongly allowed static here.)
        Assert.True(Nscp2015.DynamicAnalysisRequired(4, 24.0, 4, true, false, "SD", 0.5).Required);
        // 6 stories, 18 m: within 20 m but NOT within 5 stories -> dynamic required.
        Assert.True(Nscp2015.DynamicAnalysisRequired(4, 18.0, 6, true, false, "SD", 0.5).Required);
        // 5 stories, 18 m: both within -> static allowed.
        Assert.False(Nscp2015.DynamicAnalysisRequired(4, 18.0, 5, true, false, "SD", 0.5).Required);
    }

    [Fact]
    public void Vertical_irregularity_needs_dynamic()
    {
        (bool required, List<string> reasons) = Nscp2015.DynamicAnalysisRequired(4, 30.0, 8, true, true, "SD", 0.8);
        Assert.True(required);
        Assert.Contains("Vertical", reasons[0]);
    }

    [Fact]
    public void Soil_SF_long_period_needs_dynamic()
    {
        Assert.True(Nscp2015.DynamicAnalysisRequired(4, 15.0, 4, false, false, "SF", 0.8).Required);
        Assert.False(Nscp2015.DynamicAnalysisRequired(4, 15.0, 4, false, false, "SF", 0.6).Required);
    }

    // ================================================================= RS scaling
    [Fact]
    public void Rs_factor_needed()
    {
        // 1.0 x 1000 / 800 = 1.25 ; 0.9 x 1000 / 800 = 1.125
        Approx.Equal(1.25, Nscp2015.RsFactorNeeded(1000, 800, 1.0));
        Approx.Equal(1.125, Nscp2015.RsFactorNeeded(1000, 800, 0.9));
        Assert.Throws<ArgumentException>(() => Nscp2015.RsFactorNeeded(1000, 0, 1.0));
    }

    [Fact]
    public void Rs_percent_of_static()
    {
        // 800 x 1.2 / 1000 = 0.96 (= 96%)
        Approx.Equal(0.96, Nscp2015.RsPercentOfStatic(800, 1.2, 1000));
    }

    // ================================================================= P-delta
    [Fact]
    public void Pdelta_theta()
    {
        // 50,000 x 0.012 / (2,000 x 3.0) = 600 / 6000 = 0.10
        Approx.Equal(0.10, Nscp2015.PdeltaTheta(50000, 0.012, 2000, 3.0));
        Assert.Throws<ArgumentException>(() => Nscp2015.PdeltaTheta(50000, 0.012, 0, 3.0));
    }

    [Fact]
    public void Pdelta_exempt()
    {
        // limit 0.02 / 8 = 0.0025
        Assert.True(Nscp2015.PdeltaExemptZone34(0.0025, 8.0));
        Assert.False(Nscp2015.PdeltaExemptZone34(0.0026, 8.0));
    }

    // ================================================================= redundancy, Ev
    [Fact]
    public void Redundancy_rho_in_range()
    {
        // r_max 0.9, A 100 m²: 2 - 6.1/(0.9 x 10) = 2 - 0.67778 = 1.32222
        Approx.Equal(1.32222, Nscp2015.RedundancyRho(0.9, 100), absolute: 1e-4);
    }

    [Fact]
    public void Redundancy_rho_floor()
    {
        // r_max 0.5, A 100 m²: 2 - 6.1/(0.5 x 10) = 2 - 1.22 = 0.78 -> raised to 1.0
        Assert.Equal(1.0, Nscp2015.RedundancyRho(0.5, 100));
    }

    [Fact]
    public void Redundancy_rho_cap()
    {
        // r_max 1.0, A 10000: 2 - 6.1/100 = 1.939 -> capped at 1.5
        Assert.Equal(1.5, Nscp2015.RedundancyRho(1.0, 10000));
    }

    [Fact]
    public void Redundancy_rho_limit()
    {
        Assert.Equal(1.25, Nscp2015.RedundancyRhoLimit("SMRF"));
        Assert.Equal(1.5, Nscp2015.RedundancyRhoLimit("Shear wall"));
    }

    [Fact]
    public void Vertical_seismic_Ev()
    {
        // 0.5 x 0.4 x 1.0 x 100 = 20
        Approx.Equal(20.0, Nscp2015.VerticalSeismicEv(0.4, 1.0, 100));
    }

    // ================================================================= wall cracking
    [Fact]
    public void Cracking_stress_default()
    {
        // 0.62 x sqrt(25) = 3.1 MPa = 3100 kPa
        Approx.Equal(3100.0, Nscp2015.CrackingStressDefault_kPa(25));
    }

    [Fact]
    public void Wall_stress_compression_reduces_tension()
    {
        // P = -2000 kN (compression), A = 2 m², M = 3000 kN-m, S = 1 m³
        // σ = -2000/2 + 3000/1 = -1000 + 3000 = 2000 kPa tension
        Approx.Equal(2000.0, Nscp2015.WallExtremeTensionStress_kPa(-2000, 3000, 2.0, 1.0));
        // moment sign does not matter (we want the worse edge)
        Approx.Equal(2000.0, Nscp2015.WallExtremeTensionStress_kPa(-2000, -3000, 2.0, 1.0));
    }

    [Fact]
    public void Wall_stress_tension_adds()
    {
        // P = +500 kN (tension): 500/1 + 1000/0.5 = 500 + 2000 = 2500 kPa
        Approx.Equal(2500.0, Nscp2015.WallExtremeTensionStress_kPa(500, 1000, 1.0, 0.5));
    }

    // ================================================================= made-up building, full chain
    [Fact]
    public void Made_up_building_full_chain()
    {
        // Zone 4, soil SB, source A at 3.8 km
        double Na = Nscp2015.NaNearSource("A", 3.8);
        double Nv = Nscp2015.NvNearSource("A", 3.8);
        double Ca = Nscp2015.CaCoefficient("SB", 0.4, Na);          // 0.40 x 1.32 = 0.528
        double Cv = Nscp2015.CvCoefficient("SB", 0.4, Nv);          // 0.40 x 1.76 = 0.704
        Approx.Equal(1.32, Na);
        Approx.Equal(1.76, Nv);
        Approx.Equal(0.528, Ca);
        Approx.Equal(0.704, Cv);

        // Period: Ct = 0.0488 (SI, = 0.020 in ft form), hn = 36 m
        Approx.Equal(0.04876, Nscp2015.CtFtToSi(0.020), absolute: 1e-4);
        double Ta = Nscp2015.PeriodMethodA(0.0488, 36.0);          // 0.0488 x 36^0.75 = 0.71721
        Approx.Equal(0.71721, Ta, absolute: 1e-5);
        double TCap = Nscp2015.PeriodCap(Ta, 4);                   // 1.3 x 0.71721 = 0.93237
        Approx.Equal(0.93237, TCap, absolute: 1e-5);
        double TDesign = Nscp2015.DesignPeriod(1.60, Ta, 4);       // modal 1.60 > cap -> cap governs
        Approx.Equal(TCap, TDesign);

        // Design base shear, I 1.5, R 8.5, W 50,000 kN (made up)
        double W = 50000.0;
        BaseShear design = Nscp2015.DesignBaseShear(Cv, Ca, 0.4, Nv, 1.5, 8.5, W, TDesign, 4);
        // 208-8  = 0.704 x 1.5 x 50000 / (8.5 x 0.93237) = 52800 / 7.92518 = 6662.3 kN
        Approx.Equal(6662.31, design.Eq208_8, relative: 1e-5);
        // 208-9  = 2.5 x 0.528 x 1.5 x 50000 / 8.5 = 99000 / 8.5 = 11647.06 kN
        Approx.Equal(11647.06, design.Eq208_9, relative: 1e-6);
        // 208-10 = 0.11 x 0.528 x 1.5 x 50000 = 4356.0 kN
        Approx.Equal(4356.0, design.Eq208_10, relative: 1e-6);
        // 208-11 = 0.8 x 0.4 x 1.76 x 1.5 x 50000 / 8.5 = 42240 / 8.5 = 4969.41 kN
        Approx.Equal(4969.41, design.Eq208_11, relative: 1e-6);
        Assert.Equal("208-8", design.Governing);

        // Drift base shear: modal T 1.60 (no cap), 208-10 not applied, 208-11 governs
        BaseShear drift = Nscp2015.DriftBaseShear(Cv, Ca, 0.4, Nv, 1.5, 8.5, W, 1.60, 4);
        // 208-8 = 52800 / (8.5 x 1.60) = 52800 / 13.6 = 3882.35 kN < 208-11 = 4969.41 kN
        Approx.Equal(3882.35, drift.Eq208_8, relative: 1e-6);
        Approx.Equal(4969.41, drift.V, relative: 1e-6);
        Assert.Equal("208-11", drift.Governing);
    }

    // ================================================================= newer helpers
    [Fact]
    public void Displacement_at_5_percent_interpolates()
    {
        // δ0 = 10, δe = 13 at e = 0.10 -> δ5 = 10 + 0.5 x 3 = 11.5
        Approx.Equal(11.5, Nscp2015.DisplacementAt5Percent(10.0, 13.0, 0.10));
        // e = 0.05 -> δ5 = δe
        Approx.Equal(13.0, Nscp2015.DisplacementAt5Percent(10.0, 13.0, 0.05));
        // e = 0.025 -> extrapolate: 10 + 2 x 3 = 16
        Approx.Equal(16.0, Nscp2015.DisplacementAt5Percent(10.0, 13.0, 0.025));
    }

    [Fact]
    public void Displacement_at_5_percent_zero_eccentricity_throws()
    {
        Assert.Throws<ArgumentException>(() => Nscp2015.DisplacementAt5Percent(10.0, 13.0, 0.0));
    }

    [Fact]
    public void Ax_at_5_percent()
    {
        // e = 0.10: δmax5 = 10 + 0.5 x 6 = 13, δavg5 = 10 + 0.5 x 2 = 11 -> (13/13.2)^2 = 0.97 -> 1.0
        Assert.Equal(1.0, Nscp2015.TorsionalAmplificationAxAt5Percent(10, 10, 16, 12, 0.10));
        // e = 0.05: δmax5 = 18, δavg5 = 12 -> (18 / 14.4)^2 = 1.5625
        Approx.Equal(1.5625, Nscp2015.TorsionalAmplificationAxAt5Percent(10, 10, 18, 12, 0.05));
    }

    [Fact]
    public void Looks_like_0_7R()
    {
        // R 8.5 -> 0.7R = 5.95. Default tolerance Settings.Factor07RTolerance = 0.25
        Assert.True(Nscp2015.LooksLike07R(5.95, 8.5));
        Assert.True(Nscp2015.LooksLike07R(5.0, 8.5));          // 5.0 / 5.95 = 0.84
        Assert.False(Nscp2015.LooksLike07R(1.0, 8.5));
        Assert.False(Nscp2015.LooksLike07R(5.0, 8.5, tolerance: 0.05));
    }

    [Fact]
    public void Dynamic_required_height_75_m()
    {
        (bool required, List<string> reasons) = Nscp2015.DynamicAnalysisRequired(4, 74.0, 20, false, false, "SD", 1.5);
        Assert.False(required);                                   // 74 m < 75 m, regular
        (required, reasons) = Nscp2015.DynamicAnalysisRequired(4, 75.0, 20, false, false, "SD", 1.5);
        Assert.True(required);
        Assert.Contains("75 m", reasons[0]);
    }

    [Fact]
    public void Rs_code_minimum_fraction()
    {
        Assert.Equal(1.0, Nscp2015.RsCodeMinimumFraction(true));
        Assert.Equal(0.9, Nscp2015.RsCodeMinimumFraction(false));
    }
}
