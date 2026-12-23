// Nscp2015.cs - every NSCP 2015 Section 208 formula the wizard uses, as small "pure" methods.
//
// "Pure" means: numbers in, number out. No ETABS, no tables, no files, no log. That makes each
// formula easy to test with a hand calculation (see Nscp2015Tests.cs).
// Units: kN, m, s, kPa. Clause numbers are NSCP 2015 with the UBC-97 equivalent in brackets.
// NSCP numbers marked "(verify)" should be checked against your copy of the code.
// A wrong input (e.g. soil type "SX") throws ArgumentException with a clear message.

namespace SeismicWizard;

/// <summary>A base shear calculation: V, the governing equation and each equation's value (kN).
/// A limit that is not applied is null.</summary>
public record BaseShear(double V, string Governing, double Eq208_8, double Eq208_9, double? Eq208_10, double? Eq208_11);

public static class Nscp2015
{
    // ================================================================= site coefficients
    // Table 208-4 Near-source factor Na: (distance to source in km, Na)
    private static readonly Dictionary<string, (double Distance_km, double Factor)[]> NaTable = new()
    {
        ["A"] = new[] { (2.0, 1.5), (5.0, 1.2), (10.0, 1.0) },
        ["B"] = new[] { (2.0, 1.3), (5.0, 1.0), (10.0, 1.0) },
        ["C"] = new[] { (2.0, 1.0), (5.0, 1.0), (10.0, 1.0) },
    };

    // Table 208-5 Near-source factor Nv: (distance to source in km, Nv)
    private static readonly Dictionary<string, (double Distance_km, double Factor)[]> NvTable = new()
    {
        ["A"] = new[] { (2.0, 2.0), (5.0, 1.6), (10.0, 1.2), (15.0, 1.0) },
        ["B"] = new[] { (2.0, 1.6), (5.0, 1.2), (10.0, 1.0), (15.0, 1.0) },
        ["C"] = new[] { (2.0, 1.0), (5.0, 1.0), (10.0, 1.0), (15.0, 1.0) },
    };

    // Table 208-7 Seismic coefficient Ca. Zone 4 (Z = 0.4) values are multiplied by Na.
    private static readonly Dictionary<string, double> CaZone4TimesNa = new() { ["SA"] = 0.32, ["SB"] = 0.40, ["SC"] = 0.40, ["SD"] = 0.44, ["SE"] = 0.36 };
    private static readonly Dictionary<string, double> CaZone2 = new() { ["SA"] = 0.16, ["SB"] = 0.20, ["SC"] = 0.24, ["SD"] = 0.28, ["SE"] = 0.34 };

    // Table 208-8 Seismic coefficient Cv. Zone 4 (Z = 0.4) values are multiplied by Nv.
    private static readonly Dictionary<string, double> CvZone4TimesNv = new() { ["SA"] = 0.32, ["SB"] = 0.40, ["SC"] = 0.56, ["SD"] = 0.64, ["SE"] = 0.96 };
    private static readonly Dictionary<string, double> CvZone2 = new() { ["SA"] = 0.16, ["SB"] = 0.20, ["SC"] = 0.32, ["SD"] = 0.40, ["SE"] = 0.64 };

    /// <summary>Straight-line interpolation in (distance, factor) points.
    /// Closer than the first point -> first factor. Farther than the last point -> last factor.</summary>
    private static double Interpolate(double distance_km, (double Distance_km, double Factor)[] points)
    {
        if (distance_km <= points[0].Distance_km) return points[0].Factor;
        if (distance_km >= points[^1].Distance_km) return points[^1].Factor;
        for (int i = 0; i < points.Length - 1; i++)
        {
            (double d1, double f1) = points[i];
            (double d2, double f2) = points[i + 1];
            if (d1 <= distance_km && distance_km <= d2)
            {
                double fraction = (distance_km - d1) / (d2 - d1);
                return f1 + fraction * (f2 - f1);
            }
        }
        return points[^1].Factor;
    }

    private static string CheckSourceAndDistance(string sourceType, double distance_km)
    {
        string source = (sourceType ?? "").Trim().ToUpperInvariant();
        if (!NaTable.ContainsKey(source))
        {
            throw new ArgumentException($"Seismic source type '{sourceType}' is not A, B or C. " +
                                        "Enter the source type from Table 208-6.");
        }
        if (distance_km < 0)
        {
            throw new ArgumentException($"Distance to the seismic source is {distance_km} km. " +
                                        "Enter the closest distance in km (0 or more).");
        }
        return source;
    }

    /// <summary>Near-source factor Na. NSCP Table 208-4 (UBC Table 16-S). Linear interpolation.
    /// Source A: &lt;=2 km 1.5, 5 km 1.2, >=10 km 1.0. Source B: 1.3, 1.0, 1.0. Source C: 1.0.
    /// Example: NaNearSource("A", 3.8) -> 1.32</summary>
    public static double NaNearSource(string sourceType, double distance_km)
    {
        return Interpolate(distance_km, NaTable[CheckSourceAndDistance(sourceType, distance_km)]);
    }

    /// <summary>Near-source factor Nv. NSCP Table 208-5 (UBC Table 16-T). Linear interpolation.
    /// Example: NvNearSource("A", 3.8) -> 1.76</summary>
    public static double NvNearSource(string sourceType, double distance_km)
    {
        return Interpolate(distance_km, NvTable[CheckSourceAndDistance(sourceType, distance_km)]);
    }

    private static (double Value, bool IsZone4) ZoneTable(double Z, Dictionary<string, double> zone4Table,
        Dictionary<string, double> zone2Table, string soilType, string coefficientName)
    {
        string soil = (soilType ?? "").Trim().ToUpperInvariant();
        if (soil == "SF")
        {
            throw new ArgumentException($"Soil type SF needs a site-specific study; {coefficientName} " +
                                        "cannot be taken from the table. Enter the site-specific value.");
        }
        Dictionary<string, double> table;
        bool isZone4;
        if (Math.Abs(Z - 0.4) < 1e-6)
        {
            table = zone4Table;
            isZone4 = true;
        }
        else if (Math.Abs(Z - 0.2) < 1e-6)
        {
            table = zone2Table;
            isZone4 = false;
        }
        else
        {
            throw new ArgumentException($"Zone factor Z = {Z} is not 0.4 (Zone 4) or 0.2 (Zone 2). " +
                                        "The Philippines uses only these two values (Table 208-3).");
        }
        if (!table.TryGetValue(soil, out double value))
        {
            throw new ArgumentException($"Soil type '{soilType}' is not SA, SB, SC, SD or SE. " +
                                        "Enter the soil profile type from Table 208-2.");
        }
        return (value, isZone4);
    }

    /// <summary>Seismic coefficient Ca. NSCP Table 208-7 (UBC Table 16-Q).
    /// Z = 0.4: SA 0.32Na, SB 0.40Na, SC 0.40Na, SD 0.44Na, SE 0.36Na. Z = 0.2: table value.
    /// Example: CaCoefficient("SB", 0.4, 1.32) -> 0.528</summary>
    public static double CaCoefficient(string soilType, double Z, double Na)
    {
        (double value, bool isZone4) = ZoneTable(Z, CaZone4TimesNa, CaZone2, soilType, "Ca");
        return isZone4 ? value * Na : value;
    }

    /// <summary>Seismic coefficient Cv. NSCP Table 208-8 (UBC Table 16-R).
    /// Example: CvCoefficient("SB", 0.4, 1.76) -> 0.704</summary>
    public static double CvCoefficient(string soilType, double Z, double Nv)
    {
        (double value, bool isZone4) = ZoneTable(Z, CvZone4TimesNv, CvZone2, soilType, "Cv");
        return isZone4 ? value * Nv : value;
    }

    // ================================================================= period
    /// <summary>Ct from the feet form to the SI form: Ct_SI = Ct_ft / 0.3048^0.75.
    /// Example: CtFtToSi(0.020) -> 0.04876</summary>
    public static double CtFtToSi(double ct_ft) => ct_ft / Math.Pow(0.3048, 0.75);

    /// <summary>Approximate period, Method A. T = Ct hn^(3/4)  NSCP Eq. 208-12 (UBC Eq. 30-8).
    /// Example: PeriodMethodA(0.0488, 36.0) -> 0.7172 s</summary>
    public static double PeriodMethodA(double Ct_SI, double hn_m) => Ct_SI * Math.Pow(hn_m, 0.75);

    /// <summary>Upper limit on the period used for base shear, NSCP 208.5.2.2 item 2 (verify):
    /// 1.3 Ta in Zone 4, 1.4 Ta otherwise. Example: PeriodCap(0.7172, 4) -> 0.9324 s</summary>
    public static double PeriodCap(double Ta, int zone) => zone == 4 ? 1.3 * Ta : 1.4 * Ta;

    /// <summary>Period used for the design base shear: min(T_modal, cap).</summary>
    public static double DesignPeriod(double T_modal, double Ta, int zone) => Math.Min(T_modal, PeriodCap(Ta, zone));

    // ================================================================= base shear
    /// <summary>V = Cv I W / (R T)  NSCP Eq. 208-8 (UBC Eq. 30-4). Example: (0.704, 1.5, 1000, 8.5, 1.0) -> 124.24 kN</summary>
    public static double BaseShearEq208_8(double Cv, double I, double W, double R, double T) => Cv * I * W / (R * T);

    /// <summary>Vmax = 2.5 Ca I W / R  NSCP Eq. 208-9 (UBC Eq. 30-5).</summary>
    public static double BaseShearEq208_9(double Ca, double I, double W, double R) => 2.5 * Ca * I * W / R;

    /// <summary>Vmin = 0.11 Ca I W  NSCP Eq. 208-10 (UBC Eq. 30-6).</summary>
    public static double BaseShearEq208_10(double Ca, double I, double W) => 0.11 * Ca * I * W;

    /// <summary>Vmin (Zone 4 only) = 0.8 Z Nv I W / R  NSCP Eq. 208-11 (UBC Eq. 30-7).</summary>
    public static double BaseShearEq208_11(double Z, double Nv, double I, double W, double R) => 0.8 * Z * Nv * I * W / R;

    /// <summary>Apply the limits in code order. A limit given as null is not applied.</summary>
    private static (double V, string Governing) PickGoverning(double eq8, double eq9, double? eq10, double? eq11)
    {
        double V = eq8;
        string governing = "208-8";
        if (eq9 < V) { V = eq9; governing = "208-9"; }                       // not more than 208-9
        if (eq10 != null && eq10 > V) { V = eq10.Value; governing = "208-10"; }  // not less than 208-10
        if (eq11 != null && eq11 > V) { V = eq11.Value; governing = "208-11"; }  // Zone 4: not less than 208-11
        return (V, governing);
    }

    /// <summary>Static design base shear, NSCP 208.5.2.1 (verify) (UBC 1630.2.1):
    /// min(208-8, 208-9), not less than 208-10, and in Zone 4 not less than 208-11.
    /// T should be the capped design period.</summary>
    public static BaseShear DesignBaseShear(double Cv, double Ca, double Z, double Nv, double I, double R, double W, double T, int zone)
    {
        double eq8 = BaseShearEq208_8(Cv, I, W, R, T);
        double eq9 = BaseShearEq208_9(Ca, I, W, R);
        double eq10 = BaseShearEq208_10(Ca, I, W);
        double? eq11 = zone == 4 ? BaseShearEq208_11(Z, Nv, I, W, R) : null;
        (double V, string governing) = PickGoverning(eq8, eq9, eq10, eq11);
        return new BaseShear(V, governing, eq8, eq9, eq10, eq11);
    }

    /// <summary>Base shear for DRIFT, NSCP 208.5.9.3 (verify) (UBC 1630.10.3): Eq. 208-10 is
    /// ignored and the period is NOT capped (pass the modal T). 208-11 still applies in Zone 4.</summary>
    public static BaseShear DriftBaseShear(double Cv, double Ca, double Z, double Nv, double I, double R, double W, double T, int zone)
    {
        double eq8 = BaseShearEq208_8(Cv, I, W, R, T);
        double eq9 = BaseShearEq208_9(Ca, I, W, R);
        double? eq11 = zone == 4 ? BaseShearEq208_11(Z, Nv, I, W, R) : null;
        (double V, string governing) = PickGoverning(eq8, eq9, null, eq11);
        return new BaseShear(V, governing, eq8, eq9, null, eq11);
    }

    /// <summary>Ft = 0.07 T V &lt;= 0.25 V; Ft = 0 when T &lt;= 0.7 s. NSCP Eq. 208-15 (verify).</summary>
    public static double TopForceFt(double T, double V) => T <= 0.7 ? 0.0 : Math.Min(0.07 * T * V, 0.25 * V);

    // ================================================================= drift
    /// <summary>ΔM = 0.7 R ΔS  NSCP Eq. 208-17 (verify) (UBC Eq. 30-17).</summary>
    public static double InelasticDriftDeltaM(double deltaS, double R) => 0.7 * R * deltaS;

    /// <summary>Allowed ΔM / story height: 0.025 when T &lt; 0.7 s, 0.020 otherwise. NSCP 208.5.10.2 (verify).</summary>
    public static double DriftLimitRatio(double T) => T < 0.7 ? 0.025 : 0.020;

    // ================================================================= torsion / irregularity
    /// <summary>Plan irregularity Type 1 (torsional): δmax / δavg > 1.2.</summary>
    public static bool IsTorsionallyIrregular(double maxOverAvgRatio) => maxOverAvgRatio > Settings.TorsionIrregularRatio;

    /// <summary>Ax = (δmax / (1.2 δavg))², 1.0 &lt;= Ax &lt;= 3.0  NSCP Eq. 208-18 (verify).
    /// Use displacements WITH 5% accidental eccentricity (see DisplacementAt5Percent).
    /// Example: TorsionalAmplificationAx(1.5, 1.0) -> 1.5625</summary>
    public static double TorsionalAmplificationAx(double deltaMax, double deltaAvg)
    {
        if (deltaAvg <= 0)
        {
            return 1.0;               // no movement -> nothing to amplify
        }
        double Ax = Math.Pow(deltaMax / (Settings.TorsionIrregularRatio * deltaAvg), 2);
        return Math.Min(Math.Max(Ax, 1.0), 3.0);
    }

    /// <summary>Accidental eccentricity as a fraction of the building dimension: 0.05 x Ax.</summary>
    public static double RequiredEccentricity(double Ax) => Settings.CodeMinimumEccentricity * Ax;

    /// <summary>
    /// Displacement the model WOULD give with exactly 5% accidental eccentricity. Displacements
    /// are linear in the eccentricity, so  δ_5 = δ_0 + (0.05 / e_model) x (δ_e - δ_0).
    /// Example: DisplacementAt5Percent(10.0, 13.0, 0.10) -> 11.5
    /// </summary>
    public static double DisplacementAt5Percent(double displacementNoE, double displacementWithE, double eccentricityModel)
    {
        if (eccentricityModel <= 0)
        {
            throw new ArgumentException("The model eccentricity (Ecc Ratio) is zero, so the 5% displacement " +
                                        "cannot be found. Set the Ecc Ratio in the auto-seismic load pattern.");
        }
        double target = Settings.CodeMinimumEccentricity;
        return displacementNoE + (target / eccentricityModel) * (displacementWithE - displacementNoE);
    }

    /// <summary>Ax of one story and one eccentricity step (+e or -e), on the 5% basis.
    /// Example: TorsionalAmplificationAxAt5Percent(10, 10, 16, 12, 0.10) -> 1.0</summary>
    public static double TorsionalAmplificationAxAt5Percent(double maxNoE, double avgNoE, double maxWithE, double avgWithE,
        double eccentricityModel)
    {
        double max5 = DisplacementAt5Percent(maxNoE, maxWithE, eccentricityModel);
        double avg5 = DisplacementAt5Percent(avgNoE, avgWithE, eccentricityModel);
        return TorsionalAmplificationAx(max5, avg5);
    }

    /// <summary>Vertical Type 1 (soft story): k &lt; 70% of the story above, or &lt; 80% of the
    /// average of the three stories above. Pass null for a value that does not exist.</summary>
    public static bool IsSoftStory(double k, double? kAbove, double? kAvg3Above)
    {
        if (kAbove != null && k < 0.70 * kAbove) return true;
        if (kAvg3Above != null && k < 0.80 * kAvg3Above) return true;
        return false;
    }

    /// <summary>Vertical Type 2 (mass): mass > 150% of an adjacent story.</summary>
    public static bool IsMassIrregular(double mass, double massAdjacent) => mass > 1.5 * massAdjacent;

    /// <summary>Vertical Type 3 (geometric): width > 130% of an adjacent story.</summary>
    public static bool IsGeometricIrregular(double width, double widthAdjacent) => width > 1.3 * widthAdjacent;

    /// <summary>Vertical Type 5 (weak story): strength &lt; 80% of the story above.</summary>
    public static bool IsWeakStory(double strength, double strengthAbove) => strength < 0.80 * strengthAbove;

    /// <summary>NSCP 208.4.5.3 Exception 1 (verify): not vertically irregular Type 1 or 2 when no
    /// story drift ratio is greater than 1.3 x the story above. True when THIS story satisfies it.</summary>
    public static bool DriftRatioExceptionApplies(double driftRatio, double driftRatioAbove) => driftRatio <= 1.3 * driftRatioAbove;

    // The limits below are in the code in feet; NSCP uses the metric values (208.4.8.3 (verify)).
    public const double HeightDynamicRequired_m = 75.0;
    public const double HeightIrregularStatic_m = 20.0;     // 65 ft
    public const int StoriesIrregularStatic = 5;

    /// <summary>
    /// Is the dynamic lateral-force procedure required? NSCP 208.4.8.3 / 208.4.8.4 (verify).
    /// Static is allowed for regular structures under 75 m, and for irregular structures of not
    /// more than 5 stories AND not more than 20 m. Returns (required, reasons).
    /// </summary>
    public static (bool Required, List<string> Reasons) DynamicAnalysisRequired(int zone, double hn_m, int numberOfStories,
        bool isIrregular, bool hasVerticalType123, string soilType, double T)
    {
        List<string> reasons = new();
        bool smallBuilding = numberOfStories <= StoriesIrregularStatic && hn_m <= HeightIrregularStatic_m;
        if (hn_m >= HeightDynamicRequired_m)
        {
            reasons.Add($"Height hn = {hn_m:F2} m is {HeightDynamicRequired_m:F0} m or more (NSCP 208.4.8.3 (verify)).");
        }
        if (hasVerticalType123 && !smallBuilding)
        {
            reasons.Add("Vertical irregularity Type 1, 2 or 3, and the building is over 5 stories or over 20 m.");
        }
        else if (isIrregular && !smallBuilding)
        {
            reasons.Add($"Irregular structure over 5 stories or over 20 m ({numberOfStories} stories, {hn_m:F2} m).");
        }
        if ((soilType ?? "").Trim().ToUpperInvariant() == "SF" && T > 0.7)
        {
            reasons.Add($"Soil type SF with period T = {T:F3} s > 0.7 s.");
        }
        return (reasons.Count > 0, reasons);
    }

    // ================================================================= response spectrum scaling
    /// <summary>Code minimum share of the static V for the scaled RS V: 100% irregular, 90% regular
    /// (NSCP 208.5.4.5 (verify)). As a fraction.</summary>
    public static double RsCodeMinimumFraction(bool isIrregular) => isIrregular ? Settings.RsScalingIrregular : Settings.RsScalingRegular;

    /// <summary>factor = target_fraction x V_static / V_rs. Example: RsFactorNeeded(1000, 800, 1.0) -> 1.25</summary>
    public static double RsFactorNeeded(double V_static, double V_rs, double targetFraction)
    {
        if (V_rs <= 0)
        {
            throw new ArgumentException("Response spectrum base shear is zero. Run the analysis and check that " +
                                        "the RS case has a spectrum function and scale factor.");
        }
        return targetFraction * V_static / V_rs;
    }

    /// <summary>Share of the static V reached by the scaled RS case, as a FRACTION (0.95 = 95%).
    /// Example: RsPercentOfStatic(800, 1.2, 1000) -> 0.96</summary>
    public static double RsPercentOfStatic(double V_rs, double factorNow, double V_static)
    {
        if (V_static <= 0)
        {
            throw new ArgumentException("Static base shear is zero. Check the auto-seismic load pattern.");
        }
        return V_rs * factorNow / V_static;
    }

    /// <summary>Does a load case / combination already include the 0.7R factor used for drift?
    /// ratio = V_ETABS / V_static_drift. True when |ratio / (0.7 R) - 1| &lt;= tolerance
    /// (default Settings.Factor07RTolerance). Example: LooksLike07R(5.6, 8.5) -> true</summary>
    public static bool LooksLike07R(double ratio, double R, double? tolerance = null)
    {
        double limit = tolerance ?? Settings.Factor07RTolerance;
        double factor07R = 0.7 * R;
        if (factor07R <= 0)
        {
            return false;
        }
        return Math.Abs(ratio / factor07R - 1.0) <= limit;
    }

    // ================================================================= P-delta
    /// <summary>θ = Px Δ / (Vx hsx)  NSCP 208.5.1.3 (verify). Δ = design-level ELASTIC story drift.
    /// Example: PdeltaTheta(50000, 0.01, 2000, 3.0) -> 0.0833</summary>
    public static double PdeltaTheta(double P_kN, double storyDrift_m, double V_kN, double storyHeight_m)
    {
        if (V_kN <= 0 || storyHeight_m <= 0)
        {
            throw new ArgumentException("Story shear and story height must be more than zero to compute θ. " +
                                        "Check the Story Forces table and the story heights.");
        }
        return P_kN * storyDrift_m / (V_kN * storyHeight_m);
    }

    /// <summary>Zones 3 and 4: P-delta need not be evaluated when drift ratio &lt;= 0.02 / R.</summary>
    public static bool PdeltaExemptZone34(double driftRatio, double R) => driftRatio <= 0.02 / R;

    // ================================================================= redundancy / loads
    /// <summary>ρ = 2 - 6.1 / (rmax √AB), 1.0 &lt;= ρ &lt;= 1.5  NSCP Eq. 208-3 (verify), AB in m².
    /// Example: RedundancyRho(0.25, 400) -> 1.0</summary>
    public static double RedundancyRho(double rMax, double groundFloorArea_m2)
    {
        if (rMax <= 0 || groundFloorArea_m2 <= 0)
        {
            throw new ArgumentException("r_max and the ground floor area must be more than zero to compute ρ.");
        }
        double rho = 2.0 - 6.1 / (rMax * Math.Sqrt(groundFloorArea_m2));
        return Math.Min(Math.Max(rho, 1.0), 1.5);
    }

    /// <summary>Upper value of ρ: 1.25 for SMRF (a requirement, larger = FAIL), 1.5 otherwise.</summary>
    public static double RedundancyRhoLimit(string system) => (system ?? "").ToUpperInvariant().Contains("SMRF") ? 1.25 : 1.5;

    /// <summary>Ev = 0.5 Ca I D  NSCP 208.5.1.1 (verify).</summary>
    public static double VerticalSeismicEv(double Ca, double I, double D) => 0.5 * Ca * I * D;

    // ================================================================= wall cracking
    /// <summary>fr = 0.62 √f'c (MPa), returned in kPa. Example: CrackingStressDefault_kPa(28) -> 3280.7</summary>
    public static double CrackingStressDefault_kPa(double fc_MPa) => 0.62 * Math.Sqrt(fc_MPa) * 1000.0;

    /// <summary>
    /// Largest tension stress at the wall edge: σ = P/A + |M|/S (kPa).
    /// SIGN: P is the ETABS pier axial force as read - NEGATIVE in compression. The result is
    /// TENSION POSITIVE. Example: WallExtremeTensionStress_kPa(-1000, 500, 1.0, 0.5) -> 0.0
    /// </summary>
    public static double WallExtremeTensionStress_kPa(double P_kN, double M_kNm, double area_m2, double sectionModulus_m3)
    {
        if (area_m2 <= 0 || sectionModulus_m3 <= 0)
        {
            throw new ArgumentException("Pier area and section modulus must be more than zero. " +
                                        "Check the Pier Section Properties table.");
        }
        return P_kN / area_m2 + Math.Abs(M_kNm) / sectionModulus_m3;
    }
}
