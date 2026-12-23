// Step06RsScaling.cs - STEP 6: response spectrum (RS) base shear scaling.
//
// Used by: StepList.cs (the wizard).
//
// What it does
//     For each scaled RS combination (design X, design Y, drift X, drift Y) it finds:
//         V_RS        base shear of the RS case (SpecX / SpecY), from "Base Reactions"
//         factor_now  the scale factor on the RS case inside the scaled combination
//         % of static = factor_now x V_RS / V_static
//         the factor needed to reach 100 % (and 90 %) of the static base shear.
//     Code basis: NSCP 208.5.4.5 (verify) / UBC 1631.5.4: irregular buildings need 100 % of the
//     static base shear; regular buildings may use 90 %. The target is the engineer's judgment,
//     so this step never FAILs on the fraction. It only WARNs ("BELOW CODE MINIMUM") or NOTEs.
//     The tool never edits the model: put the factor you choose into the combination yourself.
//
// One SRSS combination for both directions
//     A scaled combination may hold BOTH RS cases (e.g. _SCALED_SPECXY = fx·SpecX SRSS fy·SpecY)
//     and be picked for design X AND design Y. Then the factor on THIS direction's RS case is
//     read (SpecX for the X check, SpecY for the Y check). Without the combination table that
//     factor cannot be found (V_combo / V_RS would be too high), so it is not estimated.
//
// RS case missing
//     BLOCK only when step 5 found that a dynamic analysis is required (Shared.DynamicRequired).
//     Otherwise the static procedure is permitted: NOTE "RS not checked".
//
// Drift combinations and 0.7R (lead decision D3)
//     A drift combination often has 0.7R built into its factor (so ETABS drifts are already the
//     inelastic drift ΔM). The static drift base shear in Shared is WITHOUT 0.7R. This is decided
//     ONCE, here, with
//         ratio = factor_now x V_RS / V_static_drift
//         Includes07R = Nscp2015.LooksLike07R(ratio, R)
//     and stored in Shared.RsScaling[key].Includes07R. Step 7 only reads it.
//     When it includes 0.7R, the factor is divided by 0.7R before comparing with V_static_drift,
//     and the factors needed are reported WITH 0.7R, so you can type them in directly.
//
// ETABS tables read
//     "Base Reactions"                 (Output Case, Step Type, FX, FY)
//     "Load Combination Definitions"   (Name, Load Name, SF) - optional (EtabsTables.ReadComboFactors)
//
// Shared values
//     reads  : RsCases, ScaledCombos, SeismicParams.R, StaticV_kN (design_x/y, drift_x/y),
//              IsIrregular; optional: DynamicRequired
//     writes : RsScaling = {"design_x": ..., "design_y": ..., "drift_x": ..., "drift_y": ...}
//              (a key is left out when its RS case has no results)

namespace SeismicWizard.Steps;

public class Step06RsScaling : IStep
{
    public string Title => "6 - RS Base Shear Scaling";

    public string[] Needs => new[]
    {
        nameof(Shared.RsCases), nameof(Shared.ScaledCombos), nameof(Shared.SeismicParams),
        nameof(Shared.StaticV_kN), nameof(Shared.IsIrregular),
    };

    public string[] Writes => new[] { nameof(Shared.RsScaling) };

    /// <summary>One check. Key is the key in Shared.ScaledCombos, Shared.RsScaling and
    /// Shared.StaticV_kN. SettingsName is the combination name from Settings.cs.</summary>
    private record Check(string Key, string Direction, string Column, string Label, string SettingsName);

    private static readonly List<Check> Checks = new()
    {
        new Check("design_x", "x", "FX", "Design X", Settings.ScaledRsComboDesignX),
        new Check("design_y", "y", "FY", "Design Y", Settings.ScaledRsComboDesignY),
        new Check("drift_x", "x", "FX", "Drift X", Settings.ScaledRsComboDriftX),
        new Check("drift_y", "y", "FY", "Drift Y", Settings.ScaledRsComboDriftY),
    };

    private static readonly List<string> TableHeaders = new()
    {
        "Check", "Combination", "RS case", "V_RS (kN)", "V_static (kN)", "Factor now",
        "Factor basis", "% of static", "Factor 100 %", "Factor 90 %",
    };

    public StepResult Run(IModel model, Shared shared)
    {
        StepResult result = new(Title);
        List<Row> baseRows = EtabsTables.ReadTable(model, "Base Reactions", result);
        ComboFactors? comboFactors = EtabsTables.ReadComboFactors(model, result);
        if (comboFactors == null)
        {
            result.AddMessage(Status.Warn, $"Table '{EtabsTables.ComboTable}' was not found. The factors were " +
                                           "estimated from Base Reactions (V_combo / V_RS). Export " +
                                           $"'{EtabsTables.ComboTable}' to read the exact factors.");
        }
        shared.RsScaling = new Dictionary<string, RsScaling>();
        List<List<object?>> tableRows = new();
        foreach (Check check in Checks)
        {
            List<object?>? row = CheckOneCombo(shared, result, baseRows, comboFactors, check);
            if (row != null)
            {
                tableRows.Add(row);
            }
        }
        result.AddTable("RS scaling per direction", TableHeaders, tableRows);
        TwoDirectionNote(result, comboFactors, shared);
        CodeBasisNote(result, shared);
        return result;
    }

    // ================================================================= one combination
    /// <summary>Check one scaled combination. Returns its detail-table row (null if RS case missing).</summary>
    private static List<object?>? CheckOneCombo(Shared shared, StepResult result, List<Row> baseRows,
        ComboFactors? comboFactors, Check check)
    {
        string rsCase = shared.RsCases!.GetValueOrDefault(check.Direction, "");
        double? V_RS_kN = RsBaseShear_kN(baseRows, rsCase, check.Column);
        if (V_RS_kN == null || V_RS_kN == 0)                  // no rows / no case, or 0 kN
        {
            ReportMissingRs(result, shared, rsCase, check.Label);
            return null;
        }
        string combo = shared.ScaledCombos!.GetValueOrDefault(check.Key, "");
        double? factorNow = null;
        string basis = "no scaled combination found";
        if (combo != "")
        {
            bool isSrss = IsSrssCombo(shared, comboFactors, combo);
            (factorNow, basis) = FactorNow(comboFactors, baseRows, combo, rsCase, check.Column, V_RS_kN.Value, isSrss);
        }
        double V_static_kN = shared.StaticV_kN![check.Key];
        RsScaling values = ScalingValues(check.Key, V_RS_kN.Value, factorNow, V_static_kN, shared.SeismicParams!.R);
        values.Combo = combo;
        values.RsCase = rsCase;
        values.V_RS_kN = V_RS_kN.Value;
        values.FactorBasis = basis;
        shared.RsScaling![check.Key] = values;
        Log.Write($"RS scaling {check.Label}: combo '{combo}', RS case '{rsCase}', V_RS = {V_RS_kN} kN, " +
                  $"factor now = {factorNow} ({basis}), % of static = {values.PercentOfStatic}, " +
                  $"includes 0.7R = {values.Includes07R}");
        if (factorNow == null)
        {
            ReportMissingFactor(result, check, combo, rsCase, basis);
        }
        ReportOne(result, check.Label, values, shared.IsIrregular!.Value);
        return TableRow(check.Label, values, V_static_kN);
    }

    /// <summary>RS case has no results: BLOCK if a dynamic analysis is required, else NOTE (lead D2).</summary>
    private static void ReportMissingRs(StepResult result, Shared shared, string rsCase, string label)
    {
        string name = rsCase != "" ? rsCase : "(none found in step 0)";
        if (shared.DynamicRequired == true)
        {
            result.AddMessage(Status.Block, $"{label}: no 'Base Reactions' results for RS case '{name}', " +
                                            "and a dynamic analysis is required (step 5). Define and " +
                                            "run the response spectrum case, then Re-check.");
        }
        else
        {
            result.AddMessage(Status.Note, $"{label}: no results for RS case '{name}'. The static " +
                                           "procedure is permitted (step 5), so RS is not checked.");
        }
    }

    /// <summary>WARN that the scale factor could not be found, and say how to fix it.</summary>
    private static void ReportMissingFactor(StepResult result, Check check, string combo, string rsCase, string basis)
    {
        string expectedName = combo != "" ? combo : check.SettingsName;
        result.AddMessage(Status.Warn, $"{check.Label}: scale factor not found ({basis}). Make a " +
                                       $"combination named '{expectedName}' = factor x {rsCase} (or " +
                                       "change the name in Settings.cs), run, then Re-check.");
    }

    // ================================================================= reading
    /// <summary>Largest |FX| or |FY| of an RS case / combination (Step Type "Max"). null if no rows.</summary>
    private static double? RsBaseShear_kN(List<Row> baseRows, string caseName, string column)
    {
        if (caseName == "")
        {
            return null;
        }
        List<Row> rows = EtabsTables.SelectRows(baseRows, caseName: caseName, stepType: "Max");
        if (rows.Count == 0)
        {
            rows = EtabsTables.SelectRows(baseRows, caseName: caseName);     // some exports leave Step Type blank
        }
        return EtabsTables.LargestAbs(rows, column);
    }

    /// <summary>
    /// True if the combination has BOTH RS cases in it (e.g. _SCALED_SPECXY = fx·SpecX SRSS fy·SpecY).
    /// Without the combination table we cannot look inside it, so the same combination being picked
    /// for design X AND design Y (or drift X AND drift Y) is taken as the sign of one.
    /// </summary>
    private static bool IsSrssCombo(Shared shared, ComboFactors? comboFactors, string combo)
    {
        if (combo == "")
        {
            return false;
        }
        if (comboFactors != null)
        {
            if (!comboFactors.TryGetValue(combo, out Dictionary<string, double>? loads))
            {
                return false;
            }
            bool hasX = loads.ContainsKey(shared.RsCases!.GetValueOrDefault("x", ""));
            bool hasY = loads.ContainsKey(shared.RsCases!.GetValueOrDefault("y", ""));
            return hasX && hasY;
        }
        Dictionary<string, string> scaled = shared.ScaledCombos!;
        foreach (string kind in new[] { "design", "drift" })
        {
            bool isX = EtabsTables.SameName(scaled.GetValueOrDefault(kind + "_x", ""), combo);
            bool isY = EtabsTables.SameName(scaled.GetValueOrDefault(kind + "_y", ""), combo);
            if (isX && isY)
            {
                return true;
            }
        }
        return false;
    }

    /// <summary>
    /// Scale factor on the RS case inside the combination, and where it came from.
    /// Factor is null if it cannot be found.
    /// For an SRSS combination (both SpecX and SpecY in it) the factor on THIS direction's RS case
    /// is read, e.g. the factor on SpecX for the X check.
    /// </summary>
    private static (double? Factor, string Basis) FactorNow(ComboFactors? comboFactors, List<Row> baseRows,
        string combo, string rsCase, string column, double V_RS_kN, bool isSrss)
    {
        if (comboFactors != null)
        {
            if (!comboFactors.TryGetValue(combo, out Dictionary<string, double>? loads))
            {
                return (null, "combination not defined");
            }
            if (!loads.TryGetValue(rsCase, out double factor))
            {
                return (null, $"'{rsCase}' is not in the combination");
            }
            if (isSrss)
            {
                return (factor, $"from Load Combination Definitions (factor on {rsCase} in the SRSS combination)");
            }
            return (factor, "from Load Combination Definitions");
        }
        if (isSrss)
        {
            // V_combo / V_RS would be too high: the other direction's RS case adds to FX / FY too.
            return (null, $"SRSS combination - export '{EtabsTables.ComboTable}' to read the factor on {rsCase}");
        }
        // No combination table: factor = V_combo / V_RS (exact for a one-case combination).
        double? V_combo_kN = RsBaseShear_kN(baseRows, combo, column);
        if (V_combo_kN == null)
        {
            return (null, "no base reactions for the combination");
        }
        return (V_combo_kN.Value / V_RS_kN, "estimated = V_combo / V_RS from Base Reactions");
    }

    // ================================================================= the numbers
    /// <summary>% of static and the factors needed for one combination. Combo, RsCase, V_RS_kN and
    /// FactorBasis are filled in by the caller.</summary>
    private static RsScaling ScalingValues(string key, double V_RS_kN, double? factorNow, double V_static_kN, double R)
    {
        double factor07R = 0.7 * R;                  // ΔM = 0.7 R ΔS, NSCP Eq. 208-17 (verify)
        bool includes07R = Includes07R(key, V_RS_kN, factorNow, V_static_kN, R);
        double factorNeeded100 = Nscp2015.RsFactorNeeded(V_static_kN, V_RS_kN, 1.00);
        double factorNeeded90 = Nscp2015.RsFactorNeeded(V_static_kN, V_RS_kN, 0.90);
        double? elasticFactor = factorNow;
        if (includes07R)
        {
            elasticFactor = factorNow / factor07R;              // back to the V_static basis
            factorNeeded100 = factorNeeded100 * factor07R;
            factorNeeded90 = factorNeeded90 * factor07R;
        }
        double? percent = null;
        if (elasticFactor != null)
        {
            double fraction = Nscp2015.RsPercentOfStatic(V_RS_kN, elasticFactor.Value, V_static_kN);
            percent = fraction * 100.0;                         // Nscp2015 gives a fraction
        }
        return new RsScaling
        {
            FactorNow = factorNow,
            Includes07R = includes07R,
            PercentOfStatic = percent,
            FactorNeeded100 = factorNeeded100,
            FactorNeeded90 = factorNeeded90,
        };
    }

    /// <summary>True if a DRIFT combination's factor carries 0.7R (decided once here, lead D3).</summary>
    private static bool Includes07R(string key, double V_RS_kN, double? factorNow, double V_static_kN, double R)
    {
        if (!key.StartsWith("drift") || factorNow == null)
        {
            return false;
        }
        double ratio = factorNow.Value * V_RS_kN / V_static_kN;     // V_combo / V_static_drift
        return Nscp2015.LooksLike07R(ratio, R);
    }

    // ================================================================= reporting
    /// <summary>PASS / NOTE / WARN and the words to show, for a % of static base shear.</summary>
    private static (Status Status, string Words) StatusForPercent(double percent, bool isIrregular)
    {
        double tolerance = Settings.RsPercentTolerance;
        double targetPercent = Settings.RsScalingDefaultTarget * 100.0;
        double codeMinimumPercent = Nscp2015.RsCodeMinimumFraction(isIrregular) * 100.0;
        if (percent >= targetPercent - tolerance)
        {
            return (Status.Pass, $"meets {targetPercent:F0} % of static V");
        }
        if (isIrregular)
        {
            return (Status.Warn, "BELOW CODE MINIMUM (100% for irregular)");
        }
        if (percent >= codeMinimumPercent - tolerance)
        {
            return (Status.Note, "90% is permitted for regular structures (engineer's judgment)");
        }
        return (Status.Warn, "BELOW CODE MINIMUM (90% for regular)");
    }

    /// <summary>Add the lines and messages for one combination.</summary>
    private static void ReportOne(StepResult result, string label, RsScaling values, bool isIrregular)
    {
        double? percent = values.PercentOfStatic;
        string needed = $"{values.FactorNeeded100:F4} (100 %) / {values.FactorNeeded90:F4} (90 %)";
        if (percent == null)
        {
            result.AddLine($"{label}: factor needed", needed, "", "", Status.Warn);
            return;
        }
        (Status status, string words) = StatusForPercent(percent.Value, isIrregular);
        result.AddLine($"{label}: {values.Combo} = {values.FactorNow:F4} x {values.RsCase}",
            Math.Round(percent.Value, 1), "% of static V", ">= 100 %", status);
        result.AddLine($"{label}: factor needed", needed, "", "", Status.Pass);
        if (status != Status.Pass)
        {
            result.AddMessage(status, $"{label} ({values.Combo}): {percent.Value:F1} % of static V - " +
                                      $"{words}. Factor for 100 %: {values.FactorNeeded100:F4}.");
        }
        if (values.Includes07R)
        {
            result.AddMessage(Status.Note, $"{label}: the factor in {values.Combo} includes 0.7R " +
                                           "(V_combo / V_static_drift is about 0.7R), so it was divided by " +
                                           "0.7R before comparing. The factors needed above include 0.7R.");
        }
    }

    /// <summary>One row of the detail table (same order as TableHeaders).</summary>
    private static List<object?> TableRow(string label, RsScaling values, double V_static_kN)
    {
        object factorText = "-";
        if (values.FactorNow != null)
        {
            factorText = Math.Round(values.FactorNow.Value, 4);
        }
        object percentText = "-";
        if (values.PercentOfStatic != null)
        {
            percentText = Math.Round(values.PercentOfStatic.Value, 1);
        }
        return new List<object?>
        {
            label, values.Combo != "" ? values.Combo : "-", values.RsCase, Math.Round(values.V_RS_kN, 1),
            Math.Round(V_static_kN, 1), factorText, values.FactorBasis, percentText,
            Math.Round(values.FactorNeeded100, 4), Math.Round(values.FactorNeeded90, 4),
        };
    }

    /// <summary>NOTE the two-direction combinations (both SpecX and SpecY) that are NOT used here.</summary>
    private static void TwoDirectionNote(StepResult result, ComboFactors? comboFactors, Shared shared)
    {
        string rsX = shared.RsCases!.GetValueOrDefault("x", "");
        string rsY = shared.RsCases!.GetValueOrDefault("y", "");
        List<string> chosen = shared.ScaledCombos!.Values.ToList();     // the scaled combos checked above
        List<string> twoDirection = new();
        if (comboFactors != null && rsX != "" && rsY != "")
        {
            foreach (KeyValuePair<string, Dictionary<string, double>> combo in comboFactors)
            {
                bool hasX = combo.Value.ContainsKey(rsX);
                bool hasY = combo.Value.ContainsKey(rsY);
                if (hasX && hasY && !EtabsTables.NameInList(combo.Key, chosen))
                {
                    twoDirection.Add(combo.Key);
                }
            }
        }
        if (twoDirection.Count > 0)
        {
            result.AddMessage(Status.Note, "Other combinations with both RS cases (not checked here; pick one " +
                                           "with 'Choose loads...' if it is your scaled combination): " +
                                           string.Join(", ", twoDirection) + ".");
        }
    }

    /// <summary>NOTE the code basis of the target (engineer's judgment, the tool changes nothing).</summary>
    private static void CodeBasisNote(StepResult result, Shared shared)
    {
        double minimum = Nscp2015.RsCodeMinimumFraction(shared.IsIrregular!.Value) * 100.0;
        double target = Settings.RsScalingDefaultTarget * 100;
        result.AddMessage(Status.Note, "Code basis: 100 % of static V for irregular structures; 90 % is " +
                                       "permitted for regular structures (NSCP 208.5.4.5 (verify)). " +
                                       $"Code minimum for this building: {minimum:F0} %. Target used: " +
                                       $"{target:F0} %. The tool does not edit the combinations.");
    }
}
