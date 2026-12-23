// Step04BaseShear.cs - STEP 4: static base shear, design level and drift level.
//
// Used by: StepList.cs.
//
// What it does (one column each for Design X, Design Y, Drift X, Drift Y)
//     1. Period:  Ta = Ct hn^(3/4)  (Method A, NSCP Eq. 208-12 (verify)).
//        Design: T = modal T, but not more than 1.3 Ta (Zone 4) or 1.4 Ta (Zone 2).
//        Drift:  T = modal T without the cap (NSCP 208.5.9.3 (verify) / UBC 1630.10.3).
//     2. Hand calculation of V with Eqs. 208-8 to 208-11 (Nscp2015.DesignBaseShear and
//        Nscp2015.DriftBaseShear), and which equation governs.
//     3. ETABS base shear from "Base Reactions", per Step Number (1 = no e, 2 = +e, 3 = -e), saved
//        RAW in Shared.EtabsBaseShear_kN for step 7.
//        Design patterns (step 1), compared within Settings.BaseShearMatchTolerance:
//            ETABS lower than the code value  -> FAIL (code minimum not met)
//            ETABS higher than the code value -> NOTE (conservative)
//        Drift patterns: the load case may carry a scale factor (often 0.7R). Nothing is guessed or
//        divided out: the implied ETABS scale factor V_ETABS / V_static is only reported.
//        Step 7 uses the exact scaling  ΔM / h = ETABS drift ratio x 0.7R x V_static / V_ETABS.
//     4. Top force Ft = 0.07 T V <= 0.25 V, Ft = 0 when T <= 0.7 s (NSCP Eq. 208-15 (verify)).
//
// ETABS tables read
//     "Base Reactions"; the "(1/3)" rows of the auto-seismic table (kept in Shared by step 0)
//
// Shared values read     Patterns, AutoSeismic, EccentricitySteps (optional), Hn_m,
//                        SeismicWeightW_kN, PeriodT_s, SeismicParams,
//                        PatternStoryRange and SeismicWeightByPattern_kN (optional: each
//                        pattern's own hn and W, e.g. a drift pattern that stops at a lower roof)
// Shared values written  PeriodTDesign_s, StaticV_kN, EtabsV_kN, EtabsBaseShear_kN

namespace SeismicWizard.Steps;

public class Step04BaseShear : IStep
{
    public string Title => "4 - Base Shear (design and drift)";

    public string[] Needs => new[]
    {
        nameof(Shared.Patterns), nameof(Shared.AutoSeismic), nameof(Shared.Hn_m), nameof(Shared.SeismicWeightW_kN),
        nameof(Shared.PeriodT_s), nameof(Shared.SeismicParams),
    };

    public string[] Writes => new[]
    {
        nameof(Shared.PeriodTDesign_s), nameof(Shared.StaticV_kN), nameof(Shared.EtabsV_kN),
        nameof(Shared.EtabsBaseShear_kN),
    };

    private const string BaseReactionsTable = "Base Reactions";

    /// <summary>One of the four columns. Key is used in Shared.StaticV_kN etc. and in Shared.Patterns.</summary>
    private record ColumnInfo(string Key, string Direction, bool IsDrift, string Label);

    private static readonly List<ColumnInfo> ColumnInfos = new()
    {
        new ColumnInfo("design_x", "x", false, "Design X"),
        new ColumnInfo("design_y", "y", false, "Design Y"),
        new ColumnInfo("drift_x", "x", true, "Drift X"),
        new ColumnInfo("drift_y", "y", true, "Drift Y"),
    };

    /// <summary>Everything worked out for one column (shown in the summary table).</summary>
    private class Column
    {
        public ColumnInfo Info { get; init; } = null!;
        public string Pattern { get; init; } = "";
        public double Hn_m { get; init; }
        public double W_kN { get; init; }
        public double TModal_s { get; init; }
        public double Ta_s { get; init; }
        public double TCap_s { get; init; }
        public double TUsed_s { get; init; }
        public BaseShear Shears { get; init; } = null!;
        public double VHand_kN { get; init; }
        public double Ft_kN { get; init; }
        public double? VEtabs_kN { get; set; }       // null = no ETABS value
        public double? Ratio { get; set; }           // V_ETABS / V_hand, null = no ETABS value
        public Row? VariantRow { get; set; }         // the "(1/3)" auto-seismic row, null = none
    }

    /// <summary>One row of the summary table: title, which value, decimals.</summary>
    private record SummaryRow(string Title, string Key, int Digits);

    private static readonly List<SummaryRow> SummaryTableRows = new()
    {
        new SummaryRow("ETABS pattern", "pattern", 0),
        new SummaryRow("W (kN)", "W", 1),
        new SummaryRow("hn (m)", "hn", 3),
        new SummaryRow("T modal, Method B (s)", "T_modal", 4),
        new SummaryRow("Ta = Ct hn^0.75, Method A (s)", "Ta", 4),
        new SummaryRow("T cap 1.3Ta / 1.4Ta (s)", "T_cap", 4),
        new SummaryRow("T used (s)", "T_used", 4),
        new SummaryRow("Eq. 208-8  Cv I W / (R T) (kN)", "eq_208_8", 1),
        new SummaryRow("Eq. 208-9  2.5 Ca I W / R, max (kN)", "eq_208_9", 1),
        new SummaryRow("Eq. 208-10 0.11 Ca I W, min (kN)", "eq_208_10", 1),
        new SummaryRow("Eq. 208-11 0.8 Z Nv I W / R, min Zone 4 (kN)", "eq_208_11", 1),
        new SummaryRow("Governing equation", "governing", 0),
        new SummaryRow("V hand calculation (kN)", "V_hand", 1),
        new SummaryRow("Ft = 0.07 T V <= 0.25 V (kN)", "Ft", 1),
        new SummaryRow("ETABS Base Reactions, no e (kN)", "V_etabs", 1),
        new SummaryRow("ETABS / hand (= implied ETABS scale factor)", "ratio", 4),
    };

    // What ETABS itself reports in the "(1/3)" auto-seismic row: title -> column.
    private static readonly Dictionary<string, string> VariantRows = new()
    {
        ["ETABS 'Weight Used' (kN)"] = "Weight Used",
        ["ETABS 'Period Used' (s)"] = "Period Used",
        ["ETABS 'Coeff Used'"] = "Coeff Used",
        ["ETABS 'Base Shear' (kN)"] = "Base Shear",
    };

    public StepResult Run(IModel model, Shared shared)
    {
        StepResult result = new(Title);
        if (!InputsAreValid(shared, result))
        {
            return result;
        }
        List<Row> baseReactionRows = EtabsTables.ReadTable(model, BaseReactionsTable, result);
        shared.EtabsBaseShear_kN = EtabsTables.NewNameDictionary<Dictionary<int, double>>();
        shared.StaticV_kN = new Dictionary<string, double>();
        shared.EtabsV_kN = new Dictionary<string, double?>();
        shared.PeriodTDesign_s = new Dictionary<string, double>();
        List<Column> columns = new();
        foreach (ColumnInfo columnInfo in ColumnInfos)
        {
            Column column = ComputeColumn(shared, columnInfo);
            AddEtabsValue(column, shared, baseReactionRows, result);
            if (column.Info.IsDrift)
            {
                ReportDriftScaleFactor(column, result);
            }
            else
            {
                CompareWithEtabs(column, result);
            }
            SaveInShared(column, shared);
            columns.Add(column);
        }
        AddSummaryTable(columns, result);
        CheckWeightUsed(columns, result);
        return result;
    }

    // ============================================================================ input guard
    /// <summary>R, I, W, T, Ct and hn must be more than zero, or the formulas make no sense. BLOCK if not.</summary>
    private static bool InputsAreValid(Shared shared, StepResult result)
    {
        SeismicParams parameters = shared.SeismicParams!;
        List<(string Name, double? Value)> values = new()
        {
            ("R (step 3, auto-seismic pattern)", parameters.R),
            ("I (step 3, auto-seismic pattern)", parameters.I),
            ("Ct (step 3, auto-seismic pattern)", parameters.Ct_SI),
            ("W (step 1, Mass Summary by Story)", shared.SeismicWeightW_kN),
            ("T in X (step 2, modal table)", shared.PeriodT_s!.GetValueOrDefault("x")),
            ("T in Y (step 2, modal table)", shared.PeriodT_s!.GetValueOrDefault("y")),
            ("hn (step 0, story range)", shared.Hn_m),
        };
        bool allValid = true;
        foreach ((string name, double? value) in values)
        {
            if (value == null || value.Value <= 0)
            {
                result.AddMessage(Status.Block, $"{name} is {value}; it must be more than zero. Correct it in " +
                                                "ETABS (or go back to that step), run, then Re-check.");
                allValid = false;
            }
        }
        return allValid;
    }

    // ============================================================================ hand calculation
    /// <summary>Hand calculation for one column. Returns every value shown in the table.</summary>
    private static Column ComputeColumn(Shared shared, ColumnInfo columnInfo)
    {
        SeismicParams p = shared.SeismicParams!;
        string pattern = shared.Patterns![columnInfo.Key];
        (double W, double hn_m) = WeightAndHeight(shared, pattern);          // kN, m (this pattern's range)
        double periodTModal = shared.PeriodT_s![columnInfo.Direction];       // s, Method B (modal)
        double Ta = Nscp2015.PeriodMethodA(p.Ct_SI, hn_m);                   // Ta = Ct hn^(3/4), Eq. 208-12 (verify)
        double TCap = Nscp2015.PeriodCap(Ta, p.Zone);                         // 1.3 Ta (Zone 4) or 1.4 Ta

        double periodTUsed;
        BaseShear shears;
        if (columnInfo.IsDrift)
        {
            periodTUsed = periodTModal;                                       // drift: no cap (208.5.9.3 (verify))
            shears = Nscp2015.DriftBaseShear(p.Cv, p.Ca, p.Z, p.Nv, p.I, p.R, W, periodTUsed, p.Zone);
        }
        else
        {
            periodTUsed = Nscp2015.DesignPeriod(periodTModal, Ta, p.Zone);    // min(T, cap)
            shears = Nscp2015.DesignBaseShear(p.Cv, p.Ca, p.Z, p.Nv, p.I, p.R, W, periodTUsed, p.Zone);
        }
        Column column = new()
        {
            Info = columnInfo,
            Pattern = pattern,
            Hn_m = hn_m,
            W_kN = W,
            TModal_s = periodTModal,
            Ta_s = Ta,
            TCap_s = TCap,
            TUsed_s = periodTUsed,
            Shears = shears,
            VHand_kN = shears.V,
            // Ft = 0.07 T V <= 0.25 V, Ft = 0 when T <= 0.7 s   NSCP Eq. 208-15 (verify) (UBC Eq. 30-14)
            Ft_kN = Nscp2015.TopForceFt(periodTUsed, shears.V),
        };
        Log.Write($"{columnInfo.Label}: T = {periodTUsed:F4} s, V = {shears.V:F1} kN ({shears.Governing})");
        return column;
    }

    /// <summary>
    /// (W in kN, hn in m) for one pattern, from ITS OWN story range (steps 0 and 1). A drift pattern
    /// may stop lower than the design pattern. Falls back to the building's W and hn.
    /// Public so the tests can check it.
    /// </summary>
    public static (double W_kN, double Hn_m) WeightAndHeight(Shared shared, string pattern)
    {
        double W = shared.SeismicWeightW_kN!.Value;
        if (shared.SeismicWeightByPattern_kN != null &&
            shared.SeismicWeightByPattern_kN.TryGetValue(pattern, out double patternW))
        {
            W = patternW;
        }
        if (shared.PatternStoryRange != null &&
            shared.PatternStoryRange.TryGetValue(pattern, out StoryRange? storyRange))
        {
            return (W, storyRange.Hn_m);
        }
        return (W, shared.Hn_m!.Value);
    }

    // ============================================================================ ETABS values
    /// <summary>{Step Number: |FX| (or |FY|) in kN} for one pattern, raw from Base Reactions.
    /// A pattern without Step Numbers (no eccentricity variants) gives {1: value}. Empty if no rows.</summary>
    private static Dictionary<int, double> PatternBaseShears(List<Row> baseReactionRows, string patternName,
        string direction, List<int> stepNumbers)
    {
        string forceColumn = "F" + direction.ToUpperInvariant();
        Dictionary<int, double> baseShears = new();
        foreach (int stepNumber in stepNumbers)
        {
            double? value_kN = EtabsTables.LargestAbs(
                EtabsTables.SelectRows(baseReactionRows, caseName: patternName, stepNumber: stepNumber), forceColumn);
            if (value_kN != null)
            {
                baseShears[stepNumber] = value_kN.Value;
            }
        }
        if (baseShears.Count == 0)
        {
            double? value_kN = EtabsTables.LargestAbs(
                EtabsTables.SelectRows(baseReactionRows, caseName: patternName), forceColumn);
            if (value_kN != null)
            {
                baseShears[1] = value_kN.Value;
            }
        }
        return baseShears;
    }

    /// <summary>Fill VEtabs_kN (step 1 = no e, raw) and Shared.EtabsBaseShear_kN[pattern].</summary>
    private static void AddEtabsValue(Column column, Shared shared, List<Row> baseReactionRows, StepResult result)
    {
        string patternName = column.Pattern;
        if (patternName == "")
        {
            result.AddMessage(Status.Note, $"{column.Info.Label}: the model has no drift pattern; only the hand " +
                                           "value is reported.");
            return;
        }
        if (shared.AutoSeismic!.TryGetValue(patternName, out AutoSeismicGroup? group) && group.Variants.Count > 0)
        {
            column.VariantRow = group.Variants[0];
        }

        Dictionary<int, string> steps = new() { [1] = "no e", [2] = "+e", [3] = "-e" };
        if (shared.EccentricitySteps != null &&
            shared.EccentricitySteps.TryGetValue(patternName, out Dictionary<int, string>? found))
        {
            steps = found;
        }
        Dictionary<int, double> baseShears = PatternBaseShears(baseReactionRows, patternName, column.Info.Direction,
                                                               steps.Keys.ToList());
        shared.EtabsBaseShear_kN![patternName] = baseShears;
        Log.Write($"ETABS base shear of '{patternName}' per step: {string.Join(", ", baseShears)}");
        if (!baseShears.ContainsKey(1))
        {
            result.AddMessage(Status.Block, $"No '{BaseReactionsTable}' value (column 'F{column.Info.Direction.ToUpperInvariant()}'," +
                                            $" Step Number 1) for '{patternName}'. Run the analysis with this " +
                                            "pattern, then Re-check.");
            return;
        }
        column.VEtabs_kN = baseShears[1];
        column.Ratio = column.VEtabs_kN.Value / column.VHand_kN;      // = implied ETABS scale factor
    }

    /// <summary>Design patterns: ETABS lower than the code value -> FAIL. Higher -> NOTE.</summary>
    private static void CompareWithEtabs(Column column, StepResult result)
    {
        if (column.Ratio == null)
        {
            return;
        }
        double tolerance = Settings.BaseShearMatchTolerance;
        double difference = column.Ratio.Value - 1.0;
        string limitText = $"ETABS/hand within ±{tolerance * 100:F0}%";
        Status status;
        if (difference < -tolerance)
        {
            status = Status.Fail;
            result.AddMessage(Status.Fail, $"{column.Info.Label}: ETABS base shear {column.VEtabs_kN:F0} kN is " +
                                           $"below the code value {column.VHand_kN:F0} kN (code minimum not met, " +
                                           "NSCP 208.5.2.1 (verify)). Check W, T, Ca/Cv, I and R in the " +
                                           "auto-seismic pattern, run, then Re-check.");
        }
        else if (difference > tolerance)
        {
            status = Status.Note;
            result.AddMessage(Status.Note, $"{column.Info.Label}: ETABS base shear is {difference * 100:F1}% higher than the " +
                                           "hand value (conservative).");
        }
        else
        {
            status = Status.Pass;
        }
        result.AddLine($"{column.Info.Label}: ETABS V / hand V", Math.Round(column.Ratio.Value, 4), "", limitText, status);
    }

    /// <summary>Drift patterns: only REPORT V_ETABS / V_static (the case may carry 0.7R; nothing is guessed).</summary>
    private static void ReportDriftScaleFactor(Column column, StepResult result)
    {
        if (column.Ratio == null)
        {
            return;
        }
        result.AddLine($"{column.Info.Label}: implied ETABS scale factor V_ETABS / V_static", Math.Round(column.Ratio.Value, 4));
        result.AddMessage(Status.Note, $"{column.Info.Label}: ETABS V = {column.VEtabs_kN:F1} kN = " +
                                       $"{column.Ratio:F4} x the hand value {column.VHand_kN:F1} kN (information " +
                                       "only). Step 7 uses the exact scaling ΔM / h = ETABS drift ratio x 0.7R x " +
                                       "V_static / V_ETABS (NSCP Eq. 208-17 (verify)), whatever factor the load " +
                                       "case carries.");
    }

    /// <summary>StaticV_kN, EtabsV_kN (raw) and, for design columns, the period used.</summary>
    private static void SaveInShared(Column column, Shared shared)
    {
        shared.StaticV_kN![column.Info.Key] = column.VHand_kN;
        shared.EtabsV_kN![column.Info.Key] = column.VEtabs_kN;
        if (!column.Info.IsDrift)
        {
            shared.PeriodTDesign_s![column.Info.Direction] = column.TUsed_s;   // "design_x" -> PeriodTDesign_s["x"]
        }
    }

    // ============================================================================ report table
    /// <summary>Number rounded for the table; null (equation not applied / no value) shows as "-".</summary>
    private static object? Show(object? value, int digits = 1)
    {
        if (value == null)
        {
            return "-";
        }
        if (value is double number)
        {
            return Math.Round(number, digits);
        }
        return value;
    }

    /// <summary>A number from the "(1/3)" auto-seismic row of this column's pattern, or null.</summary>
    private static double? VariantValue(Column column, string columnName)
    {
        if (column.VariantRow == null)
        {
            return null;
        }
        return EtabsTables.Number(column.VariantRow, columnName);
    }

    /// <summary>The value of one summary-table row for one column.</summary>
    private static object? ColumnValue(Column column, string key)
    {
        switch (key)
        {
            case "pattern": return column.Pattern;
            case "W": return column.W_kN;
            case "hn": return column.Hn_m;
            case "T_modal": return column.TModal_s;
            case "Ta": return column.Ta_s;
            case "T_cap": return column.TCap_s;
            case "T_used": return column.TUsed_s;
            case "eq_208_8": return column.Shears.Eq208_8;
            case "eq_208_9": return column.Shears.Eq208_9;
            case "eq_208_10": return column.Shears.Eq208_10;      // null when not applied (drift)
            case "eq_208_11": return column.Shears.Eq208_11;      // null when not applied (Zone 2)
            case "governing": return column.Shears.Governing;
            case "V_hand": return column.VHand_kN;
            case "Ft": return column.Ft_kN;
            case "V_etabs": return column.VEtabs_kN;
            case "ratio": return column.Ratio;
            default: return null;
        }
    }

    /// <summary>One row per quantity, one column per Design X / Design Y / Drift X / Drift Y.</summary>
    private static void AddSummaryTable(List<Column> columns, StepResult result)
    {
        List<List<object?>> tableRows = new();
        foreach (SummaryRow rowInfo in SummaryTableRows)
        {
            List<object?> tableRow = new() { rowInfo.Title };
            foreach (Column column in columns)
            {
                tableRow.Add(Show(ColumnValue(column, rowInfo.Key), rowInfo.Digits));
            }
            tableRows.Add(tableRow);
        }
        foreach (KeyValuePair<string, string> item in VariantRows)
        {
            List<object?> tableRow = new() { item.Key };
            foreach (Column column in columns)
            {
                tableRow.Add(Show(VariantValue(column, item.Value), 4));
            }
            tableRows.Add(tableRow);
        }
        List<string> headers = new() { "Item" };
        foreach (Column column in columns)
        {
            headers.Add(column.Info.Label);
        }
        result.AddTable("Static base shear: hand calculation vs ETABS", headers, tableRows);
        foreach (Column column in columns)
        {
            result.AddLine($"{column.Info.Label}: V = {column.Shears.Governing} governs",
                           Math.Round(column.VHand_kN, 1), "kN");
        }
    }

    /// <summary>WARN if ETABS 'Weight Used' is not the W of step 1 (mass source or story range differ).</summary>
    private static void CheckWeightUsed(List<Column> columns, StepResult result)
    {
        foreach (Column column in columns)
        {
            double? weightUsed_kN = VariantValue(column, "Weight Used");
            if (weightUsed_kN == null)
            {
                continue;
            }
            if (Math.Abs(weightUsed_kN.Value / column.W_kN - 1.0) > Settings.BaseShearMatchTolerance)
            {
                result.AddMessage(Status.Warn, $"{column.Info.Label}: ETABS 'Weight Used' {weightUsed_kN:F0} kN differs " +
                                               $"from W = {column.W_kN:F0} kN (step 1). Check the mass source and " +
                                               "the story range of the pattern.");
            }
        }
    }
}
