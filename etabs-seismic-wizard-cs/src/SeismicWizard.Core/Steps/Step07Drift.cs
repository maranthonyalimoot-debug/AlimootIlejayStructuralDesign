// Step07Drift.cs - STEP 7: story drift check, static (ELF) and response spectrum (RS).
//
// Used by: StepList.cs (the wizard).
//
// What it does
//     For every story in the seismic range it checks
//         ΔM = 0.7 R ΔS                                       // NSCP Eq. 208-17 (verify) / UBC Eq. 30-17
//         ΔM / h <= 0.025 (T < 0.7 s) or 0.020 (T >= 0.7 s)   // NSCP 208.5.10.2 (verify) / UBC 1630.10.2
//     T for the limit = modal period of that direction (PeriodT_s["x"] / PeriodT_s["y"]).
//     Any DCR > 1 -> BLOCK (the user's rule: go on only when drift passes).
//
// Story range
//     A drift pattern may have its own story range in ETABS (e.g. ground to the lower roof only,
//     while the design pattern goes to the upper roof). Drift is checked over the stories of the
//     drift pattern's own range (Shared.PatternStoryRange); a NOTE says so when it differs.
//
// Static drift (lead decision D3: exact linear scaling, no guessing)
//     The drift pattern of each direction (e.g. EX_DRIFT), or the design pattern if the model has
//     no drift pattern. Each eccentricity step (no e, +e, -e) separately. ETABS results are linear,
//     so the ETABS drift is scaled to the hand-calculated static drift base shear:
//         ΔS / h = ETABS drift x V_static_drift / V_ETABS
//         ΔM / h = ETABS drift x 0.7R x V_static_drift / V_ETABS
//     V_ETABS = raw ETABS base shear of that pattern and step, from Shared.EtabsBaseShear_kN
//     (step 4). If that is missing, "Base Reactions" is read here instead.
//     (If the load case already carries 0.7R, V_ETABS = 0.7R x V_static and the scale is 1.0.)
//
// RS drift
//     The scaled drift combinations (_SCALED_SPECX_DRIFT / _SCALED_SPECY_DRIFT), Step Type Max.
//     0.7R inside the combination? Step 6 decided it: Shared.RsScaling[key].Includes07R.
//     "DCR at 100% scaling" = DCR x factor_needed_100 / factor_now (what the DCR would be if the
//     combination were scaled to 100 % of the static base shear).
//
// About the ETABS "Story Drifts" table
//     "Drift" is the largest drift of all points of the story (corner drift), and it is already a
//     RATIO (story drift / story height), not a length.
//
// ETABS tables read
//     "Story Drifts", "Base Reactions" (only if EtabsBaseShear_kN is missing),
//     "Diaphragm Max Over Avg Drifts" (optional, info only)
//
// Shared values
//     reads  : SeismicStories, Patterns, ScaledCombos, RsScaling, PeriodT_s, SeismicParams.R,
//              StaticV_kN; optional: EtabsBaseShear_kN, EccentricitySteps, DynamicRequired,
//              PatternStoryRange (drift is checked over the drift pattern's own stories)
//     writes : DriftMaxDcr  (largest DCR of all drift results)

namespace SeismicWizard.Steps;

public class Step07Drift : IStep
{
    public string Title => "7 - Story Drift";

    public string[] Needs => new[]
    {
        nameof(Shared.SeismicStories), nameof(Shared.Patterns), nameof(Shared.ScaledCombos),
        nameof(Shared.RsScaling), nameof(Shared.PeriodT_s), nameof(Shared.SeismicParams),
        nameof(Shared.StaticV_kN),
    };

    public string[] Writes => new[] { nameof(Shared.DriftMaxDcr) };

    private static readonly int[] StepNumbers = { 1, 2, 3 };    // no e, +e, -e (see EtabsTables.EccentricityLabel)

    private static readonly List<string> TableHeaders = new()
    {
        "Result", "Story", "ETABS Drift (ratio)", "Scale to ΔM/h", "ΔM / h", "Limit",
        "DCR", "DCR at 100% scaling", "OK?",
    };

    /// <summary>One drift check: one story of one pattern step or RS combination.</summary>
    private class DriftCheck
    {
        public string Label { get; init; } = "";
        public string Story { get; init; } = "";
        public double DriftEtabs { get; init; }        // ETABS drift ratio
        public double ScaleToM { get; init; }          // turns the ETABS drift ratio into ΔM / h
        public double DriftM { get; init; }            // ΔM / h
        public double Limit { get; init; }             // allowed ΔM / h
        public double Dcr { get; init; }               // (ΔM / h) / limit
        public double? Dcr100 { get; init; }           // DCR if the RS combo were scaled to 100 % (RS only)
    }

    public StepResult Run(IModel model, Shared shared)
    {
        StepResult result = new(Title);
        List<Row> driftRows = EtabsTables.ReadTable(model, "Story Drifts", result);
        double largestDcr = 0.0;
        foreach (string direction in new[] { "x", "y" })
        {
            double limitRatio = LimitLine(result, shared, direction);
            NoteDriftRange(result, shared, direction);
            List<DriftCheck> staticChecks = StaticDrifts(model, shared, result, driftRows, direction);
            double dcr = Report(result, $"Static drift {direction.ToUpper()}", staticChecks, limitRatio);
            largestDcr = Math.Max(largestDcr, dcr);
            List<DriftCheck> rsChecks = RsDrifts(shared, result, driftRows, direction);
            dcr = Report(result, $"RS drift {direction.ToUpper()}", rsChecks, limitRatio);
            largestDcr = Math.Max(largestDcr, dcr);
        }
        shared.DriftMaxDcr = largestDcr;
        Log.Write($"Drift: largest DCR = {largestDcr:F3}");
        DiaphragmInfo(model, shared, result);
        ClosingNotes(result, shared);
        return result;
    }

    /// <summary>Report the stories checked for drift when the drift pattern's range is not the design range.</summary>
    private static void NoteDriftRange(StepResult result, Shared shared, string direction)
    {
        string driftPattern = shared.Patterns!.GetValueOrDefault("drift_" + direction, "");
        if (driftPattern == "")
        {
            return;
        }
        List<string> driftStories = StoriesOf(shared, driftPattern);
        if (driftStories.Count == shared.SeismicStories!.Count || driftStories.Count == 0)
        {
            return;
        }
        // Stories are top first: the last one is the lowest.
        result.AddMessage(Status.Note, $"Drift {direction.ToUpper()} is checked over the stories of '{driftPattern}' " +
                                       $"as set in ETABS: {driftStories[^1]} to {driftStories[0]}.");
    }

    // ================================================================= one check
    /// <summary>Add the drift limit line for one direction and return the limit (ratio of h).</summary>
    private static double LimitLine(StepResult result, Shared shared, string direction)
    {
        double periodT = shared.PeriodT_s![direction];
        double limitRatio = Nscp2015.DriftLimitRatio(periodT);    // NSCP 208.5.10.2 (verify)
        result.AddLine($"Drift limit {direction.ToUpper()} (T = {periodT} s)", limitRatio, "x h", "", Status.Pass);
        return limitRatio;
    }

    /// <summary>
    /// One drift check. scaleToM turns the ETABS drift ratio into ΔM / h.
    /// scaleTo100 = factor_needed_100 / factor_now (RS only), null if not known.
    /// </summary>
    private static DriftCheck MakeDriftCheck(string label, string story, double driftEtabs, double scaleToM,
        double limitRatio, double? scaleTo100 = null)
    {
        double driftM = driftEtabs * scaleToM;           // ΔM / h
        double dcr = driftM / limitRatio;                // DCR = (ΔM / h) / limit
        double? dcr100 = null;
        if (scaleTo100 != null)
        {
            dcr100 = dcr * scaleTo100.Value;             // DCR if the combo is scaled to 100 %
        }
        return new DriftCheck
        {
            Label = label, Story = story, DriftEtabs = driftEtabs, ScaleToM = scaleToM,
            DriftM = driftM, Limit = limitRatio, Dcr = dcr, Dcr100 = dcr100,
        };
    }

    /// <summary>Largest ETABS "Drift" (ratio) for one case / story / direction (/ step). null if none.</summary>
    private static double? LargestDrift(List<Row> driftRows, string caseName, string story, string direction,
        int? stepNumber = null, string? stepType = null)
    {
        List<Row> rows = EtabsTables.SelectRows(driftRows, caseName: caseName, story: story,
            direction: direction.ToUpper(), stepNumber: stepNumber, stepType: stepType);
        return EtabsTables.LargestAbs(rows, "Drift");
    }

    // ================================================================= static drift
    /// <summary>(pattern name, StaticV_kN key) for the static drift check of one direction.</summary>
    private static (string Pattern, string StaticKey) StaticPattern(Shared shared, string direction, StepResult result)
    {
        string driftPattern = shared.Patterns!.GetValueOrDefault("drift_" + direction, "");
        if (driftPattern != "")
        {
            return (driftPattern, "drift_" + direction);
        }
        string designPattern = shared.Patterns!.GetValueOrDefault("design_" + direction, "");
        result.AddMessage(Status.Note, $"No drift pattern in {direction.ToUpper()}: the design pattern " +
                                       $"'{designPattern}' is used, scaled to the DESIGN base shear (it " +
                                       "uses the capped design period), so this check is conservative.");
        return (designPattern, "design_" + direction);
    }

    /// <summary>Check the 3 eccentricity steps of the static pattern in one direction. Returns checks.</summary>
    private static List<DriftCheck> StaticDrifts(IModel model, Shared shared, StepResult result,
        List<Row> driftRows, string direction)
    {
        (string pattern, string staticKey) = StaticPattern(shared, direction, result);
        Dictionary<int, double> baseShears_kN = EtabsBaseShears_kN(model, shared, result, pattern, direction);
        List<DriftCheck> checks = new();
        foreach (int stepNumber in StepNumbers)
        {
            Dictionary<string, double> drifts = StoryDrifts(shared, driftRows, pattern, direction, stepNumber);
            if (drifts.Count == 0)
            {
                continue;                                 // this step is not in the results
            }
            double? V_etabs_kN = baseShears_kN.TryGetValue(stepNumber, out double found) ? found : null;
            double? scaleToM = StaticScale(shared, result, pattern, staticKey, stepNumber, V_etabs_kN);
            if (scaleToM == null)
            {
                continue;
            }
            string label = $"{pattern} ({EtabsTables.EccentricityLabel(shared, pattern, stepNumber)})";
            foreach (KeyValuePair<string, double> drift in drifts)
            {
                checks.Add(MakeDriftCheck(label, drift.Key, drift.Value, scaleToM.Value, Limit(shared, direction)));
            }
        }
        if (checks.Count == 0)
        {
            result.AddMessage(Status.Block, $"No usable 'Story Drifts' rows for '{pattern}' in " +
                                            $"{direction.ToUpper()}. Run the analysis, then Re-check.");
        }
        return checks;
    }

    /// <summary>The stories of a pattern's own range (step 0); the building's seismic stories if unknown.</summary>
    private static List<string> StoriesOf(Shared shared, string pattern)
    {
        if (shared.PatternStoryRange != null &&
            shared.PatternStoryRange.TryGetValue(pattern, out StoryRange? storyRange))
        {
            return storyRange.Stories;
        }
        return shared.SeismicStories!;
    }

    /// <summary>{story: ETABS drift ratio} of one pattern step, stories of the pattern's range only, top first.</summary>
    private static Dictionary<string, double> StoryDrifts(Shared shared, List<Row> driftRows, string pattern,
        string direction, int stepNumber)
    {
        Dictionary<string, double> drifts = new();
        foreach (string story in StoriesOf(shared, pattern))
        {
            double? drift = LargestDrift(driftRows, pattern, story, direction, stepNumber);
            if (drift != null)
            {
                drifts[story] = drift.Value;
            }
        }
        return drifts;
    }

    /// <summary>Drift limit ratio for one direction (from the modal period).</summary>
    private static double Limit(Shared shared, string direction)
    {
        return Nscp2015.DriftLimitRatio(shared.PeriodT_s![direction]);
    }

    /// <summary>
    /// Factor that turns the ETABS drift ratio of one pattern step into ΔM / h (lead D3):
    ///     scale = 0.7 R x V_static / V_ETABS        // ΔM = 0.7 R ΔS, NSCP Eq. 208-17 (verify)
    /// null if the ETABS base shear is not known (BLOCK added).
    /// </summary>
    private static double? StaticScale(Shared shared, StepResult result, string pattern, string staticKey,
        int stepNumber, double? V_etabs_kN)
    {
        if (V_etabs_kN == null || V_etabs_kN == 0)
        {
            result.AddMessage(Status.Block, $"No ETABS base shear for '{pattern}' step {stepNumber} " +
                                            "in 'Base Reactions'. Run the analysis (or export " +
                                            "'Base Reactions'), then Re-check.");
            return null;
        }
        double R = shared.SeismicParams!.R;
        double V_static_kN = shared.StaticV_kN![staticKey];
        double scaleToM = 0.7 * R * V_static_kN / V_etabs_kN.Value;
        if (stepNumber == 1)
        {
            result.AddMessage(Status.Note, $"{pattern}: V_ETABS = {V_etabs_kN.Value:N1} kN, V_static = " +
                                           $"{V_static_kN:N1} kN, so ΔM/h = ETABS drift x 0.7R x " +
                                           $"V_static / V_ETABS = ETABS drift x {scaleToM:F4}.");
        }
        return scaleToM;
    }

    /// <summary>
    /// {step number: raw ETABS base shear, kN} of a pattern. From step 4 (EtabsBaseShear_kN)
    /// if it is there, else read from "Base Reactions" here (column FX or FY).
    /// </summary>
    private static Dictionary<int, double> EtabsBaseShears_kN(IModel model, Shared shared, StepResult result,
        string pattern, string direction)
    {
        if (shared.EtabsBaseShear_kN != null &&
            shared.EtabsBaseShear_kN.TryGetValue(pattern, out Dictionary<int, double>? fromStep4) &&
            fromStep4.Count > 0)
        {
            return fromStep4;
        }
        List<Row> baseRows = EtabsTables.ReadTable(model, "Base Reactions", result);
        string column = "F" + direction.ToUpper();
        Dictionary<int, double> baseShears_kN = new();
        foreach (int stepNumber in StepNumbers)
        {
            double? V_kN = EtabsTables.LargestAbs(EtabsTables.SelectRows(baseRows, caseName: pattern, stepNumber: stepNumber), column);
            if (V_kN != null)
            {
                baseShears_kN[stepNumber] = V_kN.Value;
            }
        }
        if (baseShears_kN.Count == 0)                     // a pattern with only one step
        {
            double? V_kN = EtabsTables.LargestAbs(EtabsTables.SelectRows(baseRows, caseName: pattern), column);
            if (V_kN != null)
            {
                baseShears_kN[1] = V_kN.Value;
            }
        }
        return baseShears_kN;
    }

    // ================================================================= RS drift
    /// <summary>(combo name, RsScaling key) for the RS drift check of one direction. combo "" = none.</summary>
    private static (string Combo, string Key) RsCombo(Shared shared, string direction, StepResult result)
    {
        string driftKey = "drift_" + direction;
        string designKey = "design_" + direction;
        string driftCombo = shared.ScaledCombos!.GetValueOrDefault(driftKey, "");
        if (driftCombo != "")
        {
            return (driftCombo, driftKey);
        }
        string combo = shared.ScaledCombos!.GetValueOrDefault(designKey, "");
        if (combo != "")
        {
            result.AddMessage(Status.Note, $"No RS drift combination in {direction.ToUpper()}: the design " +
                                           $"combination '{combo}' is used with ΔM = 0.7R x drift.");
        }
        return (combo, designKey);
    }

    /// <summary>(scale to ΔM/h, scale to 100 %) for an RS combination, using step 6's decision.</summary>
    private static (double ScaleToM, double? ScaleTo100) RsScale(Shared shared, StepResult result, string combo, string key)
    {
        double R = shared.SeismicParams!.R;
        RsScaling? scaling = shared.RsScaling!.GetValueOrDefault(key);
        if (scaling == null || scaling.FactorNow == null)
        {
            result.AddMessage(Status.Note, $"{combo}: step 6 could not read its scale factor, so 0.7R is " +
                                           "assumed NOT to be inside it (ΔM = 0.7R x drift).");
        }
        double scaleToM = 0.7 * R;                       // ΔM = 0.7 R ΔS, NSCP Eq. 208-17 (verify)
        if (scaling != null && scaling.Includes07R)
        {
            scaleToM = 1.0;                              // ETABS drift is already ΔM
        }
        double? scaleTo100 = null;
        if (scaling != null && scaling.FactorNow != null && scaling.FactorNow != 0)
        {
            double factorNow = scaling.FactorNow.Value;
            scaleTo100 = scaling.FactorNeeded100 / factorNow;
            result.AddLine($"RS scale factor used ({combo})", Math.Round(factorNow, 4), "", "", Status.Pass);
        }
        return (scaleToM, scaleTo100);
    }

    /// <summary>Check the scaled RS drift combination of one direction. Returns checks.</summary>
    private static List<DriftCheck> RsDrifts(Shared shared, StepResult result, List<Row> driftRows, string direction)
    {
        (string combo, string key) = RsCombo(shared, direction, result);
        if (combo == "")
        {
            ReportNoRsCombo(result, shared, direction);
            return new List<DriftCheck>();
        }
        (double scaleToM, double? scaleTo100) = RsScale(shared, result, combo, key);
        string staticPattern = shared.Patterns!.GetValueOrDefault("drift_" + direction, "");
        if (staticPattern == "")
        {
            staticPattern = shared.Patterns!.GetValueOrDefault("design_" + direction, "");
        }
        List<DriftCheck> checks = new();
        foreach (string story in StoriesOf(shared, staticPattern))     // same stories as the static drift check
        {
            double? drift = LargestDrift(driftRows, combo, story, direction, stepType: "Max");
            if (drift != null)
            {
                checks.Add(MakeDriftCheck(combo, story, drift.Value, scaleToM, Limit(shared, direction), scaleTo100));
            }
        }
        if (checks.Count == 0)
        {
            result.AddMessage(Status.Warn, $"No 'Story Drifts' rows for '{combo}'. Select it for " +
                                           "display in ETABS (or export it), then Re-check.");
        }
        return checks;
    }

    /// <summary>No scaled RS combination: WARN if a dynamic analysis is required, else NOTE.</summary>
    private static void ReportNoRsCombo(StepResult result, Shared shared, string direction)
    {
        Status status = shared.DynamicRequired == true ? Status.Warn : Status.Note;
        string settingsName = Settings.ScaledRsComboDriftX;
        if (direction == "y")
        {
            settingsName = Settings.ScaledRsComboDriftY;
        }
        result.AddMessage(status, $"No scaled RS combination in {direction.ToUpper()}: RS drift not " +
                                  $"checked. Make a combination named '{settingsName}' (or change " +
                                  "the name in Settings.cs), run, then Re-check.");
    }

    // ================================================================= reporting
    /// <summary>One row of a drift table (same order as TableHeaders).</summary>
    private static List<object?> TableRow(DriftCheck check)
    {
        object dcr100Text = "-";
        if (check.Dcr100 != null)
        {
            dcr100Text = Math.Round(check.Dcr100.Value, 3);
        }
        return new List<object?>
        {
            check.Label, check.Story, Math.Round(check.DriftEtabs, 6),
            Math.Round(check.ScaleToM, 4), Math.Round(check.DriftM, 5), check.Limit,
            Math.Round(check.Dcr, 3), dcr100Text, check.Dcr > 1.0 ? "NG" : "OK",
        };
    }

    /// <summary>Add a detail table and one summary line. Returns the largest DCR (0 if no checks).</summary>
    private static double Report(StepResult result, string title, List<DriftCheck> checks, double limitRatio)
    {
        List<List<object?>> tableRows = new();
        List<string> failing = new();
        double largestDcr = 0.0;
        foreach (DriftCheck check in checks)
        {
            tableRows.Add(TableRow(check));
            largestDcr = Math.Max(largestDcr, check.Dcr);
            if (check.Dcr > 1.0)
            {
                failing.Add($"{check.Story} {check.Label} (DCR {check.Dcr:F2})");
            }
        }
        result.AddTable(title, TableHeaders, tableRows);
        if (checks.Count == 0)
        {
            return 0.0;
        }
        Status status = failing.Count > 0 ? Status.Block : Status.Pass;
        result.AddLine($"{title}: max DCR", Math.Round(largestDcr, 3), "", $"<= 1.0 (limit {limitRatio})", status);
        if (failing.Count > 0)
        {
            result.AddMessage(Status.Block, $"{title} fails at: " + string.Join("; ", failing) +
                                            ". Stiffen the structure (or review mass), re-run ETABS, " +
                                            "then Re-check.");
        }
        return largestDcr;
    }

    /// <summary>Info only: the diaphragm max/avg drift table for the static drift patterns, if exported.</summary>
    private static void DiaphragmInfo(IModel model, Shared shared, StepResult result)
    {
        List<Row> rows = EtabsTables.ReadTable(model, "Diaphragm Max Over Avg Drifts", result, required: false);
        if (rows.Count == 0)
        {
            return;
        }
        List<List<object?>> tableRows = new();
        foreach (string direction in new[] { "x", "y" })
        {
            string pattern = shared.Patterns!.GetValueOrDefault("drift_" + direction, "");
            if (pattern == "")
            {
                pattern = shared.Patterns!.GetValueOrDefault("design_" + direction, "");
            }
            foreach (Row row in EtabsTables.SelectRows(rows, caseName: pattern))
            {
                if (EtabsTables.NameInList(EtabsTables.Text(row, "Story"), shared.SeismicStories!))
                {
                    tableRows.Add(new List<object?>
                    {
                        pattern, row.Get("Step Number"), row.Get("Story"), row.Get("Item"),
                        row.Get("Max Drift"), row.Get("Avg Drift"), row.Get("Ratio"),
                    });
                }
            }
        }
        result.AddTable("Info: Diaphragm Max Over Avg Drifts (static patterns)",
            new List<string> { "Case", "Step", "Story", "Item", "Max Drift", "Avg Drift", "Ratio" },
            tableRows);
    }

    /// <summary>NOTEs about which drift is used and which procedure governs.</summary>
    private static void ClosingNotes(StepResult result, Shared shared)
    {
        result.AddMessage(Status.Note, "Drift uses the ETABS 'Drift' column of 'Story Drifts' = largest " +
                                       "point (corner) drift ratio, not the drift at the center of mass.");
        if (shared.DynamicRequired == true)
        {
            result.AddMessage(Status.Note, "A dynamic analysis is required (step 5), so the RS drift " +
                                           "governs and the static drift is for reference. Any DCR > 1 " +
                                           "still stops the wizard (BLOCK).");
        }
    }
}
