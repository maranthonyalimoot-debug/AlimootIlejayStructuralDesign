// Step05Irregularity.cs - STEP 5: irregularities -> torsion -> analysis procedure.
//
// Used by: StepList.cs.
//
// What it does
//     A. Torsion (plan irregularity Type 1, NSCP Table 208-10 (verify) / UBC Table 16-M)
//        - Irregular if δmax / δavg > 1.2 at any story in the seismic range, for ANY of the three
//          eccentricity steps (no e, +e, -e). From "Story Max Over Avg Drifts".
//        - Ax = (δmax / 1.2 δavg)^2, 1.0 <= Ax <= 3.0 (NSCP Eq. 208-18 (verify), UBC Eq. 30-16),
//          from displacements WITH 5% accidental eccentricity, Ax = 1, no iteration (lead decision D1;
//          UBC Table 16-M Type 1 "including accidental torsion"; ASCE 7-16 12.8.4.3).
//          The model's eccentricity e_model (Ecc Ratio) is usually not 5%, so per story and per step
//          k = +e, -e the displacements are brought to 5% (linear, Nscp2015.DisplacementAt5Percent):
//              δ5 = δ0 + (0.05 / e_model) x (δk - δ0)
//          Governing Ax = largest over the seismic stories and +e / -e. Ax with the ±e displacements
//          used directly is shown as an upper bound (for information).
//          e_model below 5% = BLOCK (below the code minimum).
//        - Required eccentricity = 0.05 Ax. The Ecc Ratio of the design AND drift patterns must be at
//          least that, else BLOCK. The RS cases' diaphragm eccentricity must be too (NOTE).
//     B. Vertical irregularities (NSCP Table 208-9 (verify) / UBC Table 16-L)
//        - Type 1 soft story from "Story Stiffness"; Type 2 mass from step 1 masses
//          (a roof lighter than the floor below is not considered).
//        - Drift-ratio exception: if no story drift ratio is more than 1.3 x the story above
//          (top two stories not checked), Types 1 and 2 are waived (NSCP 208.4.5.3 (verify)).
//        - Types 3, 4, 5 and plan Types 2 to 5 need geometry / strength: "Engineer to confirm".
//     C. Sanity check of "Story Forces" (EtabsTables.SectionCutProblems).
//     D. Procedure: is dynamic analysis required? (Nscp2015.DynamicAnalysisRequired, 75 m)
//        The number of stories counted is the number in the seismic range only.
//
// ETABS tables read
//     "Story Max Over Avg Drifts", "Story Max Over Avg Displacements", "Story Stiffness",
//     "Story Drifts", "Story Forces" (optional), "Diaphragm Max Over Avg Drifts" (optional),
//     "Load Case Definitions - Response Spectrum" (optional, RS diaphragm eccentricity)
//
// Shared values read     Patterns, AutoSeismic, EccentricitySteps (optional), RsCases (optional),
//                        SeismicStories, Hn_m, StoryMass_ton, PeriodT_s, SeismicParams
// Shared values written  IsIrregular, Irregularities, Ax["x"], Ax["y"], RequiredEccentricity, DynamicRequired

namespace SeismicWizard.Steps;

public class Step05Irregularity : IStep
{
    public string Title => "5 - Irregularities, Torsion and Procedure";

    public string[] Needs => new[]
    {
        nameof(Shared.Patterns), nameof(Shared.AutoSeismic), nameof(Shared.SeismicStories), nameof(Shared.Hn_m),
        nameof(Shared.StoryMass_ton), nameof(Shared.PeriodT_s), nameof(Shared.SeismicParams),
    };

    public string[] Writes => new[]
    {
        nameof(Shared.IsIrregular), nameof(Shared.Irregularities), nameof(Shared.Ax),
        nameof(Shared.RequiredEccentricity), nameof(Shared.DynamicRequired),
    };

    private const string MaxAvgDriftsTable = "Story Max Over Avg Drifts";
    private const string MaxAvgDisplacementsTable = "Story Max Over Avg Displacements";
    private const string StiffnessTable = "Story Stiffness";
    private const string StoryDriftsTable = "Story Drifts";
    private const string StoryForcesTable = "Story Forces";
    private const string DiaphragmTable = "Diaphragm Max Over Avg Drifts";
    private const string RsCaseTable = "Load Case Definitions - Response Spectrum";
    private static readonly string[] EccOverwriteColumns = { "Ecc Overwrite Story", "Ecc Overwrite Diaphragm", "Ecc Overwrite Length" };

    // Which patterns (keys of Shared.Patterns) belong to each direction.
    private static readonly Dictionary<string, string[]> PatternKeys = new()
    {
        ["x"] = new[] { "design_x", "drift_x" },
        ["y"] = new[] { "design_y", "drift_y" },
    };

    private static readonly string[] EngineerToConfirm =
    {
        "Vertical Type 3 - Vertical geometric irregularity",
        "Vertical Type 4 - In-plane discontinuity in vertical lateral-force-resisting elements",
        "Vertical Type 5 - Discontinuity in capacity (weak story)",
        "Plan Type 2 - Re-entrant corners",
        "Plan Type 3 - Diaphragm discontinuity",
        "Plan Type 4 - Out-of-plane offsets",
        "Plan Type 5 - Nonparallel systems",
    };

    /// <summary>δmax and δavg of one story for one eccentricity step.</summary>
    private record Displacement(double Max, double Avg);

    /// <summary>Ratios and Ax of one story (one row of the Ax table). A ratio is null when δavg is 0.</summary>
    private class StoryAx
    {
        public string Story { get; init; } = "";
        public double? RatioNoE { get; init; }
        public double? RatioPlusE { get; set; }
        public double? RatioMinusE { get; set; }
        public double? Ratio5PlusE { get; set; }      // at 5% eccentricity
        public double? Ratio5MinusE { get; set; }
        public double Ax5 { get; set; }               // Ax at 5%, larger of +e and -e
        public double AxDirect { get; set; }          // Ax with ±e used directly, larger of +e and -e
    }

    public StepResult Run(IModel model, Shared shared)
    {
        StepResult result = new(Title);
        List<List<object?>> summaryRows = new();      // rows of the irregularity summary table
        List<string> irregularities = new();          // text for every irregularity that counts
        CheckTorsion(model, shared, result, summaryRows, irregularities);
        ShowDiaphragmRatios(model, shared, result);
        bool verticalFound = CheckVertical(model, shared, result, summaryRows, irregularities);
        foreach (string item in EngineerToConfirm)
        {
            summaryRows.Add(new List<object?> { item, "-", "Engineer to confirm", "" });
        }
        result.AddMessage(Status.Note, "Vertical Types 3, 4, 5 and plan Types 2 to 5 need the geometry and " +
                                       "strength of the building. Engineer to confirm them.");
        result.AddTable("Irregularity summary", new List<string> { "Irregularity", "Direction", "Result", "Where" },
                        summaryRows);
        CheckStoryForces(model, shared, result);

        shared.Irregularities = irregularities;
        shared.IsIrregular = irregularities.Count > 0;
        CheckProcedure(shared, verticalFound, result);
        return result;
    }

    // ============================================================================ small helpers
    /// <summary>Largest |value| of `column` for one pattern and story (null if missing).</summary>
    private static double? StoryValue(List<Row> rows, string patternName, string story, string column,
        int? stepNumber = null, string? direction = null)
    {
        List<Row> selected = EtabsTables.SelectRows(rows, caseName: patternName, story: story, stepNumber: stepNumber,
                                                    direction: direction);
        return EtabsTables.LargestAbs(selected, column);
    }

    /// <summary>Ecc Ratio typed in the auto-seismic pattern (parent row), or null if blank.</summary>
    private static double? EccentricityRatio(Shared shared, string patternName)
    {
        Row parentRow = shared.AutoSeismic![patternName].Parent;
        return EtabsTables.ToNumber(EtabsTables.GetValue(parentRow, "Ecc Ratio", "Eccentricity Ratio"));
    }

    /// <summary>{"no e": 1, "+e": 2, "-e": 3}: the Step Number of each eccentricity label (from step 0).</summary>
    private static Dictionary<string, int> StepNumbers(Shared shared, string patternName)
    {
        Dictionary<string, int> stepNumbers = new();
        foreach (int stepNumber in new[] { 1, 2, 3 })
        {
            stepNumbers[EtabsTables.EccentricityLabel(shared, patternName, stepNumber)] = stepNumber;
        }
        return stepNumbers;
    }

    /// <summary>The "Step Number" cell of a row as a whole number (0 if blank).</summary>
    private static int StepNumberOf(Row row)
    {
        return (int)EtabsTables.ToNumber(row.Get("Step Number"), 0.0);
    }

    /// <summary>Rounded number for a table, or "-" when there is no value.</summary>
    private static object RoundOrDash(double? value, int digits = 4)
    {
        if (value == null)
        {
            return "-";
        }
        return Math.Round(value.Value, digits);
    }

    // ============================================================================ A. torsion
    /// <summary>Torsional irregularity, Ax on the 5% basis, and the eccentricity gate.</summary>
    private static void CheckTorsion(IModel model, Shared shared, StepResult result, List<List<object?>> summaryRows,
        List<string> irregularities)
    {
        List<Row> driftRows = EtabsTables.ReadTable(model, MaxAvgDriftsTable, result);
        List<Row> displacementRows = EtabsTables.ReadTable(model, MaxAvgDisplacementsTable, result);
        Dictionary<string, double?> AxValues = new();
        foreach (string direction in new[] { "x", "y" })
        {
            string patternName = shared.Patterns!["design_" + direction];
            bool isIrregular = TorsionRatioCheck(driftRows, shared, patternName, direction, result,
                                                 summaryRows, irregularities);
            AxValues[direction] = GoverningAx(displacementRows, shared, patternName, direction, isIrregular, result);
        }
        if (AxValues["x"] == null || AxValues["y"] == null)
        {
            return;                          // BLOCK already given; Ax is not written
        }
        double AxX = AxValues["x"]!.Value;
        double AxY = AxValues["y"]!.Value;
        shared.Ax = new Dictionary<string, double> { ["x"] = AxX, ["y"] = AxY };
        // required eccentricity = 0.05 Ax   (NSCP 208.5.7 (verify) / UBC 1630.6 and 1630.7)
        double requiredEccentricity = Nscp2015.RequiredEccentricity(Math.Max(AxX, AxY));
        shared.RequiredEccentricity = requiredEccentricity;
        result.AddLine("Required eccentricity 0.05 x max Ax", Math.Round(requiredEccentricity, 4));
        CheckEccentricities(shared, shared.Ax, result);
        CheckRsEccentricity(model, shared, requiredEccentricity, result);
    }

    /// <summary>δmax/δavg for all three eccentricity steps. Returns true if torsionally irregular.</summary>
    private static bool TorsionRatioCheck(List<Row> driftRows, Shared shared, string patternName, string direction,
        StepResult result, List<List<object?>> summaryRows, List<string> irregularities)
    {
        List<List<object?>> tableRows = new();
        double worstRatio = 0.0;
        string worstWhere = "";
        foreach (Row row in EtabsTables.SelectRows(driftRows, caseName: patternName, direction: direction))
        {
            string story = EtabsTables.Text(row, "Story");
            double? ratio = EtabsTables.Number(row, "Ratio");
            if (!EtabsTables.NameInList(story, shared.SeismicStories!) || ratio == null)
            {
                continue;
            }
            string stepLabel = EtabsTables.EccentricityLabel(shared, patternName, StepNumberOf(row));
            tableRows.Add(new List<object?>
            {
                story, stepLabel, EtabsTables.Number(row, "Max Drift"), EtabsTables.Number(row, "Avg Drift"), ratio,
            });
            if (ratio.Value > worstRatio)
            {
                worstRatio = ratio.Value;
                worstWhere = $"{story} ({stepLabel})";
            }
        }

        string directionUpper = direction.ToUpperInvariant();
        result.AddTable($"Torsion {directionUpper}: max / average story drift ('{patternName}', all steps)",
                        new List<string> { "Story", "Eccentricity", "Max drift", "Avg drift", "Ratio" }, tableRows);
        if (tableRows.Count == 0)
        {
            result.AddMessage(Status.Warn, $"No '{patternName}' rows with a 'Ratio' in '{MaxAvgDriftsTable}' " +
                                           $"for the seismic stories. Export that table with '{patternName}' selected.");
        }
        bool isIrregular = Nscp2015.IsTorsionallyIrregular(worstRatio);        // ratio > 1.2
        result.AddLine($"Torsion {directionUpper}: largest δmax/δavg", Math.Round(worstRatio, 3), "",
                       $"<= {Settings.TorsionIrregularRatio}", isIrregular ? Status.Note : Status.Pass);
        summaryRows.Add(new List<object?>
        {
            "Plan Type 1 - Torsional", directionUpper, isIrregular ? "IRREGULAR" : "Regular", worstWhere,
        });
        if (isIrregular)
        {
            irregularities.Add($"Plan Type 1 - Torsional ({directionUpper})");
        }
        return isIrregular;
    }

    /// <summary>{"no e": (max, avg), "+e": ..., "-e": ...} for one story, or null if a value is missing.
    /// Both numbers of one step come from the same row.</summary>
    private static Dictionary<string, Displacement>? StoryDisplacements(List<Row> displacementRows, string patternName,
        string story, string direction, Dictionary<string, int> stepNumbers)
    {
        Dictionary<string, Displacement> values = new();
        foreach (string label in new[] { "no e", "+e", "-e" })
        {
            if (!stepNumbers.TryGetValue(label, out int stepNumber))
            {
                return null;                         // this eccentricity case is not ticked in ETABS
            }
            List<Row> rows = EtabsTables.SelectRows(displacementRows, caseName: patternName, story: story,
                                                    stepNumber: stepNumber, direction: direction);
            if (rows.Count == 0)
            {
                return null;
            }
            double? deltaMax = EtabsTables.Number(rows[0], "Maximum");
            double? deltaAvg = EtabsTables.Number(rows[0], "Average");
            if (deltaMax == null || deltaAvg == null)
            {
                return null;
            }
            values[label] = new Displacement(deltaMax.Value, deltaAvg.Value);
        }
        return values;
    }

    /// <summary>δmax / δavg, or null when δavg is 0.</summary>
    private static double? Ratio(double deltaMax, double deltaAvg)
    {
        if (deltaAvg == 0)
        {
            return null;
        }
        return deltaMax / deltaAvg;
    }

    /// <summary>Ratios and Ax of one story: at the model eccentricity and brought to 5% (lead decision D1).</summary>
    private static StoryAx StoryAxOf(string story, Dictionary<string, Displacement> values, double eModel)
    {
        Displacement noE = values["no e"];
        StoryAx row = new() { Story = story, RatioNoE = Ratio(noE.Max, noE.Avg) };
        bool useStepsDirectly = Math.Abs(eModel - Settings.CodeMinimumEccentricity) <= Settings.EccentricityTolerance;
        List<double> Ax5Values = new();
        List<double> AxDirectValues = new();
        foreach (string label in new[] { "+e", "-e" })
        {
            double deltaMax = values[label].Max;
            double deltaAvg = values[label].Avg;
            double max5;
            double avg5;
            if (useStepsDirectly)
            {
                max5 = deltaMax;                               // the model already has 5%
                avg5 = deltaAvg;
            }
            else
            {
                // δ5 = δ0 + (0.05 / e_model)(δk - δ0)   (linear in e; NSCP Eq. 208-18 basis (verify))
                max5 = Nscp2015.DisplacementAt5Percent(noE.Max, deltaMax, eModel);
                avg5 = Nscp2015.DisplacementAt5Percent(noE.Avg, deltaAvg, eModel);
            }
            if (label == "+e")
            {
                row.RatioPlusE = Ratio(deltaMax, deltaAvg);
                row.Ratio5PlusE = Ratio(max5, avg5);
            }
            else
            {
                row.RatioMinusE = Ratio(deltaMax, deltaAvg);
                row.Ratio5MinusE = Ratio(max5, avg5);
            }
            Ax5Values.Add(Nscp2015.TorsionalAmplificationAx(max5, avg5));        // (δmax/1.2δavg)², 1..3
            AxDirectValues.Add(Nscp2015.TorsionalAmplificationAx(deltaMax, deltaAvg));
        }
        row.Ax5 = Ax5Values.Max();
        row.AxDirect = AxDirectValues.Max();
        return row;
    }

    /// <summary>e_model of the pattern. null (BLOCK) if blank or zero. BLOCK also if below 5% (but returned).</summary>
    private static double? UsableModelEccentricity(Shared shared, string patternName, StepResult result)
    {
        double? eModel = EccentricityRatio(shared, patternName);
        if (eModel == null || eModel.Value <= 0)
        {
            result.AddMessage(Status.Block, $"Pattern '{patternName}': 'Ecc Ratio' is blank or zero, so Ax cannot " +
                                            "be found. Set the eccentricity (at least 0.05) in the auto-seismic " +
                                            "pattern, run, then Re-check.");
            return null;
        }
        if (eModel.Value < Settings.CodeMinimumEccentricity - Settings.EccentricityTolerance)
        {
            result.AddMessage(Status.Block, $"Pattern '{patternName}': Ecc Ratio {eModel} is below the 5% code " +
                                            "minimum (NSCP 208.5.7 (verify) / UBC 1630.6). Set it to at least the " +
                                            "required value shown below, run, then Re-check.");
        }
        return eModel;
    }

    /// <summary>StoryAxOf() for every seismic story that has all the numbers. WARN names the others.</summary>
    private static List<StoryAx> AxStoryRows(List<Row> displacementRows, Shared shared, string patternName,
        string direction, double eModel, StepResult result)
    {
        Dictionary<string, int> stepNumbers = StepNumbers(shared, patternName);
        List<StoryAx> storyRows = new();
        List<string> missingStories = new();
        foreach (string story in shared.SeismicStories!)
        {
            Dictionary<string, Displacement>? values = StoryDisplacements(displacementRows, patternName, story,
                                                                          direction, stepNumbers);
            if (values == null)
            {
                missingStories.Add(story);
                continue;
            }
            storyRows.Add(StoryAxOf(story, values, eModel));
        }
        if (missingStories.Count > 0 && storyRows.Count > 0)
        {
            result.AddMessage(Status.Warn, $"'{MaxAvgDisplacementsTable}', '{patternName}' {direction.ToUpperInvariant()}: " +
                                           $"'Maximum'/'Average' missing for {string.Join(", ", missingStories)} (no e, +e or " +
                                           "-e). Those stories are left out of Ax. Export the table with all steps.");
        }
        return storyRows;
    }

    /// <summary>Governing Ax (5% basis) over the seismic stories and ±e. null (BLOCK) if it cannot be found.</summary>
    private static double? GoverningAx(List<Row> displacementRows, Shared shared, string patternName, string direction,
        bool isIrregular, StepResult result)
    {
        double? eModel = UsableModelEccentricity(shared, patternName, result);
        if (eModel == null)
        {
            return null;
        }
        List<StoryAx> storyRows = AxStoryRows(displacementRows, shared, patternName, direction, eModel.Value, result);
        if (storyRows.Count == 0)
        {
            result.AddMessage(Status.Block, $"No '{patternName}' rows (no e, +e, -e) in " +
                                            $"'{MaxAvgDisplacementsTable}' for the seismic stories. Export that " +
                                            $"table with '{patternName}' selected, then Re-check.");
            return null;
        }
        AddAxTable(storyRows, patternName, direction, eModel.Value, result);
        double Ax5 = 1.0;
        double AxDirect = 1.0;
        foreach (StoryAx row in storyRows)
        {
            Ax5 = Math.Max(Ax5, row.Ax5);
            AxDirect = Math.Max(AxDirect, row.AxDirect);
        }
        string directionUpper = direction.ToUpperInvariant();
        result.AddLine($"Ax {directionUpper} using ±e directly (upper bound, information)", Math.Round(AxDirect, 4));
        if (!isIrregular)
        {
            result.AddMessage(Status.Note, $"Not torsionally irregular in {directionUpper}, so Ax = 1.0 " +
                                           $"(largest computed value on the 5% basis was {Ax5:F3}).");
            Ax5 = 1.0;
        }
        result.AddLine($"Ax {directionUpper} (governing, 5% eccentricity basis)", Math.Round(Ax5, 4), "",
                       "1.0 to 3.0");
        Log.Write($"Ax {direction}: 5% basis {Ax5}, ±e directly {AxDirect}, e_model {eModel}");
        return Ax5;
    }

    /// <summary>Per-story table of δmax/δavg at no e, ±e, at 5%, and Ax at 5%.</summary>
    private static void AddAxTable(List<StoryAx> storyRows, string patternName, string direction, double eModel,
        StepResult result)
    {
        List<List<object?>> tableRows = new();
        foreach (StoryAx row in storyRows)
        {
            tableRows.Add(new List<object?>
            {
                row.Story, RoundOrDash(row.RatioNoE), RoundOrDash(row.RatioPlusE), RoundOrDash(row.RatioMinusE),
                RoundOrDash(row.Ratio5PlusE), RoundOrDash(row.Ratio5MinusE), Math.Round(row.Ax5, 4),
            });
        }
        result.AddTable($"Ax {direction.ToUpperInvariant()} from '{patternName}' displacements " +
                        $"(model e = {eModel}, brought to 5%)",
                        new List<string> { "Story", "δmax/δavg no e", "δmax/δavg +e", "δmax/δavg -e", "at 5% (+e)",
                                           "at 5% (-e)", "Ax at 5%" },
                        tableRows);
    }

    /// <summary>The Ecc Ratio of the design AND drift patterns must be >= 0.05 Ax. BLOCK if lower.</summary>
    private static void CheckEccentricities(Shared shared, Dictionary<string, double> AxValues, StepResult result)
    {
        foreach (KeyValuePair<string, string[]> item in PatternKeys)
        {
            string direction = item.Key;
            double required = Nscp2015.RequiredEccentricity(AxValues[direction]);    // e = 0.05 Ax
            foreach (string patternKey in item.Value)
            {
                string patternName = shared.Patterns!.GetValueOrDefault(patternKey, "");
                if (patternName == "")
                {
                    continue;
                }
                double? eModel = EccentricityRatio(shared, patternName);
                string limitText = $">= {required:F4} (0.05 x Ax {direction.ToUpperInvariant()})";
                if (eModel == null || eModel.Value < required - Settings.EccentricityTolerance)
                {
                    result.AddLine($"Eccentricity of '{patternName}'", eModel, "", limitText, Status.Block);
                    result.AddMessage(Status.Block, $"Set the Ecc Ratio of '{patternName}' to at least " +
                                                    $"{required:F4} (and the RS cases' diaphragm eccentricity), " +
                                                    "re-run, then Re-check.");
                }
                else
                {
                    result.AddLine($"Eccentricity of '{patternName}'", eModel, "", limitText, Status.Pass);
                }
                NoteEccentricityOverwrites(shared, patternName, result);
            }
        }
    }

    /// <summary>NOTE when the pattern has "Ecc Overwrite ..." cells filled (they are not checked here).</summary>
    private static void NoteEccentricityOverwrites(Shared shared, string patternName, StepResult result)
    {
        Row parentRow = shared.AutoSeismic![patternName].Parent;
        List<string> filled = new();
        foreach (string column in EccOverwriteColumns)
        {
            if (EtabsTables.Text(parentRow, column) != "")
            {
                filled.Add($"{column} = {EtabsTables.Text(parentRow, column)}");
            }
        }
        if (filled.Count > 0)
        {
            result.AddMessage(Status.Note, $"Pattern '{patternName}' has eccentricity overwrites ({string.Join(", ", filled)}). " +
                                           "Only the Ecc Ratio is checked here; check that the overwritten lengths " +
                                           "are at least the required eccentricity x the building dimension.");
        }
    }

    /// <summary>The RS cases' diaphragm eccentricity must also be >= the required value (NOTE / WARN).</summary>
    private static void CheckRsEccentricity(IModel model, Shared shared, double required, StepResult result)
    {
        List<Row> rows = EtabsTables.ReadTable(model, RsCaseTable, result, required: false);
        List<string> rsCaseNames = new();
        Dictionary<string, string> rsCases = shared.RsCases ?? new Dictionary<string, string>();
        foreach (string rsCase in rsCases.Values)
        {
            if (rsCase == "")
            {
                continue;                                    // no RS case in this direction
            }
            rsCaseNames.Add(rsCase);
            double? eRs = RsDiaphragmEccentricity(rows, rsCase);
            if (eRs == null)
            {
                continue;
            }
            Status status = eRs.Value >= required - Settings.EccentricityTolerance ? Status.Pass : Status.Warn;
            result.AddLine($"Diaphragm eccentricity of RS case '{rsCase}'", eRs, "", $">= {required:F4}", status);
        }
        string namesText = rsCaseNames.Count > 0 ? string.Join(", ", rsCaseNames) : "none found";
        result.AddMessage(Status.Note, $"The response spectrum cases ({namesText}) " +
                                       $"must also have a diaphragm eccentricity of at least {required:F4} " +
                                       "(Define > Load Cases > the RS case > Diaphragm Eccentricity). Check it in ETABS.");
    }

    /// <summary>Diaphragm eccentricity ratio of an RS case from its definition row, or null if not there.</summary>
    private static double? RsDiaphragmEccentricity(List<Row> rsDefinitionRows, string rsCase)
    {
        List<Row> definitionRows = EtabsTables.RowsWhere(rsDefinitionRows, "Name", rsCase);
        if (definitionRows.Count == 0)
        {
            return null;
        }
        return EtabsTables.ToNumber(EtabsTables.GetValue(definitionRows[0], "Diaph Ecc Ratio", "Ecc Ratio", "Eccentricity Ratio"));
    }

    /// <summary>Optional: diaphragm max/avg drift ratio per story. Direction = last letter of Item.</summary>
    private static void ShowDiaphragmRatios(IModel model, Shared shared, StepResult result)
    {
        List<Row> rows = EtabsTables.ReadTable(model, DiaphragmTable, result, required: false);
        if (rows.Count == 0)
        {
            result.AddMessage(Status.Note, $"Export table '{DiaphragmTable}' to see the ratios per diaphragm.");
            return;
        }
        List<List<object?>> tableRows = new();
        foreach (string direction in new[] { "x", "y" })
        {
            string patternName = shared.Patterns!["design_" + direction];
            foreach (Row row in EtabsTables.SelectRows(rows, caseName: patternName))
            {
                string item = EtabsTables.Text(row, "Item");
                string story = EtabsTables.Text(row, "Story");
                if (!EtabsTables.NameInList(story, shared.SeismicStories!) ||
                    !item.ToUpperInvariant().EndsWith(direction.ToUpperInvariant()))
                {
                    continue;
                }
                string stepLabel = EtabsTables.EccentricityLabel(shared, patternName, StepNumberOf(row));
                tableRows.Add(new List<object?> { story, patternName, stepLabel, item, EtabsTables.Number(row, "Ratio") });
            }
        }
        result.AddTable("Diaphragm max / average drift (for information)",
                        new List<string> { "Story", "Pattern", "Eccentricity", "Item", "Ratio" }, tableRows);
    }

    // ============================================================================ B. vertical
    /// <summary>Soft story and mass irregularity, with the drift-ratio exception. Returns true if any counts.</summary>
    private static bool CheckVertical(IModel model, Shared shared, StepResult result, List<List<object?>> summaryRows,
        List<string> irregularities)
    {
        Dictionary<string, bool> exception = new();
        foreach (string direction in new[] { "x", "y" })
        {
            exception[direction] = DriftRatioException(model, shared, direction, result);
        }
        result.AddMessage(Status.Note, $"The drift-ratio exception uses 'Drift' from '{StoryDriftsTable}' (the " +
                                       "largest drift ratio of the story, i.e. at a corner). The code computes it " +
                                       "neglecting torsion, so the average drift would also be acceptable; the " +
                                       "corner drift is kept here.");
        bool foundAny = false;
        foreach (string direction in new[] { "x", "y" })
        {
            List<string> softStories = SoftStories(model, shared, direction, result);
            if (RecordVertical("Vertical Type 1 - Soft story", direction.ToUpperInvariant(), softStories,
                               exception[direction], summaryRows, irregularities))
            {
                foundAny = true;
            }
        }

        List<string> heavyStories = MassIrregularStories(shared, result);
        bool bothWaived = exception["x"] && exception["y"];
        if (RecordVertical("Vertical Type 2 - Mass", "X, Y", heavyStories, bothWaived, summaryRows, irregularities))
        {
            foundAny = true;
        }
        return foundAny;
    }

    /// <summary>Add one summary row. Returns true if the irregularity counts (found and not waived).</summary>
    private static bool RecordVertical(string name, string directionText, List<string> storiesFound, bool waived,
        List<List<object?>> summaryRows, List<string> irregularities)
    {
        string where = string.Join(", ", storiesFound);
        if (storiesFound.Count == 0)
        {
            summaryRows.Add(new List<object?> { name, directionText, "Regular", "" });
            return false;
        }
        if (waived)
        {
            summaryRows.Add(new List<object?> { name, directionText, "Waived by the drift-ratio exception", where });
            return false;
        }
        summaryRows.Add(new List<object?> { name, directionText, "IRREGULAR", where });
        irregularities.Add($"{name} ({directionText}) at {where}");
        return true;
    }

    /// <summary>{story: stiffness kN/m} from "Story Stiffness", step 1. WARN names stories without a number.</summary>
    private static Dictionary<string, double> StiffnessPerStory(IModel model, Shared shared, string patternName,
        string direction, StepResult result)
    {
        List<Row> rows = EtabsTables.ReadTable(model, StiffnessTable, result);
        string column = "Stiff " + direction.ToUpperInvariant();
        Dictionary<string, double> stiffness = EtabsTables.NewNameDictionary<double>();
        List<string> missingStories = new();
        foreach (string story in shared.SeismicStories!)
        {
            double? k = StoryValue(rows, patternName, story, column, stepNumber: 1);
            if (k == null)
            {
                missingStories.Add(story);
            }
            else
            {
                stiffness[story] = k.Value;
            }
        }
        if (missingStories.Count > 0)
        {
            result.AddMessage(Status.Warn, $"'{StiffnessTable}', '{patternName}' step 1: '{column}' missing for " +
                                           $"{string.Join(", ", missingStories)}. Those stories were not checked for a " +
                                           "soft story. Export the table with that pattern selected.");
        }
        return stiffness;
    }

    /// <summary>Stories with stiffness &lt; 70% of the story above or &lt; 80% of the 3 above (step 1 stiffness).</summary>
    private static List<string> SoftStories(IModel model, Shared shared, string direction, StepResult result)
    {
        string patternName = shared.Patterns!["design_" + direction];
        Dictionary<string, double> stiffness = StiffnessPerStory(model, shared, patternName, direction, result);
        List<string> stories = shared.SeismicStories!;
        List<string> softStories = new();
        List<List<object?>> tableRows = new();
        for (int index = 0; index < stories.Count; index++)
        {
            string story = stories[index];
            if (!stiffness.TryGetValue(story, out double k))
            {
                continue;
            }
            double? kAbove = StiffnessAbove(stiffness, stories, index, 1);
            double? kAvg3Above = StiffnessAbove(stiffness, stories, index, 3);
            bool isSoft = Nscp2015.IsSoftStory(k, kAbove, kAvg3Above);     // k < 0.7 k_above or < 0.8 avg 3
            tableRows.Add(new List<object?>
            {
                story, Math.Round(k, 1), RoundOrDash(kAbove, 1), RoundOrDash(kAvg3Above, 1), isSoft ? "SOFT" : "ok",
            });
            if (isSoft)
            {
                softStories.Add(story);
            }
        }
        result.AddTable($"Soft story {direction.ToUpperInvariant()} ('{patternName}' step 1, kN/m)",
                        new List<string> { "Story", "k", "k above", "avg k of 3 above", "Result" }, tableRows);
        return softStories;
    }

    /// <summary>Average stiffness of the `howMany` stories directly above. null if there are not enough.</summary>
    private static double? StiffnessAbove(Dictionary<string, double> stiffness, List<string> stories, int index, int howMany)
    {
        if (index < howMany)
        {
            return null;
        }
        double total = 0.0;
        for (int above = index - howMany; above < index; above++)
        {
            if (!stiffness.TryGetValue(stories[above], out double k))
            {
                return null;
            }
            total = total + k;
        }
        return total / howMany;
    }

    /// <summary>{story: mass ton} for the seismic stories. Stories without a mass are left out (WARN).</summary>
    private static Dictionary<string, double> SeismicStoryMasses(Shared shared, StepResult result)
    {
        Dictionary<string, double> masses = EtabsTables.NewNameDictionary<double>();
        List<string> missingStories = new();
        foreach (string story in shared.SeismicStories!)
        {
            if (shared.StoryMass_ton!.TryGetValue(story, out double mass_ton))
            {
                masses[story] = mass_ton;
            }
            else
            {
                missingStories.Add(story);
            }
        }
        if (missingStories.Count > 0)
        {
            result.AddMessage(Status.Warn, $"No mass for {string.Join(", ", missingStories)} (see step 1), so they were not " +
                                           "checked for a mass irregularity.");
        }
        return masses;
    }

    /// <summary>Stories whose mass is > 150% of an adjacent story. A roof lighter than the floor below is skipped.</summary>
    private static List<string> MassIrregularStories(Shared shared, StepResult result)
    {
        List<string> stories = shared.SeismicStories!;
        Dictionary<string, double> masses = SeismicStoryMasses(shared, result);
        bool skipRoof = stories.Count > 1 && masses.ContainsKey(stories[0]) && masses.ContainsKey(stories[1])
                        && masses[stories[0]] < masses[stories[1]];
        if (skipRoof)
        {
            result.AddMessage(Status.Note, $"The roof ({stories[0]}) is lighter than the floor below, so it is not " +
                                           "considered in the mass irregularity check.");
        }
        List<string> heavyStories = new();
        List<List<object?>> tableRows = new();
        for (int index = 0; index < stories.Count; index++)
        {
            string story = stories[index];
            if (!masses.ContainsKey(story))
            {
                continue;
            }
            string resultText = (skipRoof && index == 0) ? "-" : "ok";
            foreach (string neighbour in AdjacentStories(stories, index, skipRoof))
            {
                if (masses.ContainsKey(neighbour) && Nscp2015.IsMassIrregular(masses[story], masses[neighbour]))
                {
                    resultText = $"HEAVY (> 150% of {neighbour})";          // m > 1.5 m_adjacent
                }
            }
            if (resultText.StartsWith("HEAVY"))
            {
                heavyStories.Add(story);
            }
            tableRows.Add(new List<object?> { story, Math.Round(masses[story], 1), resultText });
        }
        result.AddTable("Mass irregularity (ton)", new List<string> { "Story", "Mass", "Result" }, tableRows);
        return heavyStories;
    }

    /// <summary>The stories just above and below (inside the seismic range). The roof is left out if skipped.</summary>
    private static List<string> AdjacentStories(List<string> stories, int index, bool skipRoof)
    {
        List<string> neighbours = new();
        if (skipRoof && index == 0)
        {
            return neighbours;
        }
        if (index - 1 >= 0 && !(skipRoof && index - 1 == 0))
        {
            neighbours.Add(stories[index - 1]);
        }
        if (index + 1 < stories.Count)
        {
            neighbours.Add(stories[index + 1]);
        }
        return neighbours;
    }

    /// <summary>True if no story drift ratio is > 1.3 x the story above (top two stories not checked).</summary>
    private static bool DriftRatioException(IModel model, Shared shared, string direction, StepResult result)
    {
        string patternName = shared.Patterns!["design_" + direction];
        List<Row> rows = EtabsTables.ReadTable(model, StoryDriftsTable, result);
        List<string> stories = shared.SeismicStories!;
        bool exceptionApplies = true;
        List<List<object?>> tableRows = new();
        for (int index = 2; index < stories.Count; index++)
        {
            double? driftRatio = StoryValue(rows, patternName, stories[index], "Drift", 1, direction);
            double? driftRatioAbove = StoryValue(rows, patternName, stories[index - 1], "Drift", 1, direction);
            if (driftRatio == null || driftRatioAbove == null)
            {
                tableRows.Add(new List<object?>
                {
                    stories[index], RoundOrDash(driftRatio, 6), RoundOrDash(driftRatioAbove, 6), "missing - not checked",
                });
                continue;
            }
            bool passes = Nscp2015.DriftRatioExceptionApplies(driftRatio.Value, driftRatioAbove.Value);   // <= 1.3 x above
            tableRows.Add(new List<object?>
            {
                stories[index], driftRatio, driftRatioAbove, passes ? "ok" : "> 1.3 x above",
            });
            if (!passes)
            {
                exceptionApplies = false;
            }
        }
        result.AddTable($"Drift-ratio exception {direction.ToUpperInvariant()} ('{patternName}' step 1)",
                        new List<string> { "Story", "Drift ratio", "Drift ratio above", "Result" }, tableRows);
        string statusText = exceptionApplies ? "applies (Types 1 and 2 waived)" : "does not apply";
        result.AddLine($"Drift-ratio exception {direction.ToUpperInvariant()}", statusText);
        return exceptionApplies;
    }

    // ============================================================================ C. sanity check
    /// <summary>WARN where shear drops going down, or a lateral case shows axial force (bad section cut?).</summary>
    private static void CheckStoryForces(IModel model, Shared shared, StepResult result)
    {
        List<Row> rows = EtabsTables.ReadTable(model, StoryForcesTable, result, required: false);
        if (rows.Count == 0)
        {
            result.AddMessage(Status.Note, $"Export table '{StoryForcesTable}' to run the section-cut sanity check.");
            return;
        }
        foreach (string direction in new[] { "x", "y" })
        {
            string patternName = shared.Patterns!["design_" + direction];
            List<string> suspectStories = EtabsTables.SectionCutProblems(rows, patternName, shared.SeismicStories!, direction);
            foreach (string story in suspectStories)
            {
                result.AddMessage(Status.Warn, $"Possible bad section cut at {story} ('{patternName}'): story shear " +
                                               "drops going down or the lateral case shows axial force. Stiffness and " +
                                               "P-delta results there are unreliable. Check the story/section cut.");
            }
        }
    }

    // ============================================================================ D. procedure
    /// <summary>Is the dynamic procedure required? Stories counted = stories in the seismic range.</summary>
    private static void CheckProcedure(Shared shared, bool verticalFound, StepResult result)
    {
        SeismicParams parameters = shared.SeismicParams!;
        int numberOfStories = shared.SeismicStories!.Count;
        double periodT = Math.Max(shared.PeriodT_s!["x"], shared.PeriodT_s!["y"]);
        bool isIrregular = shared.IsIrregular!.Value;
        double hn_m = shared.Hn_m!.Value;
        (bool dynamicRequired, List<string> reasons) = Nscp2015.DynamicAnalysisRequired(
            parameters.Zone, hn_m, numberOfStories, isIrregular,
            verticalFound, parameters.SoilType, periodT);                    // NSCP 208.4.8.3 (verify), 75 m
        shared.DynamicRequired = dynamicRequired;

        result.AddLine("Building is irregular", isIrregular ? "Yes" : "No");
        foreach (string text in shared.Irregularities!)
        {
            result.AddMessage(Status.Note, $"Irregularity: {text}");
        }
        result.AddLine("Stories in the seismic range / hn", $"{numberOfStories} / {hn_m:F2} m");
        if (dynamicRequired)
        {
            result.AddLine("Dynamic analysis required", "Yes", "", "", Status.Warn);
            result.AddMessage(Status.Warn, "Dynamic analysis required: " + string.Join(" ", reasons));
        }
        else
        {
            result.AddLine("Dynamic analysis required", "No");
        }
    }
}
