// Step08Pdelta.cs - STEP 8: P-delta stability coefficient θ, per story and direction.
//
// Used by: StepList.cs (the wizard).
//
// What it does
//     θ = Px Δ / (Vx hsx)          // NSCP 208.5.1.3 (verify) / UBC 1630.1.3
//         Px  = unfactored gravity load (dead + floor live) AT AND ABOVE the story, kN
//         Δ   = design-level ELASTIC story drift ΔS, m = ETABS drift ratio x story height
//         Vx  = story shear of the design pattern, kN
//         hsx = story height, m
//         The worst of the 3 eccentricity steps (no e, +e, -e) is reported per story.
//     θ <= 0.10 -> P-delta need not be considered.
//     Zones 3 and 4: P-delta need not be considered when drift ratio <= 0.02 / R (exemption).
//     θ > 0.10 and P-delta is OFF in ETABS -> FAIL (turn it on, re-run, Re-check).
//     θ > 0.10 and P-delta is ON            -> WARN (review).
//     θ > 0.10 and P-delta status unknown   -> WARN (export 'P-Delta Option Definition').
//
// Gravity load Px
//     From "Story Forces" at Location "Bottom": sum of |P| of the load patterns listed in
//     "P-Delta Option Definition", each x 1.0 (UNFACTORED, even if ETABS uses 1.2 DEAD for its
//     own P-delta analysis). If that is not possible, or the story's section cut looks wrong,
//     the seismic weight at and above the story (story masses x g) is used instead.
//
// Bad section cuts
//     EtabsTables.SectionCutProblems: the story shear of the design pattern drops going down,
//     or the lateral case shows a big axial P. Those stories get a WARN ("UNRELIABLE").
//
// ETABS tables read
//     "P-Delta Option Definition" (Load Pattern, ScaleFactor, Automation Method) - optional
//     "Story Forces" (Story, Output Case, Step Number, Location, P, VX, VY)
//     "Story Drifts" (Story, Output Case, Step Number, Direction, Drift)
//
// Shared values
//     reads  : SeismicStories, StoryHeight_m, Patterns, SeismicParams.R;
//              optional: StoryMass_ton (fallback for Px), EccentricitySteps
//     writes : PdeltaThetaMax

namespace SeismicWizard.Steps;

public class Step08Pdelta : IStep
{
    public string Title => "8 - P-Delta Stability";

    public string[] Needs => new[]
    {
        nameof(Shared.SeismicStories), nameof(Shared.StoryHeight_m), nameof(Shared.Patterns),
        nameof(Shared.SeismicParams),
    };

    public string[] Writes => new[] { nameof(Shared.PdeltaThetaMax) };

    private static readonly int[] StepNumbers = { 1, 2, 3 };    // no e, +e, -e

    private static readonly List<string> TableHeaders = new()
    {
        "Story", "Worst step", "P (kN)", "V (kN)", "Drift ratio", "h (m)", "theta",
        "Drift <= 0.02/R?", "Section cut", "P from",
    };

    /// <summary>The ETABS P-delta setting. IsOn is null if the table is not exported (unknown).</summary>
    private class PdeltaOption
    {
        public bool? IsOn { get; init; }
        public Dictionary<string, double> Patterns { get; init; } = new();   // pattern -> ETABS scale factor
        public string Method { get; init; } = "";
    }

    /// <summary>The two ETABS tables this step works with.</summary>
    private record Tables(List<Row> Forces, List<Row> Drifts);

    /// <summary>The eccentricity step with the largest drift ratio / V at one story.</summary>
    private record WorstStep(double V_kN, double DriftRatio, string Step);

    /// <summary>θ of one story.</summary>
    private record StoryTheta(string Story, string Step, double P_kN, double V_kN, double DriftRatio,
        double Height_m, double Theta, bool Exempt, bool Unreliable, string P_basis);

    public StepResult Run(IModel model, Shared shared)
    {
        StepResult result = new(Title);
        PdeltaOption pdelta = ReadPdeltaOption(model, result);
        ReportPdeltaOption(result, pdelta);
        List<Row> forceRows = EtabsTables.ReadTable(model, "Story Forces", result);
        List<Row> driftRows = EtabsTables.ReadTable(model, "Story Drifts", result);
        Tables tables = new(forceRows, driftRows);
        double largestTheta = 0.0;
        foreach (string direction in new[] { "x", "y" })
        {
            List<StoryTheta> stories = ThetaPerStory(shared, result, tables, pdelta.Patterns, direction);
            result.AddTable($"P-delta theta {direction.ToUpper()}", TableHeaders, TableRows(stories));
            double theta = Judge(result, direction, stories, pdelta.IsOn);
            largestTheta = Math.Max(largestTheta, theta);
        }
        shared.PdeltaThetaMax = largestTheta;
        Log.Write($"P-delta: theta max = {largestTheta:F4}");
        ClosingNotes(result, shared);
        return result;
    }

    // ================================================================= P-delta option
    /// <summary>The P-delta setting from "P-Delta Option Definition" (IsOn null = table not exported).</summary>
    private static PdeltaOption ReadPdeltaOption(IModel model, StepResult result)
    {
        List<Row> rows = EtabsTables.ReadTable(model, "P-Delta Option Definition", result, required: false);
        if (rows.Count == 0)
        {
            return new PdeltaOption
            {
                IsOn = null,
                Method = "unknown (export 'P-Delta Option Definition' to check)",
            };
        }
        string method = EtabsTables.Text(rows[0], "Automation Method");
        bool isOn = method != "" && method.ToLower() != "none";
        Dictionary<string, double> patterns = EtabsTables.NewNameDictionary<double>();
        foreach (Row row in rows)
        {
            string pattern = EtabsTables.Text(row, "Load Pattern");
            if (pattern != "")
            {
                patterns[pattern] = EtabsTables.ToNumber(row.Get("ScaleFactor"), 1.0);
            }
        }
        return new PdeltaOption { IsOn = isOn, Patterns = patterns, Method = method != "" ? method : "None" };
    }

    /// <summary>Line with the ETABS P-delta setting, and a NOTE with its load patterns.</summary>
    private static void ReportPdeltaOption(StepResult result, PdeltaOption pdelta)
    {
        result.AddLine("P-delta in ETABS", pdelta.Method, "", "", pdelta.IsOn == true ? Status.Pass : Status.Note);
        if (pdelta.Patterns.Count == 0)
        {
            return;
        }
        List<string> parts = new();
        foreach (KeyValuePair<string, double> pattern in pdelta.Patterns)
        {
            parts.Add($"{pattern.Value:G6} {pattern.Key}");
        }
        result.AddMessage(Status.Note, "ETABS P-delta load: " + string.Join(" + ", parts) +
                                       ". theta uses these patterns UNFACTORED (x 1.0).");
    }

    // ================================================================= per story
    /// <summary>One StoryTheta per seismic story, with θ of the worst eccentricity step.</summary>
    private static List<StoryTheta> ThetaPerStory(Shared shared, StepResult result, Tables tables,
        Dictionary<string, double> pdeltaPatterns, string direction)
    {
        string pattern = shared.Patterns!["design_" + direction];
        List<string> badCuts = EtabsTables.SectionCutProblems(tables.Forces, pattern, shared.SeismicStories!, direction);
        List<StoryTheta> stories = new();
        foreach (string story in shared.SeismicStories!)
        {
            double height_m = shared.StoryHeight_m!.GetValueOrDefault(story, 0.0);
            if (height_m == 0)
            {
                result.AddMessage(Status.Warn, $"{story}: story height unknown (step 0), theta not " +
                                               "computed. Check Story Definitions, then Re-check.");
                continue;
            }
            bool unreliable = EtabsTables.NameInList(story, badCuts);
            WorstStep? worst = FindWorstStep(shared, tables, pattern, story, direction);
            (double? P_kN, string P_basis) = GravityP(shared, tables.Forces, pdeltaPatterns, story, unreliable);
            if (worst == null || P_kN == null)
            {
                result.AddMessage(Status.Warn, $"{direction.ToUpper()} {story}: no story shear / drift / " +
                                               $"gravity load found for '{pattern}', theta not computed.");
                continue;
            }
            stories.Add(ThetaForStory(shared, story, height_m, worst, P_kN.Value, P_basis, unreliable));
        }
        return stories;
    }

    /// <summary>θ of one story.</summary>
    private static StoryTheta ThetaForStory(Shared shared, string story, double height_m, WorstStep worst,
        double P_kN, string P_basis, bool unreliable)
    {
        double R = shared.SeismicParams!.R;
        double storyDrift_m = worst.DriftRatio * height_m;                           // Δ = drift ratio x h
        double theta = Nscp2015.PdeltaTheta(P_kN, storyDrift_m, worst.V_kN, height_m);  // θ = PΔ/(Vh)
        bool exempt = Nscp2015.PdeltaExemptZone34(worst.DriftRatio, R);
        return new StoryTheta(story, worst.Step, P_kN, worst.V_kN, worst.DriftRatio, height_m, theta,
            exempt, unreliable, P_basis);
    }

    /// <summary>
    /// The eccentricity step with the largest drift ratio / V (θ is proportional to it, P and h
    /// are the same for all steps). null if no step has both a shear and a drift.
    /// </summary>
    private static WorstStep? FindWorstStep(Shared shared, Tables tables, string pattern, string story, string direction)
    {
        WorstStep? worst = null;
        foreach (int stepNumber in StepNumbers)
        {
            List<Row> forceRows = EtabsTables.SelectRows(tables.Forces, caseName: pattern, story: story,
                stepNumber: stepNumber, location: "Bottom");
            double? V_kN = EtabsTables.LargestAbs(forceRows, "V" + direction.ToUpper());
            List<Row> driftRows = EtabsTables.SelectRows(tables.Drifts, caseName: pattern, story: story,
                stepNumber: stepNumber, direction: direction.ToUpper());
            double? driftRatio = EtabsTables.LargestAbs(driftRows, "Drift");
            if (V_kN == null || V_kN == 0 || driftRatio == null)
            {
                continue;
            }
            if (worst == null || driftRatio.Value / V_kN.Value > worst.DriftRatio / worst.V_kN)
            {
                worst = new WorstStep(V_kN.Value, driftRatio.Value, EtabsTables.EccentricityLabel(shared, pattern, stepNumber));
            }
        }
        return worst;
    }

    // ================================================================= gravity load P
    /// <summary>Gravity Px at the story bottom (kN) and where it came from. (null, text) if unknown.</summary>
    private static (double? P_kN, string Basis) GravityP(Shared shared, List<Row> forceRows,
        Dictionary<string, double> pdeltaPatterns, string story, bool unreliable)
    {
        if (pdeltaPatterns.Count > 0 && !unreliable)
        {
            double? P_kN = GravityPFromPatterns(forceRows, pdeltaPatterns, story);
            if (P_kN != null)
            {
                return (P_kN, "P-delta patterns x 1.0");
            }
        }
        return (GravityPFromMass(shared, story), "seismic weight (story masses x g)");
    }

    /// <summary>
    /// Px = sum of |P| of the P-delta load patterns at the story bottom, kN, UNFACTORED
    /// (factor 1.0 - the code uses the unfactored dead + floor live load above the story).
    /// null if one pattern has no value (then the sum cannot be trusted).
    /// </summary>
    private static double? GravityPFromPatterns(List<Row> forceRows, Dictionary<string, double> pdeltaPatterns, string story)
    {
        double total_P_kN = 0.0;
        foreach (string pattern in pdeltaPatterns.Keys)
        {
            List<Row> rows = EtabsTables.SelectRows(forceRows, caseName: pattern, story: story, location: "Bottom");
            double? P_kN = EtabsTables.LargestAbs(rows, "P");
            if (P_kN == null)
            {
                return null;
            }
            total_P_kN = total_P_kN + P_kN.Value;
        }
        return total_P_kN;
    }

    /// <summary>Fallback: Px = sum of story mass x g at and above the story, kN. null if a mass is missing.</summary>
    private static double? GravityPFromMass(Shared shared, string story)
    {
        if (shared.StoryMass_ton == null)
        {
            return null;
        }
        double total_P_kN = 0.0;
        foreach (string name in shared.SeismicStories!)            // top first
        {
            if (!shared.StoryMass_ton.TryGetValue(name, out double mass_ton))
            {
                return null;
            }
            total_P_kN = total_P_kN + mass_ton * Settings.GravityG;    // W = m g
            if (EtabsTables.SameName(name, story))
            {
                return total_P_kN;
            }
        }
        return null;
    }

    // ================================================================= reporting
    /// <summary>Detail table rows (same order as TableHeaders).</summary>
    private static List<List<object?>> TableRows(List<StoryTheta> stories)
    {
        List<List<object?>> rows = new();
        foreach (StoryTheta item in stories)
        {
            rows.Add(new List<object?>
            {
                item.Story, item.Step, Math.Round(item.P_kN, 1), Math.Round(item.V_kN, 1),
                Math.Round(item.DriftRatio, 6), item.Height_m, Math.Round(item.Theta, 4),
                item.Exempt ? "yes" : "no", item.Unreliable ? "UNRELIABLE" : "ok", item.P_basis,
            });
        }
        return rows;
    }

    /// <summary>Status lines / messages for one direction (lead D2). Returns the largest θ.</summary>
    private static double Judge(StepResult result, string direction, List<StoryTheta> stories, bool? pdeltaIsOn)
    {
        double largestTheta = 0.0;
        foreach (StoryTheta item in stories)
        {
            largestTheta = Math.Max(largestTheta, item.Theta);
            if (item.Unreliable)
            {
                result.AddMessage(Status.Warn, $"{direction.ToUpper()} {item.Story}: story shear or axial " +
                                               "force looks wrong (bad section cut). theta here uses Px " +
                                               "from the story masses and is less reliable.");
            }
            if (item.Theta > Settings.PdeltaThetaLimit)
            {
                ThetaTooHigh(result, direction, item, pdeltaIsOn);
            }
        }
        Status status = largestTheta <= Settings.PdeltaThetaLimit ? Status.Pass : Status.Warn;
        result.AddLine($"theta max {direction.ToUpper()}", Math.Round(largestTheta, 4), "",
            $"<= {Settings.PdeltaThetaLimit}", status);
        return largestTheta;
    }

    /// <summary>θ > 0.10: FAIL if P-delta is off, WARN if it is on or unknown.</summary>
    private static void ThetaTooHigh(StepResult result, string direction, StoryTheta item, bool? pdeltaIsOn)
    {
        string where = $"{direction.ToUpper()} {item.Story}: theta = {item.Theta:F3} > 0.10";
        if (pdeltaIsOn == null)
        {
            result.AddMessage(Status.Warn, $"{where}. P-delta status unknown: export 'P-Delta Option " +
                                           "Definition', then Re-check.");
        }
        else if (pdeltaIsOn == true)
        {
            result.AddMessage(Status.Warn, $"{where}. P-delta is on in ETABS; review stability.");
        }
        else
        {
            result.AddMessage(Status.Fail, $"{where} and P-delta is not on. Turn on P-delta in ETABS " +
                                           "(Define > P-Delta Options), re-run, then Re-check.");
        }
    }

    /// <summary>NOTEs about the exemption and the drift used.</summary>
    private static void ClosingNotes(StepResult result, Shared shared)
    {
        double R = shared.SeismicParams!.R;
        result.AddMessage(Status.Note, "Zones 3 and 4: P-delta need not be considered where the drift " +
                                       $"ratio <= 0.02/R = {0.02 / R:F5} (column 'Drift <= 0.02/R?').");
        result.AddMessage(Status.Note, "Δ is taken from the ETABS analysis, which already includes " +
                                       "P-delta when it is on, so theta is slightly conservative.");
    }
}
