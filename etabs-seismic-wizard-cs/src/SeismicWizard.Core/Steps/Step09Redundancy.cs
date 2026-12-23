// Step09Redundancy.cs - STEP 9: reliability / redundancy factor ρ, per direction.
//
// Used by: StepList.cs (the wizard). Step 11 reads the ρ values (E = ρ Eh + Ev).
//
// What it does
//     ρ = 2 - 6.1 / (r_max sqrt(A_B)),   1.0 <= ρ <= 1.5         // NSCP Eq. 208-3 (verify) / UBC Eq. 30-3
//         r_i   = largest element shear / story shear, for each story in the LOWER 2/3 of the
//                 height (NSCP 208.5.1.1 (verify) / UBC 1630.1.1)
//         walls : r_i = (V_wall / V_story) x (3.05 / l_w)  with l_w = wall length in m
//                 (UBC writes 10 / l_w with l_w in ft; 10 ft = 3.05 m)
//                 V_wall and V_story come from the SAME eccentricity step (no e, +e, -e);
//                 r_i is the largest over the 3 steps.
//         r_max = largest r_i,   A_B = ground floor area in m² (you type it in)
//     This step only uses wall piers ("Pier Forces"). Frame columns (r = 80 % of the sum of the
//     shears in column pairs) are NOT computed: check frames yourself if they govern.
//     Dual systems: r_i may be taken as 80 % of the value calculated (NOTE only, not applied).
//     ρ is REPORTED (NOTE). SMRF: ρ must not exceed 1.25 (a requirement -> FAIL).
//
// Pier direction
//     Pier shear V2 is in the pier's own axis. Under the X pattern, piers that run in Y carry
//     almost no V2, so taking |V2| of every pier under the X pattern is a fair simplification.
//
// ETABS tables read
//     "Pier Forces" (Story, Pier, Output Case, Step Number, V2)          - optional
//     "Pier Section Properties" (Story, Pier, Width Bot, Thick Bot)      - optional
//     "Story Forces" (Story, Output Case, Step Number, Location, VX, VY)
//
// Shared values
//     reads  : Patterns, SeismicStories, StoryElevation_m, BaseStory, Hn_m;
//              UserInputs.GroundFloorArea_m2, UserInputs.StructuralSystem
//     writes : RedundancyRho["x"], RedundancyRho["y"]   (only the directions that can be computed;
//              RedundancyRho stays null when none can)

namespace SeismicWizard.Steps;

public class Step09Redundancy : IStep
{
    public string Title => "9 - Redundancy (rho)";

    public string[] Needs => new[]
    {
        nameof(Shared.Patterns), nameof(Shared.SeismicStories), nameof(Shared.StoryElevation_m),
        nameof(Shared.BaseStory), nameof(Shared.Hn_m),
    };

    public string[] Writes => new[] { nameof(Shared.RedundancyRho) };

    // 10 ft written in metres: the wall length factor 10 / l_w (ft) becomes 3.05 / l_w (m).
    private const double WallLengthFactor_m = 3.05;

    private static readonly int[] StepNumbers = { 1, 2, 3 };    // no e, +e, -e

    private const string ExportHelp =
        "To compute rho, export (or show) the tables 'Pier Forces' and 'Pier Section " +
        "Properties' for the design patterns, and type the ground floor area A_B (m²). " +
        "Formula: rho = 2 - 6.1 / (r_max sqrt(A_B)), 1.0 <= rho <= 1.5, " +
        "r_i = (V_wall / V_story)(3.05 / l_w) for walls in the lower 2/3 of the height.";

    /// <summary>The three ETABS tables this step works with.</summary>
    private record Tables(List<Row> Piers, Dictionary<(string Pier, string Story), PierSection> Sections, List<Row> Forces);

    /// <summary>The governing r_i of one story.</summary>
    private record StoryR(string Story, string Step, double StoryShear_kN, string Pier, double Length_m, double R_i);

    public StepResult Run(IModel model, Shared shared)
    {
        StepResult result = new(Title);
        List<Row> pierRows = EtabsTables.ReadTable(model, "Pier Forces", result, required: false);
        List<Row> sectionRows = EtabsTables.ReadTable(model, "Pier Section Properties", result, required: false);
        if (pierRows.Count == 0 || sectionRows.Count == 0)
        {
            result.AddMessage(Status.Note, "Pier tables not found. " + ExportHelp);
            return result;
        }
        double? area_m2 = shared.UserInputs.GroundFloorArea_m2;
        if (area_m2 == null || area_m2 == 0)
        {
            result.AddMessage(Status.Note, "Type the ground floor area A_B (m²) in the Inputs... window to " +
                                           "compute rho. " + ExportHelp);
            return result;
        }
        List<string>? stories = LowerTwoThirdsStories(shared, result);
        if (stories == null)
        {
            return result;
        }
        Tables tables = new(pierRows, EtabsTables.ReadPierSections(sectionRows),
            EtabsTables.ReadTable(model, "Story Forces", result));
        foreach (string direction in new[] { "x", "y" })
        {
            OneDirection(shared, result, tables, stories, direction, area_m2.Value);
        }
        ClosingNotes(result, shared);
        return result;
    }

    // ================================================================= stories
    /// <summary>Seismic stories whose top is at or below 2/3 of hn above the base story. null = error.</summary>
    private static List<string>? LowerTwoThirdsStories(Shared shared, StepResult result)
    {
        if (!shared.StoryElevation_m!.TryGetValue(shared.BaseStory!, out double baseElevation_m))
        {
            result.AddMessage(Status.Warn, $"Elevation of the base story '{shared.BaseStory}' is " +
                                           "unknown, so rho was not computed. Re-check from step 0.");
            return null;
        }
        double limit_m = 2.0 / 3.0 * shared.Hn_m!.Value;        // lower 2/3 of the height, NSCP 208.5.1.1
        List<string> stories = new();
        foreach (string name in shared.SeismicStories!)
        {
            if (!shared.StoryElevation_m.TryGetValue(name, out double elevation_m))
            {
                result.AddMessage(Status.Warn, $"Story '{name}': elevation unknown, left out of rho.");
                continue;
            }
            if (elevation_m - baseElevation_m <= limit_m + 0.001)
            {
                stories.Add(name);
            }
        }
        return stories;
    }

    // ================================================================= one direction
    /// <summary>Compute, report and store ρ for one direction.</summary>
    private static void OneDirection(Shared shared, StepResult result, Tables tables, List<string> stories,
        string direction, double area_m2)
    {
        string pattern = shared.Patterns!["design_" + direction];
        List<StoryR> storyResults = new();
        foreach (string story in stories)
        {
            StoryR? best = RForStory(shared, tables, pattern, story, direction);
            if (best != null)
            {
                storyResults.Add(best);
            }
        }
        result.AddTable($"Redundancy r_i {direction.ToUpper()}",
            new List<string> { "Story", "Step", "Story shear (kN)", "Governing pier", "l_w (m)", "r_i" },
            TableRows(storyResults));
        double r_max = 0.0;
        foreach (StoryR item in storyResults)
        {
            r_max = Math.Max(r_max, item.R_i);
        }
        if (r_max <= 0)
        {
            result.AddMessage(Status.Note, $"{direction.ToUpper()}: no pier with a known length and shear " +
                                           "was found in the lower 2/3. Check 'Pier Section Properties'.");
            return;
        }
        ReportRho(shared, result, direction, r_max, area_m2);
    }

    /// <summary>Largest r_i of one story over the 3 eccentricity steps. null if no data.</summary>
    private static StoryR? RForStory(Shared shared, Tables tables, string pattern, string story, string direction)
    {
        StoryR? best = null;
        foreach (int stepNumber in StepNumbers)
        {
            List<Row> forceRows = EtabsTables.SelectRows(tables.Forces, caseName: pattern, story: story,
                stepNumber: stepNumber, location: "Bottom");
            double? storyShear_kN = EtabsTables.LargestAbs(forceRows, "V" + direction.ToUpper());
            if (storyShear_kN == null || storyShear_kN == 0)
            {
                continue;
            }
            Dictionary<string, double> pierShears = PierShears_kN(tables.Piers, pattern, story, stepNumber);
            foreach (KeyValuePair<string, double> pierShear in pierShears)
            {
                PierSection? section = SectionFor(tables.Sections, pierShear.Key, story);
                if (section == null)
                {
                    continue;
                }
                double length_m = section.Length_m;
                double r_i = (pierShear.Value / storyShear_kN.Value) * (WallLengthFactor_m / length_m);  // UBC 1630.1.1
                if (best == null || r_i > best.R_i)
                {
                    string step = EtabsTables.EccentricityLabel(shared, pattern, stepNumber);
                    best = new StoryR(story, step, storyShear_kN.Value, pierShear.Key, length_m, r_i);
                }
            }
        }
        return best;
    }

    /// <summary>{pier: largest |V2|} at one story for one eccentricity step, any location.</summary>
    private static Dictionary<string, double> PierShears_kN(List<Row> pierRows, string pattern, string story, int stepNumber)
    {
        Dictionary<string, double> shears = new();
        foreach (Row row in EtabsTables.SelectRows(pierRows, caseName: pattern, story: story, stepNumber: stepNumber))
        {
            double? shear_kN = EtabsTables.Number(row, "V2");
            if (shear_kN == null)
            {
                continue;
            }
            string pier = EtabsTables.Text(row, "Pier");
            shears[pier] = Math.Max(shears.GetValueOrDefault(pier, 0.0), Math.Abs(shear_kN.Value));
        }
        return shears;
    }

    /// <summary>The section of (pier, story), names not case sensitive. null if not there.</summary>
    private static PierSection? SectionFor(Dictionary<(string Pier, string Story), PierSection> sections, string pier, string story)
    {
        foreach (KeyValuePair<(string Pier, string Story), PierSection> section in sections)
        {
            if (EtabsTables.SameName(section.Key.Pier, pier) && EtabsTables.SameName(section.Key.Story, story))
            {
                return section.Value;
            }
        }
        return null;
    }

    // ================================================================= reporting
    /// <summary>Detail table rows.</summary>
    private static List<List<object?>> TableRows(List<StoryR> storyResults)
    {
        List<List<object?>> rows = new();
        foreach (StoryR item in storyResults)
        {
            rows.Add(new List<object?>
            {
                item.Story, item.Step, Math.Round(item.StoryShear_kN, 1), item.Pier, item.Length_m,
                Math.Round(item.R_i, 4),
            });
        }
        return rows;
    }

    /// <summary>Compute ρ, store it, and add the line and messages (ρ > 1 = NOTE, lead D2).</summary>
    private static void ReportRho(Shared shared, StepResult result, string direction, double r_max, double area_m2)
    {
        double rho = Nscp2015.RedundancyRho(r_max, area_m2);   // ρ = 2 - 6.1/(r_max sqrt(A_B)), Eq. 208-3
        if (shared.RedundancyRho == null)
        {
            shared.RedundancyRho = new Dictionary<string, double>();    // made by the first direction computed
        }
        shared.RedundancyRho[direction] = rho;
        Log.Write($"Redundancy {direction}: r_max = {r_max:F4}, rho = {rho:F3}");
        string system = shared.UserInputs.StructuralSystem;
        double rhoLimit = Nscp2015.RedundancyRhoLimit(system);
        Status status = rho > rhoLimit + 1e-9 ? Status.Fail : Status.Note;
        result.AddLine($"rho {direction.ToUpper()} (r_max = {r_max:F3})", Math.Round(rho, 3), "",
            $"1.0 to {rhoLimit}", status);
        if (status == Status.Fail)
        {
            result.AddMessage(Status.Fail, $"rho {direction.ToUpper()} = {rho:F3} > {rhoLimit} for " +
                                           $"'{system}'. Add bays / walls so rho <= {rhoLimit}, re-run, " +
                                           "then Re-check.");
        }
        else if (rho > 1.0)
        {
            result.AddMessage(Status.Note, $"rho {direction.ToUpper()} = {rho:F3} > 1.0: use E = " +
                                           "rho x Eh + Ev in the load combinations (step 11).");
        }
    }

    /// <summary>NOTEs: only walls used; dual-system 0.8 r_i option.</summary>
    private static void ClosingNotes(StepResult result, Shared shared)
    {
        result.AddMessage(Status.Note, "Only wall piers are used. Frame columns are not included; " +
                                       "check them yourself if frames take a large share of the shear.");
        string system = EtabsTables.ToText(shared.UserInputs.StructuralSystem);
        if (system.ToLower().Contains("dual"))
        {
            result.AddMessage(Status.Note, "Dual system: r_i may be taken as 80 % of the value " +
                                           "calculated (0.8 r_i, NSCP 208.5.1.1 (verify)). Not applied " +
                                           "here; engineer's judgment.");
        }
    }
}
