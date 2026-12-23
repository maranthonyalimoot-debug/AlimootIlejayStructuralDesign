// Step01MassSource.cs - STEP 1: mass source and seismic weight W.
//
// Used by: StepList.cs.
//
// What it does
//     1. Reports the mass source: every load pattern and its multiplier, as set in ETABS.
//        It adds NOTES against the code basis (NSCP 208.5.1.1 (verify) / UBC 1630.1.1):
//          - dead load and superimposed dead load at 1.0
//          - permanent equipment at 1.0
//          - 25 % of floor live load in storage / warehouse occupancies
//          - where a partition load is used in floor design, at least 0.48 kPa
//          - roof live load is not included
//        The multipliers are the ENGINEER'S JUDGMENT: this step never fails them.
//     2. Warns if self mass may be counted twice (Self Mass ticked AND a DEAD pattern listed).
//     3. W = sum of (story mass x g) for the stories in the seismic range.
//        A blank or text mass cell is a WARN (that story is left out of W, so check it).
//
// ETABS tables read
//     "Mass Source Definition" (optional), "Mass Summary by Story"
//
// Shared values read     SeismicStories, PatternStoryRange (optional)
// Shared values written  StoryMass_ton, SeismicWeightW_kN, SeismicWeightByPattern_kN

namespace SeismicWizard.Steps;

public class Step01MassSource : IStep
{
    public string Title => "1 - Mass Source";

    public string[] Needs => new[] { nameof(Shared.SeismicStories) };

    public string[] Writes => new[]
    {
        nameof(Shared.StoryMass_ton), nameof(Shared.SeismicWeightW_kN), nameof(Shared.SeismicWeightByPattern_kN),
    };

    private const string MassSourceTable = "Mass Source Definition";
    private const string MassSummaryTable = "Mass Summary by Story";
    private const double PartitionLoadMinimum_kPa = 0.48;   // NSCP 208.5.1.1 item 2 (verify) / UBC 1630.1.1 item 2 (10 psf)

    /// <summary>One load pattern of a mass source. Multiplier is null when the cell is blank or text.</summary>
    private record MassSourcePattern(string Pattern, double? Multiplier);

    /// <summary>One mass source: its first row (it has the Yes/No flags) and its load patterns.</summary>
    private class MassSource
    {
        public Row FirstRow { get; set; } = new();
        public List<MassSourcePattern> Patterns { get; } = new();
    }

    public StepResult Run(IModel model, Shared shared)
    {
        StepResult result = new(Title);
        ReportMassSource(model, result);
        ComputeSeismicWeight(model, shared, result);
        if (shared.SeismicWeightW_kN != null)
        {
            WeightOfEachPattern(shared, result);
        }
        return result;
    }

    /// <summary>
    /// W of each seismic pattern, from its own story range (step 0). A drift pattern that stops
    /// lower than the design pattern (e.g. at Lower Roof) has a smaller W: ETABS uses that W for it.
    /// </summary>
    private static void WeightOfEachPattern(Shared shared, StepResult result)
    {
        Dictionary<string, double> weightByPattern = EtabsTables.NewNameDictionary<double>();
        Dictionary<string, StoryRange> ranges = shared.PatternStoryRange ?? EtabsTables.NewNameDictionary<StoryRange>();
        foreach (KeyValuePair<string, StoryRange> item in ranges)
        {
            string patternName = item.Key;
            StoryRange storyRange = item.Value;
            double totalMass_ton = 0.0;
            foreach (string storyName in storyRange.Stories)
            {
                totalMass_ton = totalMass_ton + shared.StoryMass_ton!.GetValueOrDefault(storyName, 0.0);
            }
            double weight_kN = totalMass_ton * Settings.GravityG;             // W = Σm g over this pattern's stories
            weightByPattern[patternName] = weight_kN;
            if (Math.Abs(weight_kN - shared.SeismicWeightW_kN!.Value) > 0.5)  // kN: a different range
            {
                result.AddLine($"Seismic weight W of '{patternName}' ({storyRange.BaseStory} to " +
                               $"{storyRange.TopStory})", Math.Round(weight_kN, 1), "kN");
            }
        }
        shared.SeismicWeightByPattern_kN = weightByPattern;
    }

    // ============================================================================ mass source report
    /// <summary>Report the default mass source with code-basis notes. Only NOTE / WARN, never FAIL.</summary>
    private static void ReportMassSource(IModel model, StepResult result)
    {
        List<Row> rows = EtabsTables.ReadTable(model, MassSourceTable, result, required: false);
        if (rows.Count == 0)
        {
            result.AddMessage(Status.Note, $"Export table '{MassSourceTable}' to check the mass source.");
            return;
        }
        Dictionary<string, MassSource> sources = GroupMassSources(rows);
        string defaultName = DefaultSourceName(sources);
        if (defaultName == "")
        {
            result.AddMessage(Status.Warn, "No default mass source was found. Set one as default in ETABS " +
                                           "(Define > Mass Source).");
            return;
        }

        MassSource source = sources[defaultName];
        ReportSourceFlags(defaultName, source.FirstRow, result);
        AddPatternTable(defaultName, source.Patterns, result);
        CheckSelfMassDoubleCount(source.FirstRow, source.Patterns, result);
        ListOtherSources(sources, defaultName, result);
        result.AddMessage(Status.Note, "Where a partition load is used in the floor design, at least " +
                                       $"{PartitionLoadMinimum_kPa} kPa of partition load must be in the mass " +
                                       "(NSCP 208.5.1.1 item 2 (verify) / UBC 1630.1.1 item 2).");
        result.AddMessage(Status.Note, "Mass source multipliers are the engineer's judgment. The notes above " +
                                       "only state the code basis; nothing here is a failure.");
    }

    /// <summary>
    /// ETABS writes one row per load pattern. The Name (and the Yes/No flags) are only on the first
    /// row of each mass source in some exports, so blank names belong to the source above.
    /// </summary>
    private static Dictionary<string, MassSource> GroupMassSources(List<Row> rows)
    {
        Dictionary<string, MassSource> sources = new();
        string currentName = "";
        foreach (Row row in rows)
        {
            string name = EtabsTables.Text(row, "Name");
            if (name != "")
            {
                currentName = name;
            }
            if (!sources.ContainsKey(currentName))
            {
                sources[currentName] = new MassSource { FirstRow = row };
            }
            string pattern = EtabsTables.Text(row, "Load Pattern");
            if (pattern != "")
            {
                double? multiplier = EtabsTables.Number(row, "Multiplier");
                sources[currentName].Patterns.Add(new MassSourcePattern(pattern, multiplier));
            }
        }
        return sources;
    }

    /// <summary>The source with Is Default = Yes (or the only one). "" if none.</summary>
    private static string DefaultSourceName(Dictionary<string, MassSource> sources)
    {
        foreach (KeyValuePair<string, MassSource> source in sources)
        {
            if (EtabsTables.IsYes(source.Value.FirstRow.Get("Is Default")))
            {
                return source.Key;
            }
        }
        if (sources.Count == 1)
        {
            return sources.Keys.First();
        }
        return "";
    }

    /// <summary>The Yes/No flags of the default mass source, as set in ETABS.</summary>
    private static void ReportSourceFlags(string defaultName, Row firstRow, StepResult result)
    {
        result.AddLine("Default mass source", defaultName);
        result.AddLine("Source: element self mass", EtabsTables.Text(firstRow, "Source Self Mass?"));
        result.AddLine("Source: additional mass", EtabsTables.Text(firstRow, "Source Added Mass?"));
        result.AddLine("Source: load patterns", EtabsTables.Text(firstRow, "Source Load Patterns?"));
    }

    /// <summary>One table row per load pattern, with a code-basis note where there is one.</summary>
    private static void AddPatternTable(string defaultName, List<MassSourcePattern> patterns, StepResult result)
    {
        List<List<object?>> tableRows = new();
        foreach (MassSourcePattern item in patterns)
        {
            string pattern = item.Pattern;
            if (item.Multiplier == null)
            {
                result.AddMessage(Status.Warn, $"Mass source '{defaultName}', pattern '{pattern}': the " +
                                               $"'Multiplier' in '{MassSourceTable}' is blank or not a number. " +
                                               "Check it in ETABS (Define > Mass Source).");
                tableRows.Add(new List<object?> { pattern, "blank", "" });
                continue;
            }
            double multiplier = item.Multiplier.Value;
            string note = CodeBasisNote(pattern, multiplier);
            tableRows.Add(new List<object?> { pattern, multiplier, note });
            if (note != "")
            {
                result.AddMessage(Status.Note, $"{pattern} x {multiplier}: {note}");
            }
        }
        result.AddTable($"Mass source '{defaultName}' (as set in ETABS)",
                        new List<string> { "Load pattern", "Multiplier", "Code basis note" }, tableRows);
    }

    /// <summary>Short note comparing one pattern's multiplier with the code basis. "" if nothing to say.</summary>
    private static string CodeBasisNote(string pattern, double multiplier)
    {
        string name = pattern.ToUpperInvariant();
        if (name.Contains("ROOF"))
        {
            return "Code basis: roof live load is not included in W.";
        }
        if (name.Contains("MECH") || name.Contains("EQUIP"))
        {
            if (multiplier != 1.0)
            {
                return "Code basis: permanent equipment at 1.0 (engineer's judgment).";
            }
            return "";
        }
        if (EtabsTables.IsLiveLoad(pattern))
        {
            return "Code basis: only 25% of storage/warehouse live load is required (engineer's judgment).";
        }
        if (EtabsTables.IsDeadLoad(pattern) || name.Contains("SUPER"))
        {
            if (multiplier != 1.0)
            {
                return "Code basis: dead and superimposed dead load at 1.0.";
            }
            return "";
        }
        return "";
    }

    /// <summary>Self Mass ticked AND a DEAD pattern listed: self weight may be counted twice.</summary>
    private static void CheckSelfMassDoubleCount(Row firstRow, List<MassSourcePattern> patterns, StepResult result)
    {
        if (!EtabsTables.IsYes(firstRow.Get("Source Self Mass?")))
        {
            return;
        }
        foreach (MassSourcePattern item in patterns)
        {
            string name = item.Pattern.ToUpperInvariant();
            if (name.Contains("DEAD") || name.Contains("SELF"))
            {
                result.AddMessage(Status.Warn, $"'Element self mass' is ticked AND pattern '{item.Pattern}' is " +
                                               $"listed. If '{item.Pattern}' has a self-weight multiplier, the self " +
                                               "weight is counted twice. Untick self mass or set that pattern's " +
                                               "self-weight multiplier to 0.");
                return;
            }
        }
    }

    /// <summary>NOTE the other (not default) mass sources, so the engineer checks which one is used.</summary>
    private static void ListOtherSources(Dictionary<string, MassSource> sources, string defaultName, StepResult result)
    {
        List<string> otherNames = new();
        foreach (string name in sources.Keys)
        {
            if (name != defaultName)
            {
                otherNames.Add(name);
            }
        }
        if (otherNames.Count > 0)
        {
            result.AddMessage(Status.Note, $"Other mass sources in the model: {string.Join(", ", otherNames)}. Check that " +
                                           "the modal case and the EQ patterns use the default one.");
        }
    }

    // ============================================================================ seismic weight W
    /// <summary>{story name: mass in ton or null} from "Mass Summary by Story" (lateral mass, UX column).
    /// null = the cell is blank or text.</summary>
    private static Dictionary<string, double?> ReadStoryMasses(IModel model, StepResult result)
    {
        List<Row> rows = EtabsTables.ReadTable(model, MassSummaryTable, result);
        Dictionary<string, double?> storyMass_ton = EtabsTables.NewNameDictionary<double?>();
        foreach (Row row in rows)
        {
            string story = EtabsTables.Text(row, "Story");
            if (story != "")
            {
                storyMass_ton[story] = EtabsTables.ToNumber(EtabsTables.GetValue(row, "UX", "Mass X"));
            }
        }
        return storyMass_ton;
    }

    /// <summary>W = sum of the seismic stories' mass x g. A missing story = BLOCK, a blank cell = WARN.</summary>
    private static void ComputeSeismicWeight(IModel model, Shared shared, StepResult result)
    {
        Dictionary<string, double?> storyMasses = ReadStoryMasses(model, result);
        List<List<object?>> tableRows = new();
        double totalMass_ton = 0.0;
        foreach (string storyName in shared.SeismicStories!)
        {
            if (!storyMasses.ContainsKey(storyName))       // not case sensitive
            {
                result.AddMessage(Status.Block, $"Story '{storyName}' is not in '{MassSummaryTable}'. " +
                                                "Re-run the analysis, then Re-check.");
                return;
            }
            double? mass_ton = storyMasses[storyName];
            if (mass_ton == null)
            {
                result.AddMessage(Status.Warn, $"Story '{storyName}': the mass ('UX') in '{MassSummaryTable}' is " +
                                               "blank or not a number, so it is LEFT OUT of W below. Check the " +
                                               "mass of that story in ETABS, then Re-check.");
                tableRows.Add(new List<object?> { storyName, "blank", "left out" });
                continue;
            }
            double weight_kN = mass_ton.Value * Settings.GravityG;     // w = m g
            totalMass_ton = totalMass_ton + mass_ton.Value;
            tableRows.Add(new List<object?> { storyName, Math.Round(mass_ton.Value, 3), Math.Round(weight_kN, 1) });
        }
        SaveSeismicWeight(storyMasses, totalMass_ton, tableRows, shared, result);
    }

    /// <summary>Write StoryMass_ton and W in Shared and show them.</summary>
    private static void SaveSeismicWeight(Dictionary<string, double?> storyMasses, double totalMass_ton,
        List<List<object?>> tableRows, Shared shared, StepResult result)
    {
        Dictionary<string, double> storyMass_ton = EtabsTables.NewNameDictionary<double>();
        foreach (KeyValuePair<string, double?> item in storyMasses)
        {
            if (item.Value != null)
            {
                storyMass_ton[item.Key] = item.Value.Value;     // only the stories with a number
            }
        }
        double seismicWeightW_kN = totalMass_ton * Settings.GravityG;   // W = Σm g   (NSCP 208.5.1.1 (verify))
        shared.StoryMass_ton = storyMass_ton;
        shared.SeismicWeightW_kN = seismicWeightW_kN;
        Log.Write($"Seismic weight W = {totalMass_ton:F3} ton x {Settings.GravityG} = {seismicWeightW_kN:F1} kN");

        tableRows.Add(new List<object?> { "TOTAL", Math.Round(totalMass_ton, 3), Math.Round(seismicWeightW_kN, 1) });
        result.AddTable("Story masses and weights (seismic range)",
                        new List<string> { "Story", "Mass (ton)", "Weight (kN)" }, tableRows);
        result.AddLine("Seismic mass", Math.Round(totalMass_ton, 3), "ton");
        result.AddLine($"Seismic weight W (g = {Settings.GravityG} m/s²)", Math.Round(seismicWeightW_kN, 1), "kN");
    }
}
