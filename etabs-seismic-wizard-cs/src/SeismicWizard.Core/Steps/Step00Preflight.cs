// Step00Preflight.cs - STEP 0: can the wizard read this model, and what is in it?
//
// Used by: StepList.cs (first step of the wizard).
//
// What it does
//     1. Checks that the analysis has been run.
//     2. Reads the stories (names, heights, elevations). The ETABS default bottom story "Base" is
//        not listed in "Story Definitions"; it is added at elevation 0 m.
//     3. Finds the auto-seismic load patterns (EX, EY and the optional drift patterns),
//        their "(1/3)", "(2/3)", "(3/3)" eccentricity variants, and the seismic story range
//        (Top Story / Bottom Story of the design X pattern, reported as set in ETABS).
//     4. Finds the response spectrum cases (SpecX, SpecY). Missing = NOTE (step 6 decides).
//     5. Finds the scaled RS combinations and tells ETABS to show them in the result tables.
//     The wizard only reports what it finds. It never changes the model.
//
// ETABS tables read
//     "Story Definitions", "Load Pattern Definitions - Auto Seismic - UBC 97",
//     "Load Pattern Definitions" (optional: load type Seismic / Seismic (Drift)), "Base Reactions"
//     (optional), "Load Case Definitions - Response Spectrum" (optional)
//
// Shared values read     none (this is the first step; only Shared.UserInputs.LoadSelection)
// Shared values written  see Writes below (described in Shared.cs)

namespace SeismicWizard.Steps;

public class Step00Preflight : IStep
{
    public string Title => "0 - Preflight";

    public string[] Needs => Array.Empty<string>();

    public string[] Writes => new[]
    {
        nameof(Shared.StoriesTopDown), nameof(Shared.StoryHeight_m), nameof(Shared.StoryElevation_m),
        nameof(Shared.SeismicStories), nameof(Shared.BaseStory), nameof(Shared.Hn_m),
        nameof(Shared.Patterns), nameof(Shared.RsCases), nameof(Shared.ScaledCombos),
        nameof(Shared.AutoSeismic), nameof(Shared.EccentricitySteps), nameof(Shared.LoadOptions),
        nameof(Shared.PatternStoryRange),
    };

    private const string StoryTable = "Story Definitions";
    private const string AutoSeismicTable = "Load Pattern Definitions - Auto Seismic - UBC 97";
    private const string LoadPatternsTable = "Load Pattern Definitions";
    private const string BaseReactionsTable = "Base Reactions";
    private const string RsCaseTable = "Load Case Definitions - Response Spectrum";

    /// <summary>What the "Choose loads..." window shows for "nothing".</summary>
    public const string NoneChoice = "(none)";

    /// <summary>One item you can pick in the "Choose loads..." window.
    /// Options = which list of Shared.LoadOptions fills the drop-down: "patterns", "rs_cases" or "combos".</summary>
    public record LoadChoice(string Key, string Label, string Options);

    // The items you can pick in the "Choose loads..." window (one drop-down each).
    public static readonly List<LoadChoice> LoadChoices = new()
    {
        new LoadChoice("pattern_design_x", "Seismic pattern - design X", "patterns"),
        new LoadChoice("pattern_design_y", "Seismic pattern - design Y", "patterns"),
        new LoadChoice("pattern_drift_x", "Seismic pattern - drift X", "patterns"),
        new LoadChoice("pattern_drift_y", "Seismic pattern - drift Y", "patterns"),
        new LoadChoice("rs_x", "Response spectrum case X", "rs_cases"),
        new LoadChoice("rs_y", "Response spectrum case Y", "rs_cases"),
        new LoadChoice("combo_design_x", "Scaled RS combination - design X", "combos"),
        new LoadChoice("combo_design_y", "Scaled RS combination - design Y", "combos"),
        new LoadChoice("combo_drift_x", "Scaled RS combination - drift X", "combos"),
        new LoadChoice("combo_drift_y", "Scaled RS combination - drift Y", "combos"),
    };

    private const string EtabsBaseStory = "Base";   // ETABS default bottom story, not in "Story Definitions"

    /// <summary>One eccentricity flag column of the auto-seismic table and its label.</summary>
    private record EccentricityFlag(string Column, string Label);

    // The eccentricity flag columns, in the order ETABS numbers the steps (Step Number 1, 2, 3).
    private static readonly Dictionary<string, List<EccentricityFlag>> EccentricityFlags = new()
    {
        ["x"] = new List<EccentricityFlag>
        {
            new("X Dir?", "no e"), new("X Dir Plus Ecc?", "+e"), new("X Dir Minus Ecc?", "-e"),
        },
        ["y"] = new List<EccentricityFlag>
        {
            new("Y Dir?", "no e"), new("Y Dir Plus Ecc?", "+e"), new("Y Dir Minus Ecc?", "-e"),
        },
    };

    /// <summary>What to look for: the name in Settings.cs, the direction, drift or not, and a label.</summary>
    private record PatternWanted(string SettingsName, string Direction, bool IsDrift, string Label);

    // Key in Shared.Patterns -> what to look for.
    private static readonly Dictionary<string, PatternWanted> PatternsWanted = new()
    {
        ["design_x"] = new PatternWanted(Settings.SeismicPatternX, "x", false, "EQ design X"),
        ["design_y"] = new PatternWanted(Settings.SeismicPatternY, "y", false, "EQ design Y"),
        ["drift_x"] = new PatternWanted(Settings.DriftPatternX, "x", true, "EQ drift X"),
        ["drift_y"] = new PatternWanted(Settings.DriftPatternY, "y", true, "EQ drift Y"),
    };

    private static readonly Dictionary<string, string> ScaledCombosWanted = new()
    {
        ["design_x"] = Settings.ScaledRsComboDesignX,
        ["design_y"] = Settings.ScaledRsComboDesignY,
        ["drift_x"] = Settings.ScaledRsComboDriftX,
        ["drift_y"] = Settings.ScaledRsComboDriftY,
    };

    /// <summary>The wizard's guess for one load: its name ("" = none) and how it was found.</summary>
    private record Guess(string Name, string How);

    /// <summary>"EX(2/3)" -> Parent "EX", Number 2.   "EX" -> Parent "EX", Number null.</summary>
    private record VariantName(string Parent, int? Number);

    public StepResult Run(IModel model, Shared shared)
    {
        StepResult result = new(Title);
        if (!model.AnalysisHasRun())
        {
            result.AddMessage(Status.Block, "The model has not been analysed. Run the analysis in ETABS " +
                                            "(F5), then press Re-check.");
            return result;
        }
        result.AddLine("Analysis has been run", "Yes");

        List<List<object?>> foundRows = new();     // rows for the "What the wizard found" table
        shared.LoadOptions = new Dictionary<string, List<string>>    // for "Choose loads..."
        {
            ["patterns"] = new List<string>(),
            ["rs_cases"] = new List<string>(),
            ["combos"] = new List<string>(),
        };
        if (!ReadStories(model, shared, result))
        {
            return result;
        }
        if (!ReadSeismicPatterns(model, shared, result, foundRows))
        {
            return result;
        }
        if (!ReadStoryRange(shared, result))
        {
            return result;
        }
        List<Row> baseReactionRows = EtabsTables.ReadTable(model, BaseReactionsTable, result, required: false);
        FindRsCases(model, shared, result, foundRows, baseReactionRows);
        FindScaledCombos(model, shared, result, foundRows, baseReactionRows);
        result.AddTable("What the wizard found in the model",
                        new List<string> { "Item", "ETABS name", "How it was found" }, foundRows);
        return result;
    }

    // ============================================================================ stories
    /// <summary>Read "Story Definitions" (listed top to bottom). Returns false (BLOCK) if it cannot.</summary>
    private static bool ReadStories(IModel model, Shared shared, StepResult result)
    {
        List<Row> rows = EtabsTables.ReadTable(model, StoryTable, result);
        List<StoryInfo> storiesTopDown = StoriesFromRows(rows, result);
        if (storiesTopDown.Count == 0)
        {
            return false;
        }
        storiesTopDown = AddElevations(storiesTopDown);

        Dictionary<string, double> storyHeight_m = EtabsTables.NewNameDictionary<double>();
        Dictionary<string, double> storyElevation_m = EtabsTables.NewNameDictionary<double>();
        foreach (StoryInfo story in storiesTopDown)
        {
            storyHeight_m[story.Name] = story.Height_m;
            storyElevation_m[story.Name] = story.Elevation_m;
        }
        shared.StoriesTopDown = storiesTopDown;
        shared.StoryHeight_m = storyHeight_m;
        shared.StoryElevation_m = storyElevation_m;
        result.AddLine("Number of stories in the model (with the base)", storiesTopDown.Count);

        List<string> logParts = new();
        foreach (StoryInfo story in storiesTopDown)
        {
            logParts.Add($"{story.Name}: {story.Elevation_m}");
        }
        Log.Write($"Stories (top first): {string.Join(", ", logParts)}");
        return true;
    }

    /// <summary>The stories (top first, elevations still 0), plus "Base" at the bottom.
    /// An empty list with a BLOCK message if a height is blank or text.</summary>
    private static List<StoryInfo> StoriesFromRows(List<Row> rows, StepResult result)
    {
        if (rows.Count == 0)
        {
            result.AddMessage(Status.Block, $"Table '{StoryTable}' is empty. Check the model, then Re-check.");
            return new List<StoryInfo>();
        }
        List<StoryInfo> storiesTopDown = new();
        foreach (Row row in rows)
        {
            string name = EtabsTables.Text(row, "Name");
            double? height_m = EtabsTables.Number(row, "Height");
            if (height_m == null)
            {
                result.AddMessage(Status.Block, $"Story '{name}': the 'Height' in table '{StoryTable}' is " +
                                                "blank or not a number. Check the story data, then Re-check.");
                return new List<StoryInfo>();
            }
            storiesTopDown.Add(new StoryInfo(name, height_m.Value, 0.0));
        }

        List<string> names = new();
        foreach (StoryInfo story in storiesTopDown)
        {
            names.Add(story.Name);
        }
        if (EtabsTables.FindName(names, EtabsBaseStory) == null)
        {
            // ETABS always has a bottom story "Base" at elevation 0 that is not in the table.
            storiesTopDown.Add(new StoryInfo(EtabsBaseStory, 0.0, 0.0));
        }
        return storiesTopDown;
    }

    /// <summary>Elevation of each story = sum of the heights from the bottom (the base is at 0 m).
    /// Returns the same stories with their elevations filled in.</summary>
    private static List<StoryInfo> AddElevations(List<StoryInfo> storiesTopDown)
    {
        List<StoryInfo> withElevations = new(storiesTopDown);
        double elevation_m = 0.0;
        for (int index = withElevations.Count - 1; index >= 0; index--)      // bottom story first
        {
            StoryInfo story = withElevations[index];
            elevation_m = elevation_m + story.Height_m;
            // "with" makes a copy of the story with only the elevation changed.
            withElevations[index] = story with { Elevation_m = Math.Round(elevation_m, 6) };
        }
        return withElevations;
    }

    /// <summary>Position of a story in the top-down list, or null if not found.</summary>
    private static int? FindStoryIndex(List<StoryInfo> storiesTopDown, string storyName)
    {
        for (int index = 0; index < storiesTopDown.Count; index++)
        {
            if (EtabsTables.SameName(storiesTopDown[index].Name, storyName))
            {
                return index;
            }
        }
        return null;
    }

    /// <summary>
    /// The story range of one auto-seismic pattern, as set in ETABS (Top Story / Bottom Story):
    /// top story, base story, stories (top first, base not included) and hn.
    /// null if the Top / Bottom Story is not in "Story Definitions".
    /// </summary>
    private static StoryRange? StoryRangeOf(Shared shared, string patternName)
    {
        List<StoryInfo> stories = shared.StoriesTopDown!;
        Row parentRow = shared.AutoSeismic![patternName].Parent;
        int? topIndex = FindStoryIndex(stories, EtabsTables.Text(parentRow, "Top Story"));
        int? bottomIndex = FindStoryIndex(stories, EtabsTables.Text(parentRow, "Bottom Story"));
        if (topIndex == null || bottomIndex == null || topIndex.Value >= bottomIndex.Value)
        {
            return null;
        }
        List<string> storyNames = new();
        for (int index = topIndex.Value; index < bottomIndex.Value; index++)
        {
            storyNames.Add(stories[index].Name);
        }
        // hn = height from the seismic base (Bottom Story) up to the Top Story, m
        double hn_m = stories[topIndex.Value].Elevation_m - stories[bottomIndex.Value].Elevation_m;
        return new StoryRange(stories[topIndex.Value].Name, stories[bottomIndex.Value].Name, storyNames,
                              Math.Round(hn_m, 6));
    }

    /// <summary>
    /// The story range of every seismic pattern. The design X range is the building's seismic
    /// range (SeismicStories, BaseStory, Hn_m). Other patterns may have their own range, e.g. a
    /// drift pattern from Ground to Lower Roof while the design pattern goes to Upper Roof:
    /// each pattern is then checked with its own range (steps 1, 4 and 7).
    /// </summary>
    private static bool ReadStoryRange(Shared shared, StepResult result)
    {
        string designX = shared.Patterns!["design_x"];
        StoryRange? designRange = StoryRangeOf(shared, designX);
        if (designRange == null)
        {
            Row parentRow = shared.AutoSeismic![designX].Parent;
            result.AddMessage(Status.Block, $"Pattern '{designX}': Top Story '{EtabsTables.Text(parentRow, "Top Story")}' / " +
                                            $"Bottom Story '{EtabsTables.Text(parentRow, "Bottom Story")}' were not found " +
                                            $"in '{StoryTable}'. Check the auto-seismic pattern in ETABS, then Re-check.");
            return false;
        }
        shared.SeismicStories = designRange.Stories;
        shared.BaseStory = designRange.BaseStory;
        shared.Hn_m = designRange.Hn_m;
        result.AddLine("Top Story (as set in ETABS)", designRange.TopStory);
        result.AddLine("Bottom Story / seismic base (as set in ETABS)", designRange.BaseStory);
        result.AddLine("Height hn", Math.Round(designRange.Hn_m, 3), "m");
        result.AddLine("Number of stories in the seismic range", designRange.Stories.Count);

        Dictionary<string, StoryRange> patternStoryRange = EtabsTables.NewNameDictionary<StoryRange>();
        List<List<object?>> tableRows = new();
        foreach (KeyValuePair<string, string> pattern in shared.Patterns)
        {
            string patternName = pattern.Value;
            if (patternName == "")
            {
                continue;
            }
            StoryRange? storyRange = StoryRangeOf(shared, patternName);
            if (storyRange == null)
            {
                result.AddMessage(Status.Warn, $"Pattern '{patternName}': its Top / Bottom Story was not found in " +
                                               $"'{StoryTable}', so the range of '{designX}' is used for it.");
                storyRange = designRange;
            }
            patternStoryRange[patternName] = storyRange;
            tableRows.Add(new List<object?>
            {
                PatternsWanted[pattern.Key].Label, patternName, storyRange.TopStory, storyRange.BaseStory,
                storyRange.Stories.Count, Math.Round(storyRange.Hn_m, 3),
            });
        }
        shared.PatternStoryRange = patternStoryRange;
        result.AddTable("Story range of each seismic pattern (as set in ETABS)",
                        new List<string> { "Item", "Pattern", "Top Story", "Bottom Story", "Stories", "hn (m)" },
                        tableRows);
        CompareStoryRanges(shared, result);
        return true;
    }

    private static bool SameRange(StoryRange rangeA, StoryRange rangeB)
    {
        return EtabsTables.SameName(rangeA.TopStory, rangeB.TopStory)
               && EtabsTables.SameName(rangeA.BaseStory, rangeB.BaseStory);
    }

    /// <summary>
    /// Design X and design Y with different ranges = WARN (usually a slip).
    /// A drift pattern with its own range = NOTE only (allowed; it is checked with its own range).
    /// </summary>
    private static void CompareStoryRanges(Shared shared, StepResult result)
    {
        Dictionary<string, string> patterns = shared.Patterns!;
        Dictionary<string, StoryRange> ranges = shared.PatternStoryRange!;
        StoryRange designXRange = ranges[patterns["design_x"]];
        if (!SameRange(ranges[patterns["design_y"]], designXRange))
        {
            result.AddMessage(Status.Warn, $"Pattern '{patterns["design_y"]}' has a different Top/Bottom Story from " +
                                           $"'{patterns["design_x"]}'. Each is checked with its own range. Make both " +
                                           "the same in ETABS if that was not intended.");
        }
        foreach (string key in new[] { "drift_x", "drift_y" })
        {
            string driftPattern = patterns.GetValueOrDefault(key, "");
            if (driftPattern != "" && !SameRange(ranges[driftPattern], designXRange))
            {
                StoryRange driftRange = ranges[driftPattern];
                result.AddMessage(Status.Note, $"Drift pattern '{driftPattern}' covers {driftRange.BaseStory} to " +
                                               $"{driftRange.TopStory} (hn = {driftRange.Hn_m:F2} m). Its W, " +
                                               "hn and drift check use this range.");
            }
        }
    }

    // ============================================================================ auto-seismic patterns
    /// <summary>
    /// Parent "EX", Number 2 for "EX(2/3)".   Parent "EX", Number null for "EX".
    /// The "(n/3)" rows are the eccentricity variants ETABS makes for one auto-seismic pattern.
    /// </summary>
    private static VariantName SplitVariantName(string? name)
    {
        string text = EtabsTables.ToText(name);
        VariantName notAVariant = new(text, null);
        if (!text.EndsWith(")") || !text.Contains('('))
        {
            return notAVariant;
        }
        int openPosition = text.LastIndexOf('(');
        string inside = text.Substring(openPosition + 1, text.Length - openPosition - 2);   // e.g. "2/3"
        if (!inside.Contains('/'))
        {
            return notAVariant;
        }
        string numberText = inside.Split('/')[0];
        if (!IsAllDigits(numberText))
        {
            return notAVariant;
        }
        return new VariantName(text.Substring(0, openPosition).Trim(), int.Parse(numberText));
    }

    /// <summary>True for "2" or "12"; false for "" or "a".</summary>
    private static bool IsAllDigits(string text)
    {
        if (text == "")
        {
            return false;
        }
        foreach (char character in text)
        {
            if (!char.IsDigit(character))
            {
                return false;
            }
        }
        return true;
    }

    /// <summary>{parent name: its parent row and its variant rows in order 1, 2, 3}.</summary>
    private static Dictionary<string, AutoSeismicGroup> GroupAutoSeismicRows(List<Row> rows)
    {
        Dictionary<string, AutoSeismicGroup> groups = EtabsTables.NewNameDictionary<AutoSeismicGroup>();
        // parent name -> {number: row}
        Dictionary<string, SortedDictionary<int, Row>> variantsByNumber = EtabsTables.NewNameDictionary<SortedDictionary<int, Row>>();
        foreach (Row row in rows)
        {
            VariantName split = SplitVariantName(row.Get("Name"));
            if (split.Number == null)
            {
                groups[split.Parent] = new AutoSeismicGroup { Parent = row };
                variantsByNumber[split.Parent] = new SortedDictionary<int, Row>();
            }
        }
        foreach (Row row in rows)
        {
            VariantName split = SplitVariantName(row.Get("Name"));
            if (split.Number != null && groups.ContainsKey(split.Parent))
            {
                variantsByNumber[split.Parent][split.Number.Value] = row;
            }
        }

        foreach (KeyValuePair<string, AutoSeismicGroup> group in groups)
        {
            // A SortedDictionary gives the rows in number order: 1, 2, 3.
            foreach (Row variantRow in variantsByNumber[group.Key].Values)
            {
                group.Value.Variants.Add(variantRow);
            }
        }
        return groups;
    }

    /// <summary>"x", "y" or "" from the direction flags of the parent row.</summary>
    private static string PatternDirection(Row parentRow)
    {
        foreach (string direction in new[] { "x", "y" })
        {
            foreach (EccentricityFlag flag in EccentricityFlags[direction])
            {
                if (EtabsTables.IsYes(parentRow.Get(flag.Column)))
                {
                    return direction;
                }
            }
        }
        return "";
    }

    /// <summary>
    /// Find the design and drift seismic patterns for X and Y. Your choice in "Choose loads..." is
    /// used first; otherwise the wizard guesses from what is defined in ETABS: every UBC 97
    /// auto-seismic pattern, its direction (X Dir? / Y Dir? flags) and its load type ("Seismic" =
    /// design, "Seismic (Drift)" = drift). BLOCK if no design pattern is found for X or Y.
    /// </summary>
    private static bool ReadSeismicPatterns(IModel model, Shared shared, StepResult result, List<List<object?>> foundRows)
    {
        List<Row> rows = EtabsTables.ReadTable(model, AutoSeismicTable, result);
        Dictionary<string, AutoSeismicGroup> groups = GroupAutoSeismicRows(rows);
        Dictionary<string, string> patternTypes = ReadPatternTypes(model, result);
        List<string> groupNames = groups.Keys.ToList();
        shared.LoadOptions!["patterns"] = groupNames;
        Dictionary<string, string> patterns = new();
        foreach (KeyValuePair<string, PatternWanted> wanted in PatternsWanted)
        {
            Guess guess = GuessPattern(groups, patternTypes, wanted.Value, result);
            patterns[wanted.Key] = Choose(shared, "pattern_" + wanted.Key, groupNames, guess,
                                          wanted.Value.Label, foundRows, result);
        }
        if (patterns["design_x"] == "" || patterns["design_y"] == "")
        {
            BlockNoDesignPattern(groups, patternTypes, result);
            return false;
        }

        shared.Patterns = patterns;
        Dictionary<string, AutoSeismicGroup> autoSeismic = EtabsTables.NewNameDictionary<AutoSeismicGroup>();
        Dictionary<string, Dictionary<int, string>> eccentricitySteps = EtabsTables.NewNameDictionary<Dictionary<int, string>>();
        foreach (string patternName in patterns.Values)
        {
            if (patternName == "")
            {
                continue;
            }
            AutoSeismicGroup group = groups[patternName];
            autoSeismic[patternName] = group;
            string direction = PatternDirection(group.Parent);
            eccentricitySteps[patternName] = EccentricitySteps(group, direction, result);
        }
        shared.AutoSeismic = autoSeismic;
        shared.EccentricitySteps = eccentricitySteps;
        Log.Write($"Seismic patterns: {string.Join(", ", patterns)}");
        return true;
    }

    /// <summary>
    /// {pattern name: load type text} from "Load Pattern Definitions", e.g. {"EQX": "Seismic",
    /// "EQX_DRIFT": "Seismic (Drift)"}. Empty if the table is not available (then the name is used).
    /// </summary>
    private static Dictionary<string, string> ReadPatternTypes(IModel model, StepResult result)
    {
        Dictionary<string, string> patternTypes = EtabsTables.NewNameDictionary<string>();
        foreach (Row row in EtabsTables.ReadTable(model, LoadPatternsTable, result, required: false))
        {
            string name = EtabsTables.ToText(EtabsTables.GetValue(row, "Name", "Load Pattern", "LoadPat"));
            string loadType = EtabsTables.ToText(EtabsTables.GetValue(row, "Type", "Load Type", "Design Type"));
            if (name != "")
            {
                patternTypes[name] = loadType;
            }
        }
        return patternTypes;
    }

    /// <summary>
    /// True for a drift-level seismic pattern. Uses the ETABS load type "Seismic (Drift)" when known,
    /// otherwise the word DRIFT in the name.
    /// </summary>
    private static bool IsDriftPattern(string patternName, Dictionary<string, string> patternTypes)
    {
        if (patternTypes.TryGetValue(patternName, out string? loadType) && loadType != "")
        {
            return loadType.ToLowerInvariant().Contains("drift");
        }
        return patternName.ToUpperInvariant().Contains("DRIFT");
    }

    /// <summary>Text for the 'How it was found' column.</summary>
    private static string HowTypeWasFound(string patternName, Dictionary<string, string> patternTypes)
    {
        if (patternTypes.ContainsKey(patternName))
        {
            return "detected: auto-seismic UBC 97, direction flags and load type";
        }
        return "detected: auto-seismic UBC 97, direction flags and name";
    }

    /// <summary>Auto-seismic patterns with the wanted direction and the wanted type (design or drift).</summary>
    private static List<string> PatternCandidates(Dictionary<string, AutoSeismicGroup> groups,
        Dictionary<string, string> patternTypes, PatternWanted wanted)
    {
        List<string> candidates = new();
        foreach (KeyValuePair<string, AutoSeismicGroup> group in groups)
        {
            bool sameDirection = PatternDirection(group.Value.Parent) == wanted.Direction;
            bool sameKind = IsDriftPattern(group.Key, patternTypes) == wanted.IsDrift;
            if (sameDirection && sameKind)
            {
                candidates.Add(group.Key);
            }
        }
        return candidates;
    }

    /// <summary>
    /// The wizard's guess for one direction and type (name "" if none).
    /// If ETABS has several, the name in Settings.cs decides, else the first one (with a NOTE).
    /// </summary>
    private static Guess GuessPattern(Dictionary<string, AutoSeismicGroup> groups,
        Dictionary<string, string> patternTypes, PatternWanted wanted, StepResult result)
    {
        List<string> candidates = PatternCandidates(groups, patternTypes, wanted);
        if (candidates.Count == 0)
        {
            return new Guess("", "not found");
        }
        if (candidates.Count == 1)
        {
            return new Guess(candidates[0], HowTypeWasFound(candidates[0], patternTypes));
        }
        string? chosen = EtabsTables.FindName(candidates, wanted.SettingsName);
        if (chosen != null)
        {
            return new Guess(chosen, "several found; Settings.cs name used");
        }
        result.AddMessage(Status.Note, $"Several patterns could be {wanted.Label}: {string.Join(", ", candidates)}. " +
                                       $"'{candidates[0]}' was used. Press 'Choose loads...' to pick another.");
        return new Guess(candidates[0], "several found; first one used");
    }

    /// <summary>BLOCK message that lists what WAS found, so the engineer can see what is wrong.</summary>
    private static void BlockNoDesignPattern(Dictionary<string, AutoSeismicGroup> groups,
        Dictionary<string, string> patternTypes, StepResult result)
    {
        List<string> found = new();
        foreach (KeyValuePair<string, AutoSeismicGroup> group in groups)
        {
            string direction = PatternDirection(group.Value.Parent).ToUpperInvariant();
            if (direction == "")
            {
                direction = "no direction";
            }
            string kind = IsDriftPattern(group.Key, patternTypes) ? "drift" : "design";
            found.Add($"{group.Key} ({direction}, {kind})");
        }
        string foundText = found.Count > 0 ? string.Join(", ", found) : "none";
        result.AddMessage(Status.Block, "A UBC 97 auto-seismic DESIGN pattern (load type 'Seismic') is needed " +
                                        $"for both X and Y. Auto-seismic patterns found: {foundText}. " +
                                        "Pick them with 'Choose loads...', or define the missing one in ETABS, " +
                                        "run, then Re-check.");
    }

    /// <summary>{1: "no e", 2: "+e", 3: "-e"} from the parent's flags, in ETABS step order.</summary>
    private static Dictionary<int, string> EccentricitySteps(AutoSeismicGroup group, string direction, StepResult result)
    {
        Dictionary<int, string> steps = new();
        int stepNumber = 1;
        List<EccentricityFlag> flags = EccentricityFlags.GetValueOrDefault(direction, new List<EccentricityFlag>());
        foreach (EccentricityFlag flag in flags)
        {
            if (EtabsTables.IsYes(group.Parent.Get(flag.Column)))
            {
                steps[stepNumber] = flag.Label;
                stepNumber = stepNumber + 1;
            }
        }

        string patternName = EtabsTables.Text(group.Parent, "Name");
        if (steps.Count < 3)
        {
            result.AddMessage(Status.Warn, $"Pattern '{patternName}' does not have all three eccentricity cases " +
                                           "(no e, +e, -e) ticked. Tick all three in ETABS, run, then Re-check.");
        }
        if (group.Variants.Count != steps.Count)
        {
            result.AddMessage(Status.Warn, $"Pattern '{patternName}': found {group.Variants.Count} '(n/3)' rows " +
                                           $"but {steps.Count} ticked eccentricity cases. Re-run the analysis.");
        }
        return steps;
    }

    // ============================================================================ response spectrum
    /// <summary>Add a name to the list if it is not blank and not there yet (not case sensitive).</summary>
    private static void AddUniqueName(List<string> names, string name)
    {
        if (name != "" && EtabsTables.FindName(names, name) == null)
        {
            names.Add(name);
        }
    }

    /// <summary>Names of RS cases: from the RS case definition table if exported, else from Base Reactions.</summary>
    private static List<string> RsCaseCandidates(IModel model, StepResult result, List<Row> baseReactionRows)
    {
        List<string> names = new();
        foreach (Row row in EtabsTables.ReadTable(model, RsCaseTable, result, required: false))
        {
            AddUniqueName(names, EtabsTables.Text(row, "Name"));
        }
        if (names.Count > 0)
        {
            return names;
        }
        foreach (Row row in EtabsTables.RowsWhere(baseReactionRows, "Case Type", "LinRespSpec"))
        {
            AddUniqueName(names, EtabsTables.Text(row, "Output Case"));
        }
        return names;
    }

    /// <summary>Find the RS cases for X and Y (your choice first, else a guess). Missing = NOTE only:
    /// step 6 decides if they are needed (dynamic analysis).</summary>
    private static void FindRsCases(IModel model, Shared shared, StepResult result, List<List<object?>> foundRows,
        List<Row> baseReactionRows)
    {
        List<string> candidates = RsCaseCandidates(model, result, baseReactionRows);
        shared.LoadOptions!["rs_cases"] = candidates;
        Dictionary<string, string> rsCases = new();
        Dictionary<string, string> settingsNames = new() { ["x"] = Settings.RsCaseX, ["y"] = Settings.RsCaseY };
        foreach (KeyValuePair<string, string> item in settingsNames)
        {
            string direction = item.Key;
            Guess guess = GuessRsCase(candidates, direction, item.Value, baseReactionRows);
            rsCases[direction] = Choose(shared, "rs_" + direction, candidates, guess,
                                        $"RS case {direction.ToUpperInvariant()}", foundRows, result);
        }
        shared.RsCases = rsCases;
        if (rsCases["x"] == "" || rsCases["y"] == "")
        {
            result.AddMessage(Status.Note, "A response spectrum case for X or Y was not found. It is only needed " +
                                           "when dynamic analysis is required (step 5 decides, step 6 checks). " +
                                           "Pick it with 'Choose loads...'.");
        }
    }

    /// <summary>The wizard's guess: the Settings.cs name, else the RS case that pushes in this direction.</summary>
    private static Guess GuessRsCase(List<string> candidates, string direction, string settingsName, List<Row> baseReactionRows)
    {
        string? realName = EtabsTables.FindName(candidates, settingsName);
        if (realName != null)
        {
            return new Guess(realName, "Settings.cs name");
        }
        foreach (string name in candidates)
        {
            if (MainDirectionOfCase(baseReactionRows, name) == direction)
            {
                return new Guess(name, "detected: largest base shear direction");
            }
        }
        return new Guess("", "not found");
    }

    /// <summary>"x" if |FX| > |FY| in Base Reactions for this case, "y" if smaller, "" if no numbers.</summary>
    private static string MainDirectionOfCase(List<Row> baseReactionRows, string caseName)
    {
        List<Row> rows = EtabsTables.SelectRows(baseReactionRows, caseName: caseName);
        double? forceX_kN = EtabsTables.LargestAbs(rows, "FX");
        double? forceY_kN = EtabsTables.LargestAbs(rows, "FY");
        if (forceX_kN == null || forceY_kN == null)
        {
            return "";
        }
        if (forceX_kN.Value > forceY_kN.Value)
        {
            return "x";
        }
        return "y";
    }

    // ============================================================================ scaled combinations
    /// <summary>Combination names from ETABS, plus any "Combination" rows already in Base Reactions.</summary>
    private static List<string> AllComboNames(IModel model, List<Row> baseReactionRows)
    {
        List<string> names = new();
        foreach (string name in model.ComboNames())
        {
            AddUniqueName(names, EtabsTables.ToText(name));
        }
        foreach (Row row in EtabsTables.RowsWhere(baseReactionRows, "Case Type", "Combination"))
        {
            AddUniqueName(names, EtabsTables.Text(row, "Output Case"));
        }
        return names;
    }

    /// <summary>Find the 4 scaled RS combos (your choice first, else a guess). Missing ones are only a
    /// NOTE here; step 6 checks them.</summary>
    private static void FindScaledCombos(IModel model, Shared shared, StepResult result, List<List<object?>> foundRows,
        List<Row> baseReactionRows)
    {
        List<string> comboNames = AllComboNames(model, baseReactionRows);
        shared.LoadOptions!["combos"] = comboNames;
        Dictionary<string, string> scaledCombos = new();
        foreach (KeyValuePair<string, string> wanted in ScaledCombosWanted)
        {
            Guess guess = GuessScaledCombo(comboNames, wanted.Key, wanted.Value);
            scaledCombos[wanted.Key] = Choose(shared, "combo_" + wanted.Key, comboNames, guess,
                                              $"Scaled RS combo ({wanted.Key})", foundRows, result);
        }
        shared.ScaledCombos = scaledCombos;

        List<string> combosToShow = new();
        foreach (string name in scaledCombos.Values)
        {
            if (name != "")
            {
                combosToShow.Add(name);
            }
        }
        model.ShowCombos(combosToShow);
    }

    /// <summary>
    /// The wizard's guess for one scaled RS combination, e.g. key "drift_x":
    /// the Settings.cs name if it exists, else a combination with SCALED in the name, the word
    /// DRIFT only for the drift ones, and the direction letter (X or Y) in the rest of the name
    /// (so "_SCALED_SPECXY" is a guess for both design X and design Y: it is one SRSS combination
    /// of SpecX and SpecY with the scale factors in it).
    /// </summary>
    private static Guess GuessScaledCombo(List<string> comboNames, string key, string wantedName)
    {
        string? realName = EtabsTables.FindName(comboNames, wantedName);
        if (realName != null)
        {
            return new Guess(realName, "Settings.cs name");
        }
        bool wantsDrift = key.StartsWith("drift");
        string directionLetter = key.Substring(key.Length - 1).ToUpperInvariant();     // "x" -> "X"
        foreach (string name in comboNames)
        {
            string upperName = name.ToUpperInvariant();
            if (!upperName.Contains("SCALED") || upperName.Contains("DRIFT") != wantsDrift)
            {
                continue;
            }
            string restOfName = upperName.Replace("SCALED", "").Replace("DRIFT", "");
            if (restOfName.Contains(directionLetter))
            {
                return new Guess(name, "guessed from the name - check it");
            }
        }
        return new Guess("", "not found");
    }

    // ============================================================================ your choices ("Choose loads...")
    /// <summary>
    /// What you picked in the "Choose loads..." window for this item:
    /// null = nothing picked (use the guess), "" = you picked "(none)", else the name.
    /// </summary>
    private static string? UserChoice(Shared shared, string choiceKey)
    {
        Dictionary<string, string> loadSelection = shared.UserInputs.LoadSelection ?? new Dictionary<string, string>();
        if (!loadSelection.TryGetValue(choiceKey, out string? choice) || choice == null)
        {
            return null;
        }
        if (choice == NoneChoice)
        {
            return "";
        }
        return choice;
    }

    /// <summary>
    /// Your choice if you made one (and it still exists in the model), else the wizard's guess.
    /// Adds a row to the "What the wizard found" table. Returns the ETABS name, or "".
    /// </summary>
    private static string Choose(Shared shared, string choiceKey, List<string> options, Guess guess, string label,
        List<List<object?>> foundRows, StepResult result)
    {
        string? choice = UserChoice(shared, choiceKey);
        if (choice == "")
        {
            foundRows.Add(new List<object?> { label, NoneChoice, "selected by you" });
            return "";
        }
        if (choice != null)
        {
            string? realName = EtabsTables.FindName(options, choice);
            if (realName != null)
            {
                foundRows.Add(new List<object?> { label, realName, "selected by you" });
                return realName;
            }
            result.AddMessage(Status.Warn, $"Your choice '{choice}' for {label} is not in the model any more, " +
                                           "so the wizard's guess is used. Press 'Choose loads...' to pick again.");
        }
        if (guess.Name == "")
        {
            foundRows.Add(new List<object?> { label, NoneChoice, "not found - press 'Choose loads...'" });
        }
        else
        {
            foundRows.Add(new List<object?> { label, guess.Name, guess.How });
        }
        return guess.Name;
    }
}
