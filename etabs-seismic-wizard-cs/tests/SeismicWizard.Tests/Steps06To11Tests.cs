// Steps06To11Tests.cs - tests for steps 6 to 11 with tiny MADE-UP tables.
//
// A FakeModel (FakeModel.cs) stands in for ETABS: it just hands back the small tables written
// below. All numbers are simple hand-calc examples (not from a real project).
//
// Run:  dotnet test --filter "FullyQualifiedName~Steps06To11"

using SeismicWizard.Steps;

namespace SeismicWizard.Tests;

public class Steps06To11Tests
{
    // ================================================================= made-up data
    // 2 stories, 3 m each, R = 5 (so 0.7R = 3.5). Static V design 1000 kN, drift 700 kN.
    private static Shared MakeShared(bool isIrregular = true)
    {
        Shared shared = new();
        shared.UserInputs = new UserInputs
        {
            WallCrackingStress_kPa = 1000.0,
            GroundFloorArea_m2 = 100.0,
            StructuralSystem = "Bearing wall",
        };
        shared.StoriesTopDown = new List<StoryInfo>
        {
            new StoryInfo("S2", 3.0, 6.0),
            new StoryInfo("S1", 3.0, 3.0),
            new StoryInfo("BASE", 0.0, 0.0),
        };
        shared.StoryHeight_m = EtabsTables.NewNameDictionary<double>();
        shared.StoryHeight_m["S2"] = 3.0;
        shared.StoryHeight_m["S1"] = 3.0;
        shared.StoryHeight_m["BASE"] = 0.0;
        shared.StoryElevation_m = EtabsTables.NewNameDictionary<double>();
        shared.StoryElevation_m["S2"] = 6.0;
        shared.StoryElevation_m["S1"] = 3.0;
        shared.StoryElevation_m["BASE"] = 0.0;
        shared.SeismicStories = new List<string> { "S2", "S1" };
        shared.BaseStory = "BASE";
        shared.Hn_m = 6.0;
        shared.Patterns = new Dictionary<string, string>
        {
            ["design_x"] = "EX", ["design_y"] = "EY", ["drift_x"] = "EX_DRIFT", ["drift_y"] = "",
        };
        shared.RsCases = new Dictionary<string, string> { ["x"] = "SpecX", ["y"] = "SpecY" };
        shared.ScaledCombos = new Dictionary<string, string>
        {
            ["design_x"] = "_SCALED_SPECX", ["design_y"] = "_SCALED_SPECY",
            ["drift_x"] = "_SCALED_SPECX_DRIFT", ["drift_y"] = "",
        };
        shared.EccentricitySteps = EtabsTables.NewNameDictionary<Dictionary<int, string>>();
        foreach (string pattern in new[] { "EX", "EX_DRIFT", "EY" })
        {
            shared.EccentricitySteps[pattern] = new Dictionary<int, string> { [1] = "no e", [2] = "+e", [3] = "-e" };
        }
        shared.StoryMass_ton = EtabsTables.NewNameDictionary<double>();
        shared.StoryMass_ton["S2"] = 10.0;
        shared.StoryMass_ton["S1"] = 10.0;
        shared.PeriodT_s = new Dictionary<string, double> { ["x"] = 0.5, ["y"] = 0.5 };   // T < 0.7 s -> limit 0.025
        shared.SeismicParams = new SeismicParams { R = 5.0, Ca = 0.4, I = 1.0 };
        shared.StaticV_kN = new Dictionary<string, double>
        {
            ["design_x"] = 1000.0, ["design_y"] = 1000.0, ["drift_x"] = 700.0, ["drift_y"] = 700.0,
        };
        // raw ETABS base shear per step (step 4). EX_DRIFT carries 0.7R: 700 x 3.5 = 2450 kN
        shared.EtabsBaseShear_kN = EtabsTables.NewNameDictionary<Dictionary<int, double>>();
        shared.EtabsBaseShear_kN["EX"] = new Dictionary<int, double> { [1] = 1000.0, [2] = 1000.0, [3] = 1000.0 };
        shared.EtabsBaseShear_kN["EX_DRIFT"] = new Dictionary<int, double> { [1] = 2450.0, [2] = 2450.0, [3] = 2450.0 };
        shared.EtabsBaseShear_kN["EY"] = new Dictionary<int, double> { [1] = 1000.0, [2] = 1000.0, [3] = 1000.0 };
        shared.IsIrregular = isIrregular;
        shared.DynamicRequired = true;
        return shared;
    }

    private static List<Row> BaseReactions()
    {
        return new List<Row>
        {
            TestRows.One(("Output Case", "SpecX"), ("Step Type", "Max"), ("FX", 800.0), ("FY", 50.0)),
            TestRows.One(("Output Case", "SpecY"), ("Step Type", "Max"), ("FX", 50.0), ("FY", 1000.0)),
            TestRows.One(("Output Case", "EX"), ("Step Type", "Step By Step"), ("Step Number", 1), ("FX", -1000.0)),
            TestRows.One(("Output Case", "EX_DRIFT"), ("Step Type", "Step By Step"), ("Step Number", 1), ("FX", -2450.0)),
            TestRows.One(("Output Case", "EX_DRIFT"), ("Step Type", "Step By Step"), ("Step Number", 2), ("FX", -2450.0)),
            TestRows.One(("Output Case", "EX_DRIFT"), ("Step Type", "Step By Step"), ("Step Number", 3), ("FX", -2450.0)),
            TestRows.One(("Output Case", "EY"), ("Step Type", "Step By Step"), ("Step Number", 1), ("FY", -1000.0)),
            TestRows.One(("Output Case", "_SCALED_SPECX"), ("Step Type", "Max"), ("FX", 960.0)),
            TestRows.One(("Output Case", "_SCALED_SPECY"), ("Step Type", "Max"), ("FY", 950.0)),
            TestRows.One(("Output Case", "_SCALED_SPECX_DRIFT"), ("Step Type", "Max"), ("FX", 2450.0)),
        };
    }

    private static readonly string[] ComboHeaders = { "Name", "Load Name", "SF" };

    private static List<Row> ComboDefinitions()
    {
        // "Name" only on the first row of each combination (like ETABS v23)
        return TestRows.Make(ComboHeaders,
            new object?[] { "_SCALED_SPECX", "SpecX", 1.2 },
            new object?[] { "_SCALED_SPECY", "SpecY", 0.95 },
            new object?[] { "_SCALED_SPECX_DRIFT", "SpecX", 3.0625 },   // 0.875 x 3.5
            new object?[] { "_SCALED_SPECXY", "SpecX", 1.0 },
            new object?[] { null, "SpecY", 1.0 },
            new object?[] { "U1", "DEAD", 1.4 },
            new object?[] { "U2", "DEAD", 1.2 },
            new object?[] { "", "LIVE", 0.5 },
            new object?[] { "", "EX", 1.0 },
            new object?[] { "U3", "DEAD", 0.9 },
            new object?[] { "", "EX", -1.0 },
            new object?[] { "U4", "DEAD", 1.2 },
            new object?[] { "", "EY", 1.0 },
            new object?[] { "U5", "DEAD", 0.9 },
            new object?[] { "", "EY", -1.0 });
    }

    // ================================================================= small helpers
    private static List<string> MessagesWith(StepResult result, Status status)
    {
        List<string> texts = new();
        foreach (StepMessage message in result.Messages)
        {
            if (message.Status == status)
            {
                texts.Add(message.Text);
            }
        }
        return texts;
    }

    private static bool AnyTextHas(List<string> texts, string words)
    {
        foreach (string text in texts)
        {
            if (text.Contains(words))
            {
                return true;
            }
        }
        return false;
    }

    /// <summary>Turn a result table into a list of {header: value} dictionaries (easier to read in a test).</summary>
    private static List<Dictionary<string, object?>> TableAsDicts(DetailTable table)
    {
        List<Dictionary<string, object?>> rows = new();
        foreach (List<object?> row in table.Rows)
        {
            Dictionary<string, object?> cells = new();
            for (int i = 0; i < table.Headers.Count; i++)
            {
                cells[table.Headers[i]] = row[i];
            }
            rows.Add(cells);
        }
        return rows;
    }

    private static Dictionary<string, ResultLine> LinesByLabel(StepResult result)
    {
        Dictionary<string, ResultLine> lines = new();
        foreach (ResultLine line in result.Lines)
        {
            lines[line.Label] = line;
        }
        return lines;
    }

    private static FakeModel ModelWith(params (string Table, List<Row> Rows)[] tables)
    {
        Dictionary<string, List<Row>> byName = new();
        foreach ((string table, List<Row> rows) in tables)
        {
            byName[table] = rows;
        }
        return new FakeModel(byName);
    }

    // ================================================================= step 6
    [Fact]
    public void Rs_scaling_irregular()
    {
        FakeModel model = ModelWith(("Base Reactions", BaseReactions()), ("Load Combination Definitions", ComboDefinitions()));
        Shared shared = MakeShared(isIrregular: true);
        StepResult result = new Step06RsScaling().Run(model, shared);
        Dictionary<string, RsScaling> scaling = shared.RsScaling!;
        // Design X: 800 x 1.2 / 1000 = 96 %; factor for 100 % = 1000 / 800 = 1.25
        Assert.Equal(96.0, Math.Round(scaling["design_x"].PercentOfStatic!.Value, 1));
        Assert.Equal(1.25, Math.Round(scaling["design_x"].FactorNeeded100, 4));
        Assert.False(scaling["design_x"].Includes07R);
        // Drift X: ratio = 3.0625 x 800 / 700 = 3.5 = 0.7R -> includes 0.7R
        //          3.0625 / 3.5 = 0.875 -> 800 x 0.875 / 700 = 100 %
        Assert.True(scaling["drift_x"].Includes07R);
        Assert.Equal(100.0, Math.Round(scaling["drift_x"].PercentOfStatic!.Value, 1));
        Assert.Equal(3.0625, Math.Round(scaling["drift_x"].FactorNeeded100, 4));   // 700/800 x 3.5
        Assert.Equal(Status.Warn, result.Status);
        Assert.True(AnyTextHas(MessagesWith(result, Status.Warn), "BELOW CODE MINIMUM (100% for irregular)"));
        Assert.True(AnyTextHas(MessagesWith(result, Status.Note), "_SCALED_SPECXY"));
    }

    [Fact]
    public void Rs_scaling_one_srss_combo_for_both_directions()
    {
        // _SCALED_SPECXY = 1.0 SpecX SRSS 1.1 SpecY, picked for design X and design Y.
        List<Row> rows = ComboDefinitions();
        rows[4] = TestRows.One(("Name", null), ("Load Name", "SpecY"), ("SF", 1.1));   // 2nd row of _SCALED_SPECXY
        FakeModel model = ModelWith(("Base Reactions", BaseReactions()), ("Load Combination Definitions", rows));
        Shared shared = MakeShared();
        shared.ScaledCombos!["design_x"] = "_SCALED_SPECXY";
        shared.ScaledCombos["design_y"] = "_SCALED_SPECXY";
        StepResult result = new Step06RsScaling().Run(model, shared);
        Assert.Equal(1.0, shared.RsScaling!["design_x"].FactorNow);        // factor on SpecX
        Assert.Equal(1.1, shared.RsScaling["design_y"].FactorNow);         // factor on SpecY
        Assert.Contains("SRSS", shared.RsScaling["design_x"].FactorBasis);
        Assert.False(AnyTextHas(MessagesWith(result, Status.Note), "not checked here"));
    }

    [Fact]
    public void Rs_scaling_srss_combo_without_table_is_not_estimated()
    {
        // V_combo / V_RS would be too high for an SRSS combination, so no estimate is made.
        FakeModel model = ModelWith(("Base Reactions", BaseReactions()));
        Shared shared = MakeShared();
        shared.ScaledCombos!["design_x"] = "_SCALED_SPECXY";
        shared.ScaledCombos["design_y"] = "_SCALED_SPECXY";
        new Step06RsScaling().Run(model, shared);
        Assert.Null(shared.RsScaling!["design_x"].FactorNow);
        Assert.Contains("SRSS", shared.RsScaling["design_x"].FactorBasis);
    }

    [Fact]
    public void Rs_drift_combo_without_0_7R()
    {
        List<Row> rows = ComboDefinitions();
        rows[2] = TestRows.One(("Name", "_SCALED_SPECX_DRIFT"), ("Load Name", "SpecX"), ("SF", 0.875));
        FakeModel model = ModelWith(("Base Reactions", BaseReactions()), ("Load Combination Definitions", rows));
        Shared shared = MakeShared();
        new Step06RsScaling().Run(model, shared);
        // ratio = 0.875 x 800 / 700 = 1.0, far from 0.7R = 3.5 -> no 0.7R
        Assert.False(shared.RsScaling!["drift_x"].Includes07R);
        Assert.Equal(0.875, Math.Round(shared.RsScaling["drift_x"].FactorNeeded100, 4));
    }

    [Fact]
    public void Rs_scaling_regular_90_percent_is_a_note()
    {
        FakeModel model = ModelWith(("Base Reactions", BaseReactions()), ("Load Combination Definitions", ComboDefinitions()));
        StepResult result = new Step06RsScaling().Run(model, MakeShared(isIrregular: false));
        // Design Y: 1000 x 0.95 / 1000 = 95 % -> NOTE for a regular building
        List<string> notes = MessagesWith(result, Status.Note);
        Assert.True(AnyTextHas(notes, "90% is permitted"));
        Assert.NotEqual(Status.Block, result.Status);
    }

    [Fact]
    public void Rs_scaling_without_combo_table_estimates_factor()
    {
        FakeModel model = ModelWith(("Base Reactions", BaseReactions()));
        Shared shared = MakeShared();
        StepResult result = new Step06RsScaling().Run(model, shared);
        Assert.Equal(1.2, Math.Round(shared.RsScaling!["design_x"].FactorNow!.Value, 4));   // 960 / 800
        Assert.Equal(Status.Warn, result.Status);
    }

    [Fact]
    public void Rs_scaling_names_not_case_sensitive()
    {
        Shared shared = MakeShared();
        shared.RsCases = new Dictionary<string, string> { ["x"] = "specx", ["y"] = "SPECY" };
        shared.ScaledCombos!["design_x"] = "_scaled_specx";
        FakeModel model = ModelWith(("Base Reactions", BaseReactions()), ("Load Combination Definitions", ComboDefinitions()));
        new Step06RsScaling().Run(model, shared);
        Assert.Equal(1.2, shared.RsScaling!["design_x"].FactorNow);
    }

    [Fact]
    public void Rs_missing_blocks_only_when_dynamic_required()
    {
        FakeModel model = ModelWith(("Base Reactions", new List<Row>()), ("Load Combination Definitions", ComboDefinitions()));
        Shared shared = MakeShared();
        Assert.Equal(Status.Block, new Step06RsScaling().Run(model, shared).Status);
        shared = MakeShared();
        shared.DynamicRequired = false;
        StepResult result = new Step06RsScaling().Run(model, shared);
        Assert.Equal(Status.Note, result.Status);
        Assert.True(AnyTextHas(MessagesWith(result, Status.Note), "static procedure is permitted"));
    }

    [Fact]
    public void Rs_missing_combo_message_says_what_to_do()
    {
        Shared shared = MakeShared();
        shared.ScaledCombos!["design_y"] = "";
        FakeModel model = ModelWith(("Base Reactions", BaseReactions()), ("Load Combination Definitions", ComboDefinitions()));
        StepResult result = new Step06RsScaling().Run(model, shared);
        List<string> warns = MessagesWith(result, Status.Warn);
        Assert.True(AnyTextHas(warns, "named '_SCALED_SPECY'"));
        Assert.False(AnyTextHas(warns, "drop-down"));
    }

    // ================================================================= step 7
    private static List<Row> DriftRows(double exDriftS2, string storyS2 = "S2")
    {
        List<Row> rows = new();
        foreach (int step in new[] { 1, 2, 3 })
        {
            rows.Add(TestRows.One(("Story", storyS2), ("Output Case", "EX_DRIFT"), ("Step Number", step),
                ("Direction", "X"), ("Drift", exDriftS2)));
            rows.Add(TestRows.One(("Story", "S1"), ("Output Case", "EX_DRIFT"), ("Step Number", step),
                ("Direction", "X"), ("Drift", 0.010)));
            // EY design pattern (no drift pattern in Y): V_ETABS = V_static = 1000 kN
            // -> dM/h = 0.002 x 3.5 x 1000 / 1000 = 0.007
            foreach (string story in new[] { "S2", "S1" })
            {
                rows.Add(TestRows.One(("Story", story), ("Output Case", "EY"), ("Step Number", step),
                    ("Direction", "Y"), ("Drift", 0.002)));
            }
        }
        rows.Add(TestRows.One(("Story", "S2"), ("Output Case", "_SCALED_SPECX_DRIFT"), ("Step Type", "Max"),
            ("Direction", "X"), ("Drift", 0.020)));
        rows.Add(TestRows.One(("Story", "S2"), ("Output Case", "_SCALED_SPECY"), ("Step Type", "Max"),
            ("Direction", "Y"), ("Drift", 0.004)));     // dM = 3.5 x 0.004 = 0.014
        return rows;
    }

    private static Shared SharedAfterStep6()
    {
        Shared shared = MakeShared();
        FakeModel model = ModelWith(("Base Reactions", BaseReactions()), ("Load Combination Definitions", ComboDefinitions()));
        new Step06RsScaling().Run(model, shared);
        return shared;
    }

    [Fact]
    public void Drift_passes()
    {
        Shared shared = SharedAfterStep6();
        FakeModel model = ModelWith(("Story Drifts", DriftRows(0.020)));
        StepResult result = new Step07Drift().Run(model, shared);
        Assert.NotEqual(Status.Block, result.Status);
        // EX_DRIFT carries 0.7R: scale = 3.5 x 700 / 2450 = 1.0 -> 0.020 / 0.025 = 0.8
        Assert.Equal(0.8, Math.Round(shared.DriftMaxDcr!.Value, 3));
    }

    [Fact]
    public void Drift_fails_blocks_with_story_list()
    {
        Shared shared = SharedAfterStep6();
        StepResult result = new Step07Drift().Run(ModelWith(("Story Drifts", DriftRows(0.030))), shared);
        Assert.Equal(Status.Block, result.Status);
        Assert.Equal(1.2, Math.Round(shared.DriftMaxDcr!.Value, 3));       // 0.030 / 0.025
        Assert.True(AnyTextHas(MessagesWith(result, Status.Block), "S2"));
    }

    [Fact]
    public void Static_drift_exact_scaling_from_base_shear()
    {
        // ETABS case NOT scaled by 0.7R and its V differs from the hand value:
        // V_ETABS = 1400 kN, V_static = 700 kN -> scale = 3.5 x 700 / 1400 = 1.75
        Shared shared = SharedAfterStep6();
        shared.EtabsBaseShear_kN!["EX_DRIFT"] = new Dictionary<int, double> { [1] = 1400.0, [2] = 1400.0, [3] = 1400.0 };
        StepResult result = new Step07Drift().Run(ModelWith(("Story Drifts", DriftRows(0.010))), shared);
        List<Dictionary<string, object?>> staticX = TableAsDicts(result.Tables[0]);
        Assert.Equal(1.75, staticX[0]["Scale to ΔM/h"]);
        Assert.Equal(0.0175, staticX[0]["ΔM / h"]);                         // 0.010 x 1.75
        Assert.Equal(0.7, LinesByLabel(result)["Static drift X: max DCR"].Value);   // 0.0175 / 0.025
    }

    [Fact]
    public void Static_drift_reads_base_reactions_when_step_4_value_missing()
    {
        Shared shared = SharedAfterStep6();
        shared.EtabsBaseShear_kN = null;
        FakeModel model = ModelWith(("Story Drifts", DriftRows(0.020)), ("Base Reactions", BaseReactions()));
        new Step07Drift().Run(model, shared);
        Assert.Equal(0.8, Math.Round(shared.DriftMaxDcr!.Value, 3));        // 2450 kN read from the table
    }

    [Fact]
    public void Rs_drift_uses_step_6_decision_and_dcr_at_100_percent()
    {
        Shared shared = SharedAfterStep6();
        StepResult result = new Step07Drift().Run(ModelWith(("Story Drifts", DriftRows(0.010))), shared);
        List<Dictionary<string, object?>> rsX = TableAsDicts(result.Tables[1]);
        // includes 0.7R (step 6) -> dM/h = 0.020, DCR = 0.8; factor needed = factor now -> 0.8
        Assert.Equal(0.8, rsX[0]["DCR"]);
        Assert.Equal(0.8, rsX[0]["DCR at 100% scaling"]);
        List<Dictionary<string, object?>> rsY = TableAsDicts(result.Tables[3]);
        // design combo used in Y: 3.5 x 0.004 = 0.014 -> DCR 0.56; factor 0.95, needed 1.0
        // -> DCR at 100 % = 0.56 x 1.0 / 0.95 = 0.589
        Assert.Equal(0.56, rsY[0]["DCR"]);
        Assert.Equal(0.589, rsY[0]["DCR at 100% scaling"]);
    }

    [Fact]
    public void Drift_story_names_not_case_sensitive()
    {
        Shared shared = SharedAfterStep6();
        new Step07Drift().Run(ModelWith(("Story Drifts", DriftRows(0.020, storyS2: "s2"))), shared);
        Assert.Equal(0.8, Math.Round(shared.DriftMaxDcr!.Value, 3));
    }

    [Fact]
    public void Drift_missing_table_raises_table_missing()
    {
        Assert.Throws<TableMissingException>(() => new Step07Drift().Run(new FakeModel(), SharedAfterStep6()));
    }

    [Fact]
    public void Drift_is_checked_over_the_drift_pattern_own_story_range()
    {
        // EX_DRIFT is defined from the base to S1 only (a lower roof), the design range goes to S2.
        Shared shared = SharedAfterStep6();
        shared.PatternStoryRange = EtabsTables.NewNameDictionary<StoryRange>();
        shared.PatternStoryRange["EX_DRIFT"] = new StoryRange("S1", "BASE", new List<string> { "S1" }, 3.0);
        // S2 drift 0.030 would fail (DCR 1.2), but S2 is not in the drift pattern's range.
        StepResult result = new Step07Drift().Run(ModelWith(("Story Drifts", DriftRows(0.030))), shared);
        Assert.NotEqual(Status.Block, result.Status);
        Assert.True(AnyTextHas(MessagesWith(result, Status.Note), "checked over the stories of 'EX_DRIFT'"));
        List<Dictionary<string, object?>> staticX = TableAsDicts(result.Tables[0]);
        foreach (Dictionary<string, object?> row in staticX)
        {
            Assert.Equal("S1", row["Story"]);
        }
    }

    // ================================================================= step 8
    private static List<Row> StoryForces(double V_s1, params int[] stepNumbers)
    {
        if (stepNumbers.Length == 0)
        {
            stepNumbers = new[] { 1 };
        }
        List<Row> rows = new()
        {
            TestRows.One(("Story", "S2"), ("Output Case", "DEAD"), ("Location", "Bottom"), ("P", -1000.0)),
            TestRows.One(("Story", "S1"), ("Output Case", "DEAD"), ("Location", "Bottom"), ("P", -2000.0)),
        };
        foreach (int step in stepNumbers)
        {
            rows.Add(TestRows.One(("Story", "S2"), ("Output Case", "EX"), ("Step Number", step),
                ("Location", "Bottom"), ("P", 0.0), ("VX", -500.0)));
            rows.Add(TestRows.One(("Story", "S1"), ("Output Case", "EX"), ("Step Number", step),
                ("Location", "Bottom"), ("P", 0.0), ("VX", V_s1)));
        }
        return rows;
    }

    private static Dictionary<string, List<Row>> PdeltaTables(string method, double driftS2, double V_s1)
    {
        return new Dictionary<string, List<Row>>
        {
            ["P-Delta Option Definition"] = new List<Row>
            {
                TestRows.One(("Load Pattern", "DEAD"), ("ScaleFactor", 1.2), ("Automation Method", method)),
            },
            ["Story Forces"] = StoryForces(V_s1),
            ["Story Drifts"] = new List<Row>
            {
                TestRows.One(("Story", "S2"), ("Output Case", "EX"), ("Step Number", 1), ("Direction", "X"), ("Drift", driftS2)),
                TestRows.One(("Story", "S1"), ("Output Case", "EX"), ("Step Number", 1), ("Direction", "X"), ("Drift", 0.01)),
            },
        };
    }

    [Fact]
    public void Pdelta_theta_and_bad_cut_uses_mass()
    {
        Dictionary<string, List<Row>> tables = PdeltaTables("Iterative Based on Loads", 0.01, -400.0);  // shear drops at S1
        Shared shared = MakeShared();
        StepResult result = new Step08Pdelta().Run(new FakeModel(tables), shared);
        List<Dictionary<string, object?>> xRows = TableAsDicts(result.Tables[0]);
        // S2: theta = 1000 x (0.01 x 3) / (500 x 3) = 0.02  (P unfactored, x 1.0)
        Assert.Equal(0.02, xRows[0]["theta"]);
        // S1: bad cut -> P = (10 + 10) t x 9.80665 = 196.1 kN; theta = 196.1 x 0.03 / (400 x 3)
        Assert.Equal("UNRELIABLE", xRows[1]["Section cut"]);
        Assert.Equal(196.1, xRows[1]["P (kN)"]);
        Assert.Equal(0.0049, xRows[1]["theta"]);
        Assert.Equal(Status.Warn, result.Status);
    }

    [Fact]
    public void Pdelta_fails_when_theta_high_and_pdelta_off()
    {
        Dictionary<string, List<Row>> tables = PdeltaTables("None", 0.06, -1000.0);
        StepResult result = new Step08Pdelta().Run(new FakeModel(tables), MakeShared());
        // S2: theta = 1000 x 0.06 / 500 = 0.12 > 0.10, P-delta off -> FAIL (lead D2)
        Assert.Equal(Status.Fail, result.Status);
    }

    [Fact]
    public void Pdelta_warns_when_theta_high_and_status_unknown()
    {
        Dictionary<string, List<Row>> tables = PdeltaTables("None", 0.06, -1000.0);
        tables.Remove("P-Delta Option Definition");
        Shared shared = MakeShared();
        shared.StoryMass_ton = EtabsTables.NewNameDictionary<double>();
        shared.StoryMass_ton["S2"] = 1000.0 / Settings.GravityG;
        shared.StoryMass_ton["S1"] = 0.0;
        StepResult result = new Step08Pdelta().Run(new FakeModel(tables), shared);
        // P from mass at S2 = 1000 kN -> theta = 0.12; P-delta status unknown -> WARN
        Assert.Equal(Status.Warn, result.Status);
        Assert.True(AnyTextHas(MessagesWith(result, Status.Warn), "export 'P-Delta Option Definition'"));
    }

    // ================================================================= step 9
    private static Dictionary<string, List<Row>> RedundancyTables(double V2Step2 = 300.0)
    {
        return new Dictionary<string, List<Row>>
        {
            ["Pier Forces"] = new List<Row>
            {
                TestRows.One(("Story", "S1"), ("Pier", "P1"), ("Output Case", "EX"), ("Step Number", 1), ("V2", 300.0)),
                TestRows.One(("Story", "S1"), ("Pier", "P1"), ("Output Case", "EX"), ("Step Number", 2), ("V2", V2Step2)),
            },
            ["Pier Section Properties"] = new List<Row>
            {
                TestRows.One(("Story", "s1"), ("Pier", "p1"), ("Width Bot", 3.05), ("Thick Bot", 0.2)),
            },
            ["Story Forces"] = StoryForces(-1000.0, 1, 2),
        };
    }

    [Fact]
    public void Redundancy_note_when_pier_tables_missing()
    {
        StepResult result = new Step09Redundancy().Run(new FakeModel(), MakeShared());
        Assert.Equal(Status.Note, result.Status);
        Assert.Contains("Pier Forces", result.Messages[0].Text);
    }

    [Fact]
    public void Redundancy_rho_from_piers()
    {
        Shared shared = MakeShared();
        new Step09Redundancy().Run(new FakeModel(RedundancyTables()), shared);
        // r = 300/1000 x 3.05/3.05 = 0.30;  rho = 2 - 6.1 / (0.30 x 10) = -0.033 -> 1.0
        Assert.Equal(1.0, shared.RedundancyRho!["x"]);
    }

    [Fact]
    public void Redundancy_uses_worst_eccentricity_step_and_rho_above_1_is_a_note()
    {
        Shared shared = MakeShared();
        StepResult result = new Step09Redundancy().Run(new FakeModel(RedundancyTables(V2Step2: 800.0)), shared);
        // step 2 (+e): r = 800/1000 = 0.8;  rho = 2 - 6.1 / (0.8 x 10) = 1.2375
        Assert.Equal(1.2375, Math.Round(shared.RedundancyRho!["x"], 4));
        Assert.Equal(Status.Note, result.Status);
        Assert.Equal("+e", TableAsDicts(result.Tables[0])[0]["Step"]);
    }

    [Fact]
    public void Redundancy_smrf_above_1_25_fails()
    {
        Shared shared = MakeShared();
        shared.UserInputs.StructuralSystem = "SMRF";
        // r = 1000/1000 = 1.0 -> rho = 2 - 6.1 / 10 = 1.39 > 1.25
        StepResult result = new Step09Redundancy().Run(new FakeModel(RedundancyTables(V2Step2: 1000.0)), shared);
        Assert.Equal(Status.Fail, result.Status);
    }

    [Fact]
    public void Stale_rho_is_removed_when_step_9_runs_again()
    {
        Shared shared = MakeShared();
        Session session = WizardRunner.NewSession(new FakeModel(RedundancyTables(V2Step2: 800.0)), shared.UserInputs);
        session.Shared = shared;
        WizardRunner.RunStep(session, 9);
        Assert.True(session.Shared.RedundancyRho!.ContainsKey("x"));
        // Session.Model cannot be changed, so a second session on the new model takes over the same Shared.
        Session second = WizardRunner.NewSession(
            ModelWith(("Load Combination Definitions", ComboDefinitions())), shared.UserInputs);
        second.Shared = session.Shared;
        WizardRunner.RunStep(second, 9);                   // pier tables gone now
        Assert.True(second.Shared.RedundancyRho == null || !second.Shared.RedundancyRho.ContainsKey("x"));
        StepResult result = WizardRunner.RunStep(second, 11);
        Assert.True(AnyTextHas(MessagesWith(result, Status.Note), "rho X not computed"));
    }

    // ================================================================= step 10
    [Fact]
    public void Wall_cracking_table()
    {
        Dictionary<string, List<Row>> tables = new()
        {
            ["Load Combination Definitions"] = ComboDefinitions(),
            ["Pier Forces"] = new List<Row>
            {
                // A = 2 x 0.2 = 0.4 m2, S = 0.2 x 2^2 / 6 = 0.1333 m3
                // sigma = -200/0.4 + 200/0.1333 = -500 + 1500 = 1000 -> not > 1000 -> NO
                TestRows.One(("Story", "S1"), ("Pier", "P1"), ("Output Case", "U2"), ("P", -200.0), ("M3", 200.0)),
                // sigma = -200/0.4 + 300/0.1333 = -500 + 2250 = 1750 -> YES
                TestRows.One(("Story", "S2"), ("Pier", "P1"), ("Output Case", "U3"), ("P", -200.0), ("M3", -300.0)),
            },
            ["Pier Section Properties"] = new List<Row>
            {
                TestRows.One(("Story", "S1"), ("Pier", "P1"), ("Width Bot", 2.0), ("Thick Bot", 0.2)),
                TestRows.One(("Story", "s2"), ("Pier", "p1"), ("Width Bot", 2.0), ("Thick Bot", 0.2)),
            },
        };
        Shared shared = MakeShared();
        FakeModel model = new(tables);
        StepResult result = new Step10WallCracking().Run(model, shared);
        Assert.Equal(new List<(string Pier, string Story)> { ("P1", "S2") }, shared.CrackedPiers);   // (pier, story)
        Assert.Contains("U2", model.ShownCombos);
        Assert.DoesNotContain("_SCALED_SPECX", model.ShownCombos);
        Assert.True(AnyTextHas(MessagesWith(result, Status.Note), "RECTANGULAR"));
    }

    [Fact]
    public void Wall_cracking_note_when_tables_missing()
    {
        Shared shared = MakeShared();
        StepResult result = new Step10WallCracking().Run(new FakeModel(), shared);
        Assert.Equal(Status.Note, result.Status);
        Assert.Null(shared.CrackedPiers);
    }

    // ================================================================= step 11
    [Fact]
    public void Load_combinations_checklist()
    {
        FakeModel model = ModelWith(("Load Combination Definitions", ComboDefinitions()));
        Shared shared = MakeShared();
        StepResult result = new Step11LoadCombinations().Run(model, shared);
        Dictionary<string, ResultLine> lines = LinesByLabel(result);
        Assert.Equal(Status.Pass, lines["1.2D + 1.0E + f1 L"].Status);
        Assert.Equal(Status.Pass, lines["0.9D +/- 1.0E"].Status);
        List<string> combos = shared.SeismicStrengthCombos!.OrderBy(name => name).ToList();
        Assert.Equal(new List<string> { "U2", "U3", "U4", "U5" }, combos);
        Assert.NotEqual(Status.Block, result.Status);
    }

    [Fact]
    public void Asd_combination_is_not_taken_as_strength_combination()
    {
        List<Row> rows = TestRows.Make(ComboHeaders,
            new object?[] { "U2", "DEAD", 1.2 },
            new object?[] { "", "LIVE", 0.5 },
            new object?[] { "", "EX", 1.0 },
            // ASD: D + E/1.4 (dead factor 1.0 is inside the 0.9D range, E = 0.714 is not 1.0)
            new object?[] { "S1", "DEAD", 1.0 },
            new object?[] { "", "EX", 0.714 });
        StepResult result = new Step11LoadCombinations().Run(ModelWith(("Load Combination Definitions", rows)), MakeShared());
        Dictionary<string, ResultLine> lines = LinesByLabel(result);
        Assert.Equal(Status.Warn, lines["0.9D +/- 1.0E"].Status);
        Assert.Equal("S1", lines["ASD combinations with E/1.4 (foundations, NSCP 203.4)"].Value);
    }

    [Fact]
    public void Load_combinations_fail_when_no_seismic_combo()
    {
        List<Row> rows = TestRows.Make(ComboHeaders, new object?[] { "U1", "DEAD", 1.4 });
        StepResult result = new Step11LoadCombinations().Run(ModelWith(("Load Combination Definitions", rows)), MakeShared());
        Assert.Equal(Status.Fail, result.Status);
    }

    [Fact]
    public void Load_combinations_note_when_table_missing()
    {
        StepResult result = new Step11LoadCombinations().Run(new FakeModel(), MakeShared());
        Assert.Equal(Status.Note, result.Status);
    }
}
