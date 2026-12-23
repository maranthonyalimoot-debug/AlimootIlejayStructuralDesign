// Steps00To05Tests.cs - tests for steps 0 to 5, using a tiny MADE-UP 3-story building.
//
// No ETABS needed: FakeModel pretends to be ETABS and gives back small tables typed here.
// The steps are run through WizardRunner (so Needs / Writes work as in the program).
//
// The made-up building (TestBuilding below)
//     Stories (top first): R, 3F, 2F, GF, each 3 m high, then the ETABS "Base" at 0 m.
//     Seismic range: R down to GF (GF excluded), so the seismic stories are R, 3F, 2F and hn = 9 m.
//     Masses R 100, 3F 120, 2F 120 ton -> W = 340 ton x 9.80665 = 3334.261 kN.
//     Zone 4, Z 0.4, soil SD, source type B at 10 km -> Na = Nv = 1.0, Ca = 0.44, Cv = 0.64.
//     I = 1.0, R = 8.5, Ct = 0.02 (ft units), eccentricity 0.05.
//     Modal T: X 0.50 s, Y 0.45 s.
//     Hand calc design X: Ta = 0.048755 x 9^0.75 = 0.2533 s, T = 1.3 Ta = 0.3293 s.
//         208-8 = 0.64 x 1.0 x 3334.26 / (8.5 x 0.3293) = 762 kN > 208-9 = 2.5 x 0.44 x 3334.26 / 8.5
//         = 431.49 kN, so V = 431.49 kN (Eq. 208-9 governs).
//
// Run:  dotnet test --filter "FullyQualifiedName~Steps00To05"

using System.Reflection;
using SeismicWizard.Steps;

namespace SeismicWizard.Tests;

/// <summary>The made-up building's tables, and small helpers to run the steps.</summary>
public static class TestBuilding
{
    public const double G = Settings.GravityG;
    public const double W_kN = 340.0 * G;                              // 3334.261 kN
    public const double V208_9_kN = 2.5 * 0.44 * 1.0 * W_kN / 8.5;     // 431.49 kN
    public const string AutoSeismic = "Load Pattern Definitions - Auto Seismic - UBC 97";

    public static List<IStep> AllSteps()
    {
        return new List<IStep>
        {
            new Step00Preflight(), new Step01MassSource(), new Step02Modal(), new Step03SeismicParameters(),
            new Step04BaseShear(), new Step05Irregularity(),
        };
    }

    // ------------------------------------------------------------------------ made-up tables
    private static readonly string[] AutoSeismicHeaders =
    {
        "Name", "X Dir?", "X Dir Plus Ecc?", "X Dir Minus Ecc?", "Y Dir?", "Y Dir Plus Ecc?", "Y Dir Minus Ecc?",
        "Ecc Ratio", "Top Story", "Bottom Story", "Period Type", "Ct", "Soil Type", "Z", "Ca", "Cv", "Source Type",
        "Source Distance", "Na", "Nv", "I", "R", "Period Used", "Weight Used", "Base Shear",
    };

    private static object?[] AutoSeismicRow(string name, string[] flags, double Na, double Nv)
    {
        List<object?> values = new() { name };
        values.AddRange(flags);
        values.AddRange(new object?[]
        {
            0.05, "R", "GF", "Program Calculated", 0.02, "SD", 0.4, 0.44, 0.64, "B", 10, Na, Nv, 1.0, 8.5, 0.329,
            W_kN, V208_9_kN,
        });
        return values.ToArray();
    }

    public static List<Row> AutoSeismicTable(string xName = "EX", string yName = "EY")
    {
        string yes = "Yes";
        string no = "No";
        return TestRows.Make(AutoSeismicHeaders,
            AutoSeismicRow(xName, new[] { yes, yes, yes, no, no, no }, 1, 1),
            AutoSeismicRow(xName + "(1/3)", new[] { yes, no, no, no, no, no }, 1.0, 1.0),
            AutoSeismicRow(xName + "(2/3)", new[] { no, yes, no, no, no, no }, 1.0, 1.0),
            AutoSeismicRow(xName + "(3/3)", new[] { no, no, yes, no, no, no }, 1.0, 1.0),
            AutoSeismicRow(yName, new[] { no, no, no, yes, yes, yes }, 1, 1),
            AutoSeismicRow(yName + "(1/3)", new[] { no, no, no, yes, no, no }, 1.0, 1.0),
            AutoSeismicRow(yName + "(2/3)", new[] { no, no, no, no, yes, no }, 1.0, 1.0),
            AutoSeismicRow(yName + "(3/3)", new[] { no, no, no, no, no, yes }, 1.0, 1.0));
    }

    /// <summary>Rows for 3 eccentricity steps; valuesPerStory = {story: values} (same for each step).</summary>
    public static List<Row> PerStepRows(string[] headers, string caseName, string direction,
        List<(string Story, object?[] Values)> valuesPerStory)
    {
        List<object?[]> data = new();
        foreach (int stepNumber in new[] { 1, 2, 3 })
        {
            foreach ((string story, object?[] values) in valuesPerStory)
            {
                List<object?> row = new() { story, caseName, stepNumber, direction };
                row.AddRange(values);
                data.Add(row.ToArray());
            }
        }
        return TestRows.Make(headers, data.ToArray());
    }

    /// <summary>All tables of the made-up building. Each test changes what it needs (a new copy each call).</summary>
    public static Dictionary<string, List<Row>> MakeTables()
    {
        Dictionary<string, List<Row>> tables = new();
        tables["Story Definitions"] = TestRows.Make(new[] { "Tower", "Name", "Height" },
            new object?[] { "T1", "R", 3 }, new object?[] { "T1", "3F", 3 },
            new object?[] { "T1", "2F", 3 }, new object?[] { "T1", "GF", 3 });
        tables[AutoSeismic] = AutoSeismicTable();
        tables["Base Reactions"] = TestRows.Make(
            new[] { "Output Case", "Case Type", "Step Type", "Step Number", "FX", "FY" },
            new object?[] { "EX", "LinStatic", "Step By Step", 1, -V208_9_kN, 0.0 },
            new object?[] { "EX", "LinStatic", "Step By Step", 2, -V208_9_kN, 0.0 },
            new object?[] { "EX", "LinStatic", "Step By Step", 3, -V208_9_kN, 0.0 },
            new object?[] { "EY", "LinStatic", "Step By Step", 1, 0.0, -V208_9_kN },
            new object?[] { "SpecX", "LinRespSpec", "Max", null, 350.0, 50.0 },
            new object?[] { "SpecY", "LinRespSpec", "Max", null, 50.0, 340.0 });
        tables["Mass Source Definition"] = TestRows.Make(
            new[] { "Name", "Is Default", "Source Self Mass?", "Source Added Mass?", "Source Load Patterns?",
                    "Load Pattern", "Multiplier" },
            new object?[] { "MS1", "Yes", "No", "No", "Yes", "DEAD", 1.0 },
            new object?[] { "MS1", null, null, null, null, "LIVE", 0.25 });
        tables["Mass Summary by Story"] = TestRows.Make(new[] { "Story", "UX", "UY" },
            new object?[] { "R", 100, 100 }, new object?[] { "3F", 120, 120 },
            new object?[] { "2F", 120, 120 }, new object?[] { "GF", 200, 200 });
        tables["Modal Participating Mass Ratios"] = TestRows.Make(
            new[] { "Case", "Mode", "Period", "UX", "UY", "SumUX", "SumUY", "RZ" },
            new object?[] { "Modal", 1, 0.50, 0.80, 0.00, 0.80, 0.00, 0.01 },
            new object?[] { "Modal", 2, 0.45, 0.00, 0.80, 0.80, 0.80, 0.02 },
            new object?[] { "Modal", 3, 0.30, 0.15, 0.15, 0.95, 0.95, 0.70 });
        AddIrregularityTables(tables);
        return tables;
    }

    private static void AddIrregularityTables(Dictionary<string, List<Row>> tables)
    {
        string[] driftHeaders = { "Story", "Output Case", "Step Number", "Direction", "Max Drift", "Avg Drift", "Ratio" };
        List<Row> driftRows = PerStepRows(driftHeaders, "EX", "X", new()
        {
            ("R", new object?[] { 1.1, 1.0, 1.1 }), ("3F", new object?[] { 1.1, 1.0, 1.1 }), ("2F", new object?[] { 1.1, 1.0, 1.1 }),
        });
        driftRows.AddRange(PerStepRows(driftHeaders, "EY", "Y", new()
        {
            ("R", new object?[] { 1.3, 1.0, 1.3 }), ("3F", new object?[] { 1.1, 1.0, 1.1 }), ("2F", new object?[] { 1.1, 1.0, 1.1 }),
        }));
        tables["Story Max Over Avg Drifts"] = driftRows;

        string[] displacementHeaders = { "Story", "Output Case", "Step Number", "Direction", "Maximum", "Average" };
        List<Row> displacementRows = PerStepRows(displacementHeaders, "EX", "X", new()
        {
            ("R", new object?[] { 0.011, 0.010 }), ("3F", new object?[] { 0.007, 0.007 }), ("2F", new object?[] { 0.003, 0.003 }),
        });
        displacementRows.AddRange(PerStepRows(displacementHeaders, "EY", "Y", new()
        {
            ("R", new object?[] { 0.013, 0.010 }), ("3F", new object?[] { 0.007, 0.007 }), ("2F", new object?[] { 0.003, 0.003 }),
        }));
        tables["Story Max Over Avg Displacements"] = displacementRows;

        tables["Story Stiffness"] = TestRows.Make(
            new[] { "Story", "Output Case", "Step Number", "Stiff X", "Stiff Y" },
            new object?[] { "R", "EX", 1, 1000, 0 }, new object?[] { "3F", "EX", 1, 2000, 0 },
            new object?[] { "2F", "EX", 1, 3000, 0 },
            new object?[] { "R", "EY", 1, 0, 1000 }, new object?[] { "3F", "EY", 1, 0, 2000 },
            new object?[] { "2F", "EY", 1, 0, 3000 });
        tables["Story Drifts"] = TestRows.Make(
            new[] { "Story", "Output Case", "Step Number", "Direction", "Drift" },
            new object?[] { "R", "EX", 1, "X", 0.003 }, new object?[] { "3F", "EX", 1, "X", 0.002 },
            new object?[] { "2F", "EX", 1, "X", 0.001 },
            new object?[] { "R", "EY", 1, "Y", 0.003 }, new object?[] { "3F", "EY", 1, "Y", 0.002 },
            new object?[] { "2F", "EY", 1, "Y", 0.001 });
        tables["Story Forces"] = TestRows.Make(
            new[] { "Story", "Output Case", "Step Number", "Location", "P", "VX", "VY" },
            new object?[] { "R", "EX", 1, "Bottom", 0, -200, 0 }, new object?[] { "3F", "EX", 1, "Bottom", 0, -350, 0 },
            new object?[] { "2F", "EX", 1, "Bottom", 0, -431.5, 0 },
            new object?[] { "R", "EY", 1, "Bottom", 0, 0, -200 }, new object?[] { "3F", "EY", 1, "Bottom", 0, 0, -350 },
            new object?[] { "2F", "EY", 1, "Bottom", 0, 0, -431.5 });
    }

    public static void SetEccentricity(Dictionary<string, List<Row>> tables, double eccRatio)
    {
        foreach (Row row in tables[AutoSeismic])
        {
            row["Ecc Ratio"] = TestRows.Cell(eccRatio);
        }
    }

    /// <summary>Run the first `howMany` steps through WizardRunner. Returns (Shared, list of results).</summary>
    public static (Shared Shared, List<StepResult> Results) RunSteps(FakeModel model, int howMany = 6)
    {
        Session session = WizardRunner.NewSession(model, new UserInputs(), AllSteps().Take(howMany).ToList());
        List<StepResult> results = new();
        for (int index = 0; index < howMany; index++)
        {
            results.Add(WizardRunner.RunStep(session, index));
        }
        return (session.Shared, results);
    }

    public static List<string> MessageTexts(StepResult result, Status status)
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

    public static bool PassOrNote(StepResult result) => result.Status == Status.Pass || result.Status == Status.Note;
}

public class Steps00To05Tests
{
    private const double G = TestBuilding.G;
    private const double W_kN = TestBuilding.W_kN;
    private const double V208_9_kN = TestBuilding.V208_9_kN;
    private const string AutoSeismic = TestBuilding.AutoSeismic;

    // ------------------------------------------------------------------------ step 0
    [Fact]
    public void Preflight_finds_stories_patterns_and_range()
    {
        FakeModel model = new(TestBuilding.MakeTables(), combos: new List<string> { "_SCALED_SPECX", "_scaled_specy" });
        (Shared shared, List<StepResult> results) = TestBuilding.RunSteps(model, 1);
        Assert.True(TestBuilding.PassOrNote(results[0]));
        Assert.Equal(new List<string> { "R", "3F", "2F" }, shared.SeismicStories);    // GF (bottom story) not included
        Assert.Equal("GF", shared.BaseStory);
        Assert.Equal(9.0, shared.Hn_m);                                               // 12 m - 3 m
        Assert.Equal(12.0, shared.StoriesTopDown![0].Elevation_m);
        Assert.Equal(new StoryInfo("Base", 0.0, 0.0), shared.StoriesTopDown[^1]);
        Assert.Equal(3.0, shared.StoryHeight_m!["GF"]);
        Assert.Equal(new Dictionary<string, double> { ["R"] = 12.0, ["3F"] = 9.0, ["2F"] = 6.0, ["GF"] = 3.0, ["Base"] = 0.0 },
                     shared.StoryElevation_m);
        Assert.Equal(new Dictionary<string, string> { ["design_x"] = "EX", ["design_y"] = "EY", ["drift_x"] = "", ["drift_y"] = "" },
                     shared.Patterns);
        Assert.Equal(new Dictionary<int, string> { [1] = "no e", [2] = "+e", [3] = "-e" }, shared.EccentricitySteps!["EX"]);
        Assert.Equal(3, shared.AutoSeismic!["EX"].Variants.Count);
        Assert.Equal(new Dictionary<string, string> { ["x"] = "SpecX", ["y"] = "SpecY" }, shared.RsCases);
        Assert.Equal("_scaled_specy", shared.ScaledCombos!["design_y"]);              // found without caring about case
        Assert.Equal(new List<string> { "_SCALED_SPECX", "_scaled_specy" }, model.ShownCombos);
    }

    [Fact]
    public void Preflight_bottom_story_base_uses_all_stories()
    {
        Dictionary<string, List<Row>> tables = TestBuilding.MakeTables();
        foreach (Row row in tables[AutoSeismic])
        {
            row["Bottom Story"] = "Base";                 // ETABS default, not in Story Definitions
        }
        (Shared shared, List<StepResult> results) = TestBuilding.RunSteps(new FakeModel(tables), 1);
        Assert.True(TestBuilding.PassOrNote(results[0]));
        Assert.Equal(new List<string> { "R", "3F", "2F", "GF" }, shared.SeismicStories);
        Assert.Equal("Base", shared.BaseStory);
        Assert.Equal(12.0, shared.Hn_m);
    }

    [Fact]
    public void Preflight_auto_detects_other_pattern_names()
    {
        Dictionary<string, List<Row>> tables = TestBuilding.MakeTables();
        List<Row> autoSeismic = TestBuilding.AutoSeismicTable("EQX", "EQY");
        autoSeismic.AddRange(TestBuilding.AutoSeismicTable("EQX_DRIFT", "EQY_DRIFT"));
        tables[AutoSeismic] = autoSeismic;
        (Shared shared, List<StepResult> results) = TestBuilding.RunSteps(new FakeModel(tables), 1);
        Assert.Equal(new Dictionary<string, string>
                     {
                         ["design_x"] = "EQX", ["design_y"] = "EQY", ["drift_x"] = "EQX_DRIFT", ["drift_y"] = "EQY_DRIFT",
                     },
                     shared.Patterns);
        Assert.NotEqual(Status.Block, results[0].Status);
    }

    [Fact]
    public void Preflight_uses_load_type_not_the_name()
    {
        // Drift patterns named without the word DRIFT: the ETABS load type "Seismic (Drift)" decides.
        Dictionary<string, List<Row>> tables = TestBuilding.MakeTables();
        List<Row> autoSeismic = TestBuilding.AutoSeismicTable("QX", "QY");
        autoSeismic.AddRange(TestBuilding.AutoSeismicTable("QX_D", "QY_D"));
        tables[AutoSeismic] = autoSeismic;
        tables["Load Pattern Definitions"] = TestRows.Make(new[] { "Name", "Type" },
            new object?[] { "QX", "Seismic" }, new object?[] { "QY", "Seismic" },
            new object?[] { "QX_D", "Seismic (Drift)" }, new object?[] { "QY_D", "Seismic (Drift)" });
        (Shared shared, List<StepResult> _) = TestBuilding.RunSteps(new FakeModel(tables), 1);
        Assert.Equal(new Dictionary<string, string>
                     {
                         ["design_x"] = "QX", ["design_y"] = "QY", ["drift_x"] = "QX_D", ["drift_y"] = "QY_D",
                     },
                     shared.Patterns);
    }

    [Fact]
    public void Preflight_guesses_scaled_combos_from_the_name()
    {
        // _SCALED_SPECXY is one SRSS combination of SpecX and SpecY (with the scale factors in it):
        // it is the guess for both design X and design Y.
        List<string> combos = new() { "_SCALED_SPECXY", "_SCALED_SPECX_DRIFT", "_SCALED_SPECY_DRIFT" };
        (Shared shared, List<StepResult> _) = TestBuilding.RunSteps(new FakeModel(TestBuilding.MakeTables(), combos: combos), 1);
        Assert.Equal(new Dictionary<string, string>
                     {
                         ["design_x"] = "_SCALED_SPECXY", ["design_y"] = "_SCALED_SPECXY",
                         ["drift_x"] = "_SCALED_SPECX_DRIFT", ["drift_y"] = "_SCALED_SPECY_DRIFT",
                     },
                     shared.ScaledCombos);
        Assert.Equal(combos, shared.LoadOptions!["combos"]);
    }

    [Fact]
    public void Preflight_uses_what_you_chose()
    {
        // "Choose loads..." picks win over the wizard's guesses; "(none)" means "not used".
        List<string> combos = new() { "MY_DESIGN_COMBO", "_SCALED_SPECX_DRIFT" };
        FakeModel model = new(TestBuilding.MakeTables(), combos: combos);
        UserInputs userInputs = new();
        userInputs.LoadSelection = new Dictionary<string, string>
        {
            ["combo_design_x"] = "my_design_combo",      // case does not matter
            ["combo_drift_x"] = "(none)",
        };
        Session session = WizardRunner.NewSession(model, userInputs, new List<IStep> { new Step00Preflight() });
        StepResult result = WizardRunner.RunStep(session, 0);
        Shared shared = session.Shared;
        Assert.Equal("MY_DESIGN_COMBO", shared.ScaledCombos!["design_x"]);
        Assert.Equal("", shared.ScaledCombos["drift_x"]);
        DetailTable foundTable = result.Tables.First(table => table.Title.StartsWith("What the wizard found"));
        List<object?> expectedRow = new() { "Scaled RS combo (design_x)", "MY_DESIGN_COMBO", "selected by you" };
        Assert.Contains(foundTable.Rows, row => row.SequenceEqual(expectedRow));
    }

    [Fact]
    public void Preflight_warns_when_your_choice_is_gone()
    {
        UserInputs userInputs = new();
        userInputs.LoadSelection = new Dictionary<string, string> { ["rs_x"] = "OLD_SPEC" };
        Session session = WizardRunner.NewSession(new FakeModel(TestBuilding.MakeTables()), userInputs,
                                                  new List<IStep> { new Step00Preflight() });
        StepResult result = WizardRunner.RunStep(session, 0);
        Assert.Contains(TestBuilding.MessageTexts(result, Status.Warn), text => text.Contains("OLD_SPEC"));
    }

    [Fact]
    public void Preflight_blocks_when_not_analysed()
    {
        (Shared _, List<StepResult> results) = TestBuilding.RunSteps(new FakeModel(TestBuilding.MakeTables(), analysed: false), 1);
        Assert.Equal(Status.Block, results[0].Status);
    }

    [Fact]
    public void Preflight_missing_rs_cases_is_only_a_note()
    {
        Dictionary<string, List<Row>> tables = TestBuilding.MakeTables();
        tables["Base Reactions"] = tables["Base Reactions"].Take(4).ToList();     // no SpecX / SpecY rows
        (Shared shared, List<StepResult> results) = TestBuilding.RunSteps(new FakeModel(tables), 1);
        Assert.Equal(Status.Note, results[0].Status);
        Assert.Equal(new Dictionary<string, string> { ["x"] = "", ["y"] = "" }, shared.RsCases);
    }

    [Fact]
    public void Preflight_blocks_on_text_story_height()
    {
        Dictionary<string, List<Row>> tables = TestBuilding.MakeTables();
        tables["Story Definitions"][1]["Height"] = "abc";
        (Shared _, List<StepResult> results) = TestBuilding.RunSteps(new FakeModel(tables), 1);
        Assert.Equal(Status.Block, results[0].Status);
        Assert.Contains("Story '3F'", TestBuilding.MessageTexts(results[0], Status.Block)[0]);
    }

    [Fact]
    public void Missing_table_is_a_block_message_not_a_crash()
    {
        Dictionary<string, List<Row>> tables = TestBuilding.MakeTables();
        tables.Remove(AutoSeismic);
        (Shared _, List<StepResult> results) = TestBuilding.RunSteps(new FakeModel(tables), 1);
        Assert.Equal(Status.Block, results[0].Status);
        Assert.Contains("was not found", TestBuilding.MessageTexts(results[0], Status.Block)[0]);
    }

    [Fact]
    public void Load_choices_list_the_ten_items_of_the_choose_loads_window()
    {
        Assert.Equal(10, Step00Preflight.LoadChoices.Count);
        Assert.Equal("(none)", Step00Preflight.NoneChoice);
        foreach (Step00Preflight.LoadChoice choice in Step00Preflight.LoadChoices)
        {
            Assert.Contains(choice.Options, new[] { "patterns", "rs_cases", "combos" });
        }
    }

    // ------------------------------------------------------------------------ step 1
    [Fact]
    public void Mass_source_seismic_weight()
    {
        (Shared shared, List<StepResult> results) = TestBuilding.RunSteps(new FakeModel(TestBuilding.MakeTables()), 2);
        Assert.True(Math.Abs(shared.SeismicWeightW_kN!.Value - W_kN) < 1e-6);     // GF mass (200 t) not included
        Assert.True(TestBuilding.PassOrNote(results[1]));
        Assert.Contains(TestBuilding.MessageTexts(results[1], Status.Note), text => text.Contains("0.48 kPa"));
    }

    [Fact]
    public void Mass_source_double_count_is_warn_never_fail()
    {
        Dictionary<string, List<Row>> tables = TestBuilding.MakeTables();
        tables["Mass Source Definition"][0]["Source Self Mass?"] = "Yes";
        tables["Mass Source Definition"][1]["Multiplier"] = TestRows.Cell(1.0);    // 100% live: only a NOTE
        (Shared _, List<StepResult> results) = TestBuilding.RunSteps(new FakeModel(tables), 2);
        Assert.Equal(Status.Warn, results[1].Status);
        Assert.Single(TestBuilding.MessageTexts(results[1], Status.Warn));
    }

    [Theory]
    [InlineData("")]
    [InlineData(null)]
    [InlineData("n/a")]
    public void Blank_or_text_mass_is_a_warn_and_left_out_of_W(string? badCell)
    {
        Dictionary<string, List<Row>> tables = TestBuilding.MakeTables();
        tables["Mass Summary by Story"][1]["UX"] = badCell;                          // 3F
        (Shared shared, List<StepResult> results) = TestBuilding.RunSteps(new FakeModel(tables), 2);
        Assert.Equal(Status.Warn, results[1].Status);
        Assert.Contains("Story '3F'", TestBuilding.MessageTexts(results[1], Status.Warn)[0]);
        Assert.True(Math.Abs(shared.SeismicWeightW_kN!.Value - 220.0 * G) < 1e-6);   // 100 + 120 ton only
        Assert.False(shared.StoryMass_ton!.ContainsKey("3F"));
    }

    // ------------------------------------------------------------------------ step 2
    [Fact]
    public void Modal_periods_and_sums()
    {
        (Shared shared, List<StepResult> results) = TestBuilding.RunSteps(new FakeModel(TestBuilding.MakeTables()), 3);
        Assert.Equal(0.50, shared.PeriodT_s!["x"]);
        Assert.Equal(0.45, shared.PeriodT_s["y"]);
        Assert.Equal(0.95, shared.ModalSum!["x"]);
        Assert.True(TestBuilding.PassOrNote(results[2]));
    }

    [Fact]
    public void Modal_blocks_below_90_percent()
    {
        Dictionary<string, List<Row>> tables = TestBuilding.MakeTables();
        tables["Modal Participating Mass Ratios"][^1]["SumUY"] = TestRows.Cell(0.85);
        (Shared _, List<StepResult> results) = TestBuilding.RunSteps(new FakeModel(tables), 3);
        Assert.Equal(Status.Block, results[2].Status);
    }

    [Fact]
    public void Modal_blank_sum_is_a_block_not_zero()
    {
        Dictionary<string, List<Row>> tables = TestBuilding.MakeTables();
        tables["Modal Participating Mass Ratios"][^1]["SumUX"] = "";
        (Shared _, List<StepResult> results) = TestBuilding.RunSteps(new FakeModel(tables), 3);
        Assert.Equal(Status.Block, results[2].Status);
        Assert.Contains("SumUX", TestBuilding.MessageTexts(results[2], Status.Block)[0]);
    }

    [Fact]
    public void Modal_warns_when_mode_1_is_torsional()
    {
        Dictionary<string, List<Row>> tables = TestBuilding.MakeTables();
        tables["Modal Participating Mass Ratios"][0]["RZ"] = TestRows.Cell(0.9);
        (Shared _, List<StepResult> results) = TestBuilding.RunSteps(new FakeModel(tables), 3);
        Assert.Equal(Status.Warn, results[2].Status);
    }

    // ------------------------------------------------------------------------ step 3
    [Fact]
    public void Seismic_parameters_match_the_code_tables()
    {
        (Shared shared, List<StepResult> results) = TestBuilding.RunSteps(new FakeModel(TestBuilding.MakeTables()), 4);
        SeismicParams parameters = shared.SeismicParams!;
        Assert.Equal(0.44, parameters.Ca);
        Assert.Equal(0.64, parameters.Cv);
        Assert.Equal(4, parameters.Zone);
        Assert.True(Math.Abs(parameters.Ct_SI - 0.02 / Math.Pow(0.3048, 0.75)) < 1e-9);
        Assert.True(TestBuilding.PassOrNote(results[3]));
    }

    [Fact]
    public void Seismic_parameters_fail_on_wrong_ca()
    {
        Dictionary<string, List<Row>> tables = TestBuilding.MakeTables();
        foreach (Row row in tables[AutoSeismic])
        {
            row["Ca"] = TestRows.Cell(0.40);                     // SD in Zone 4 needs 0.44 Na
        }
        (Shared _, List<StepResult> results) = TestBuilding.RunSteps(new FakeModel(tables), 4);
        Assert.Equal(Status.Fail, results[3].Status);
    }

    [Fact]
    public void Seismic_parameters_blank_R_blocks()
    {
        Dictionary<string, List<Row>> tables = TestBuilding.MakeTables();
        tables[AutoSeismic][1]["R"] = null;                      // the EX(1/3) row
        (Shared shared, List<StepResult> results) = TestBuilding.RunSteps(new FakeModel(tables), 4);
        Assert.Equal(Status.Block, results[3].Status);
        Assert.Null(shared.SeismicParams);
    }

    [Fact]
    public void Rs_case_scale_factor_and_cqc_checked_when_exported()
    {
        Dictionary<string, List<Row>> tables = TestBuilding.MakeTables();
        double goodFactor = G * 1.0 / 8.5;                       // g I / R = 1.1537
        tables["Load Case Definitions - Response Spectrum"] = TestRows.Make(
            new[] { "Name", "Modal Combo", "Load Name", "Function", "Scale Factor" },
            new object?[] { "SpecX", "CQC", "U1", "UBC97", goodFactor },
            new object?[] { "specy", "SRSS", "U2", "UBC97", 2.0 });
        (Shared _, List<StepResult> results) = TestBuilding.RunSteps(new FakeModel(tables), 4);
        string warnings = string.Join(" ", TestBuilding.MessageTexts(results[3], Status.Warn));
        Assert.Contains("specy", warnings);                     // Y: SRSS and wrong factor
        Assert.Contains("SRSS", warnings);
        Assert.DoesNotContain("SpecX", warnings);               // X is fine
    }

    // ------------------------------------------------------------------------ step 4
    [Fact]
    public void Base_shear_hand_calculation_and_etabs_match()
    {
        (Shared shared, List<StepResult> results) = TestBuilding.RunSteps(new FakeModel(TestBuilding.MakeTables()), 5);
        Assert.True(Math.Abs(shared.StaticV_kN!["design_x"] - V208_9_kN) < 1e-6);   // 208-9 governs
        double expectedT = 1.3 * 0.02 / Math.Pow(0.3048, 0.75) * Math.Pow(9, 0.75);
        Assert.True(Math.Abs(shared.PeriodTDesign_s!["x"] - expectedT) < 1e-9);
        Assert.Null(shared.EtabsV_kN!["drift_x"]);                                 // no drift pattern
        Assert.Equal(new Dictionary<int, double> { [1] = V208_9_kN, [2] = V208_9_kN, [3] = V208_9_kN },
                     shared.EtabsBaseShear_kN!["EX"]);
        Assert.True(TestBuilding.PassOrNote(results[4]));
    }

    [Fact]
    public void Base_shear_fails_when_etabs_is_too_low()
    {
        Dictionary<string, List<Row>> tables = TestBuilding.MakeTables();
        tables["Base Reactions"][0]["FX"] = TestRows.Cell(-0.9 * V208_9_kN);
        (Shared _, List<StepResult> results) = TestBuilding.RunSteps(new FakeModel(tables), 5);
        Assert.Equal(Status.Fail, results[4].Status);                              // FAIL, not BLOCK (lead decision D2)
    }

    [Fact]
    public void Drift_pattern_value_is_raw_and_scale_factor_is_reported()
    {
        Dictionary<string, List<Row>> tables = TestBuilding.MakeTables();
        tables[AutoSeismic].AddRange(TestBuilding.AutoSeismicTable("EX_DRIFT", "EY_DRIFT"));
        // Drift level, T = 0.50 s modal: 208-8 = 0.64 x W / (8.5 x 0.5) = 502 kN > 208-9, so V = 431.49 kN.
        // The drift load case carries 0.7R = 5.95.
        tables["Base Reactions"].AddRange(TestRows.Make(
            new[] { "Output Case", "Case Type", "Step Number", "FX", "FY" },
            new object?[] { "EX_DRIFT", "LinStatic", 1, -V208_9_kN * 5.95, 0.0 },
            new object?[] { "EY_DRIFT", "LinStatic", 1, 0.0, -V208_9_kN * 5.95 }));
        (Shared shared, List<StepResult> results) = TestBuilding.RunSteps(new FakeModel(tables), 5);
        Assert.True(Math.Abs(shared.EtabsV_kN!["drift_x"]!.Value - V208_9_kN * 5.95) < 1e-6);   // NOT divided by 0.7R
        Assert.True(Math.Abs(shared.StaticV_kN!["drift_x"] - V208_9_kN) < 1e-6);
        ResultLine line = results[4].Lines.First(l => l.Label == "Drift X: implied ETABS scale factor V_ETABS / V_static");
        Assert.Equal(5.95, line.Value);
        Assert.True(TestBuilding.PassOrNote(results[4]));
    }

    [Fact]
    public void Base_shear_zero_R_blocks_before_dividing()
    {
        Dictionary<string, List<Row>> tables = TestBuilding.MakeTables();
        foreach (Row row in tables[AutoSeismic])
        {
            row["R"] = TestRows.Cell(0);
        }
        (Shared _, List<StepResult> results) = TestBuilding.RunSteps(new FakeModel(tables), 5);
        Assert.Equal(Status.Block, results[4].Status);
        Assert.Contains("R (step 3", TestBuilding.MessageTexts(results[4], Status.Block)[0]);
    }

    // ------------------------------------------------------------------------ step 5
    [Fact]
    public void Torsion_y_irregular_and_eccentricity_too_small_blocks()
    {
        (Shared shared, List<StepResult> results) = TestBuilding.RunSteps(new FakeModel(TestBuilding.MakeTables()));
        // Y: ratio 1.3 > 1.2 -> irregular. e_model = 5%, so the ±e steps are used directly:
        // Ax = (0.013 / (1.2 x 0.010))^2 = 1.1736, required e = 0.0587 > 0.05 -> BLOCK
        Assert.True(shared.IsIrregular);
        Assert.Equal(new List<string> { "Plan Type 1 - Torsional (Y)" }, shared.Irregularities);
        Assert.Equal(1.0, shared.Ax!["x"]);
        Assert.True(Math.Abs(shared.Ax["y"] - Math.Pow(0.013 / 0.012, 2)) < 1e-9);
        Assert.True(Math.Abs(shared.RequiredEccentricity!.Value - 0.05 * Math.Pow(0.013 / 0.012, 2)) < 1e-9);
        Assert.Equal(Status.Block, results[5].Status);
    }

    /// <summary>EY at story R: no e δmax 12 / δavg 10; +e 20 / 12; -e 12 / 10 (mm-sized numbers, m).</summary>
    private static void DisplacementsForAxTest(Dictionary<string, List<Row>> tables)
    {
        string[] headers = { "Story", "Output Case", "Step Number", "Direction", "Maximum", "Average" };
        List<Row> rows = new();
        foreach (Row row in tables["Story Max Over Avg Displacements"])
        {
            if (row.Get("Output Case") != "EY")
            {
                rows.Add(row);
            }
        }
        rows.AddRange(TestRows.Make(headers,
            new object?[] { "R", "EY", 1, "Y", 12.0, 10.0 }, new object?[] { "R", "EY", 2, "Y", 20.0, 12.0 },
            new object?[] { "R", "EY", 3, "Y", 12.0, 10.0 }));
        tables["Story Max Over Avg Displacements"] = rows;
    }

    [Fact]
    public void Ax_on_the_5_percent_basis_interpolates_the_displacements()
    {
        Dictionary<string, List<Row>> tables = TestBuilding.MakeTables();
        TestBuilding.SetEccentricity(tables, 0.10);
        DisplacementsForAxTest(tables);
        (Shared shared, List<StepResult> results) = TestBuilding.RunSteps(new FakeModel(tables));
        // e_model = 0.10: δmax5 = 12 + 0.5 x (20 - 12) = 16, δavg5 = 10 + 0.5 x (12 - 10) = 11
        // Ax = (16 / (1.2 x 11))^2 = 1.4692; required e = 0.0735 <= 0.10 -> PASS
        double expectedAx = Math.Pow(16.0 / 13.2, 2);
        Assert.True(Math.Abs(shared.Ax!["y"] - expectedAx) < 1e-9);
        Assert.True(Math.Abs(shared.RequiredEccentricity!.Value - 0.05 * expectedAx) < 1e-9);
        object? upperBound = null;
        foreach (ResultLine line in results[5].Lines)
        {
            if (line.Label.StartsWith("Ax Y using ±e directly"))
            {
                upperBound = line.Value;
            }
        }
        Assert.Equal(Math.Round(Math.Pow(20.0 / 14.4, 2), 4), upperBound);       // ±e used directly: 1.929
        Assert.NotEqual(Status.Block, results[5].Status);
    }

    [Fact]
    public void Eccentricity_below_5_percent_blocks()
    {
        Dictionary<string, List<Row>> tables = TestBuilding.MakeTables();
        TestBuilding.SetEccentricity(tables, 0.04);
        (Shared _, List<StepResult> results) = TestBuilding.RunSteps(new FakeModel(tables));
        Assert.Equal(Status.Block, results[5].Status);
        Assert.Contains(TestBuilding.MessageTexts(results[5], Status.Block), text => text.Contains("below the 5% code minimum"));
    }

    [Fact]
    public void Drift_pattern_eccentricity_is_checked_too()
    {
        Dictionary<string, List<Row>> tables = TestBuilding.MakeTables();
        TestBuilding.SetEccentricity(tables, 0.06);
        List<Row> driftTable = TestBuilding.AutoSeismicTable("EX_DRIFT", "EY_DRIFT");
        foreach (Row row in driftTable)
        {
            row["Ecc Ratio"] = TestRows.Cell(0.05);                // Y needs 0.0587
        }
        tables[AutoSeismic].AddRange(driftTable);
        tables["Base Reactions"].AddRange(TestRows.Make(
            new[] { "Output Case", "Step Number", "FX", "FY" },
            new object?[] { "EX_DRIFT", 1, -V208_9_kN, 0.0 }, new object?[] { "EY_DRIFT", 1, 0.0, -V208_9_kN }));
        tables["Story Max Over Avg Displacements"].AddRange(TestRows.Make(
            new[] { "Story", "Output Case", "Step Number", "Direction", "Maximum", "Average" },
            new object?[] { "R", "EY_DRIFT", 1, "Y", 0.013, 0.010 }));
        (Shared _, List<StepResult> results) = TestBuilding.RunSteps(new FakeModel(tables));
        string blocks = string.Join(" ", TestBuilding.MessageTexts(results[5], Status.Block));
        Assert.Contains("EY_DRIFT", blocks);
        Assert.DoesNotContain("'EY'", blocks);
    }

    [Fact]
    public void Enough_eccentricity_passes_and_small_building_needs_no_dynamic()
    {
        Dictionary<string, List<Row>> tables = TestBuilding.MakeTables();
        TestBuilding.SetEccentricity(tables, 0.06);
        (Shared shared, List<StepResult> results) = TestBuilding.RunSteps(new FakeModel(tables));
        Assert.True(TestBuilding.PassOrNote(results[5]));
        Assert.False(shared.DynamicRequired);                     // 3 stories, 9 m
    }

    [Fact]
    public void Soft_story_counts_when_drift_exception_does_not_apply()
    {
        Dictionary<string, List<Row>> tables = TestBuilding.MakeTables();
        TestBuilding.SetEccentricity(tables, 0.06);
        tables["Story Stiffness"][2]["Stiff X"] = TestRows.Cell(1300);       // 2F: 1300 < 0.7 x 2000
        tables["Story Drifts"][2]["Drift"] = TestRows.Cell(0.004);           // 2F: 0.004 > 1.3 x 0.002
        (Shared shared, List<StepResult> _) = TestBuilding.RunSteps(new FakeModel(tables));
        Assert.Contains("Vertical Type 1 - Soft story (X) at 2F", shared.Irregularities!);
    }

    [Fact]
    public void Story_force_sanity_warning()
    {
        Dictionary<string, List<Row>> tables = TestBuilding.MakeTables();
        TestBuilding.SetEccentricity(tables, 0.06);
        tables["Story Forces"][2]["VX"] = TestRows.Cell(-100);               // 2F shear lower than 3F above
        (Shared _, List<StepResult> results) = TestBuilding.RunSteps(new FakeModel(tables));
        Assert.Contains(TestBuilding.MessageTexts(results[5], Status.Warn), text => text.Contains("bad section cut at 2F"));
    }

    // ------------------------------------------------------------------------ whole chain
    private static void LowerCaseNames(List<Row> rows, string[] columns)
    {
        foreach (Row row in rows)
        {
            foreach (string column in columns)
            {
                string? text = row.Get(column);
                if (text != null)
                {
                    row[column] = text.ToLowerInvariant();
                }
            }
        }
    }

    [Fact]
    public void Lower_case_story_and_case_names_in_result_tables()
    {
        Dictionary<string, List<Row>> tables = TestBuilding.MakeTables();
        TestBuilding.SetEccentricity(tables, 0.06);
        string[] tableNames =
        {
            "Mass Summary by Story", "Story Max Over Avg Drifts", "Story Max Over Avg Displacements",
            "Story Stiffness", "Story Drifts", "Story Forces", "Base Reactions",
        };
        foreach (string name in tableNames)
        {
            LowerCaseNames(tables[name], new[] { "Story", "Output Case" });     // "3f", "ex", "specx" ...
        }
        (Shared shared, List<StepResult> results) = TestBuilding.RunSteps(new FakeModel(tables));
        foreach (StepResult result in results)
        {
            Assert.True(result.Status != Status.Block, string.Join(" | ", TestBuilding.MessageTexts(result, Status.Block)));
        }
        Assert.True(Math.Abs(shared.SeismicWeightW_kN!.Value - W_kN) < 1e-6);
        Assert.True(Math.Abs(shared.Ax!["y"] - Math.Pow(0.013 / 0.012, 2)) < 1e-9);
        Assert.Equal(new Dictionary<string, string> { ["x"] = "specx", ["y"] = "specy" }, shared.RsCases);
    }

    /// <summary>Names of the Shared properties that have a value (UserInputs is always there, so left out).</summary>
    private static HashSet<string> NamesWithAValue(Shared shared)
    {
        HashSet<string> names = new();
        foreach (PropertyInfo property in typeof(Shared).GetProperties())
        {
            if (property.Name != nameof(Shared.UserInputs) && property.GetValue(shared) != null)
            {
                names.Add(property.Name);
            }
        }
        return names;
    }

    [Fact]
    public void Each_step_writes_only_its_Writes_values()
    {
        Dictionary<string, List<Row>> tables = TestBuilding.MakeTables();
        TestBuilding.SetEccentricity(tables, 0.06);
        List<IStep> steps = TestBuilding.AllSteps();
        Session session = WizardRunner.NewSession(new FakeModel(tables), new UserInputs(), steps);
        for (int index = 0; index < steps.Count; index++)
        {
            IStep step = steps[index];
            HashSet<string> namesBefore = NamesWithAValue(session.Shared);
            WizardRunner.RunStep(session, index);
            HashSet<string> namesAfter = NamesWithAValue(session.Shared);
            foreach (string name in namesAfter)
            {
                Assert.True(namesBefore.Contains(name) || step.Writes.Contains(name),
                            $"{step.Title} wrote {name}, which is not in its Writes");
            }
            foreach (string name in step.Writes)
            {
                Assert.True(namesAfter.Contains(name), $"{step.Title} did not write {name}");
            }
        }
    }

    [Fact]
    public void Runner_blocks_a_step_whose_needs_are_missing()
    {
        Session session = WizardRunner.NewSession(new FakeModel(TestBuilding.MakeTables()), new UserInputs(),
                                                  TestBuilding.AllSteps());
        StepResult result = WizardRunner.RunStep(session, 4);                    // step 4 before steps 0-3
        Assert.Equal(Status.Block, result.Status);
        Assert.Contains("Run step 0 first", TestBuilding.MessageTexts(result, Status.Block)[0]);
    }

    [Fact]
    public void Drift_pattern_with_its_own_story_range()
    {
        // Design patterns: GF to R. Drift patterns stop lower: GF to 3F (like Ground to Lower Roof).
        Dictionary<string, List<Row>> tables = TestBuilding.MakeTables();
        List<Row> driftRows = TestBuilding.AutoSeismicTable("EX_DRIFT", "EY_DRIFT");
        foreach (Row row in driftRows)
        {
            row["Top Story"] = "3F";
        }
        tables[AutoSeismic].AddRange(driftRows);
        (Shared shared, List<StepResult> results) = TestBuilding.RunSteps(new FakeModel(tables), 2);

        Assert.Equal(new List<string> { "R", "3F", "2F" }, shared.SeismicStories);    // design range
        StoryRange driftRange = shared.PatternStoryRange!["EX_DRIFT"];
        Assert.Equal(new List<string> { "3F", "2F" }, driftRange.Stories);
        Assert.Equal(6.0, driftRange.Hn_m);
        Assert.Contains(TestBuilding.MessageTexts(results[0], Status.Note), text => text.Contains("EX_DRIFT"));
        Dictionary<string, double> weightByPattern = shared.SeismicWeightByPattern_kN!;
        Assert.Equal(Math.Round((100 + 120 + 120) * G, 3), Math.Round(weightByPattern["EX"], 3));
        Assert.Equal(Math.Round((120 + 120) * G, 3), Math.Round(weightByPattern["EX_DRIFT"], 3));
        // Step 4 uses the drift pattern's own W and hn
        Assert.Equal((weightByPattern["EX_DRIFT"], 6.0), Step04BaseShear.WeightAndHeight(shared, "EX_DRIFT"));
        // (The Python test also checks step 7's story list for EX_DRIFT; that belongs to the step 7 tests.)
    }
}
