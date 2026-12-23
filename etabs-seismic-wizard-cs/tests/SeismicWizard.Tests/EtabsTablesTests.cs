// EtabsTablesTests.cs - tests for the shared helpers in EtabsTables.cs, with MADE-UP rows.
// Port of tests/test_etabs_tables.py.

namespace SeismicWizard.Tests;

public class EtabsTablesTests
{
    // ================================================================= names
    [Fact]
    public void FindName_is_not_case_sensitive()
    {
        List<string> names = new() { "EQX", "EQY" };
        Assert.Equal("EQX", EtabsTables.FindName(names, "eqx"));
        Assert.Null(EtabsTables.FindName(names, "EX"));
    }

    [Fact]
    public void NameInList_and_name_dictionary()
    {
        List<string> names = new() { "SpecX", "SpecY" };
        Assert.True(EtabsTables.NameInList("specx", names));
        Assert.False(EtabsTables.NameInList("SpecZ", names));

        // Python value_for_name(...) -> in C# a dictionary made with NewNameDictionary.
        Dictionary<string, double> factors = EtabsTables.NewNameDictionary<double>();
        factors["SpecX"] = 1.2;
        Assert.Equal(1.2, factors["SPECX"]);
        Assert.Equal(0.0, factors.GetValueOrDefault("SpecY", 0.0));
    }

    // ================================================================= rows
    private static List<Row> DriftRows()
    {
        return TestRows.Make(
            new[] { "Story", "Output Case", "Step Type", "Step Number", "Direction", "Drift" },
            new object?[] { "L2", "EX", "Step By Step", 1.0, "X", 0.0010 },
            new object?[] { "L2", "EX", "Step By Step", 2.0, "X", -0.0014 },
            new object?[] { "l1", "ex", "Step By Step", 1.0, "X", 0.0008 },
            new object?[] { "L2", "SpecX", "Max", null, "X", 0.0020 });
    }

    [Fact]
    public void SelectRows_filters()
    {
        List<Row> rows = DriftRows();
        Assert.Equal(3, EtabsTables.SelectRows(rows, caseName: "EX").Count);                   // lower-case "ex" matches
        Assert.Equal(2, EtabsTables.SelectRows(rows, caseName: "EX", stepNumber: 1).Count);
        Assert.Single(EtabsTables.SelectRows(rows, caseName: "EX", story: "L1"));              // "l1" matches "L1"
        Assert.Single(EtabsTables.SelectRows(rows, stepType: "Max"));
    }

    [Fact]
    public void SelectRows_step_number_rule()
    {
        List<Row> rows = DriftRows();
        // stepNumber null means "any row" (the RS row has no Step Number)
        Assert.Single(EtabsTables.SelectRows(rows, caseName: "SpecX"));
        // a given stepNumber only matches rows that HAVE that number
        Assert.Empty(EtabsTables.SelectRows(rows, caseName: "SpecX", stepNumber: 1));
    }

    [Fact]
    public void LargestAbs_skips_text_and_blank()
    {
        List<Row> rows = DriftRows();
        Assert.Equal(0.0014, EtabsTables.LargestAbs(EtabsTables.SelectRows(rows, caseName: "EX", story: "L2"), "Drift"));
        List<Row> noNumbers = new() { TestRows.One(("Drift", "")), TestRows.One(("Drift", "text")) };
        Assert.Null(EtabsTables.LargestAbs(noNumbers, "Drift"));
        Assert.Null(EtabsTables.LargestAbs(new List<Row>(), "Drift"));
    }

    // ================================================================= load combinations
    private static List<Row> ComboRows()
    {
        return TestRows.Make(
            new[] { "Name", "Load Name", "SF" },
            new object?[] { "_SCALED_SPECX", "SpecX", 1.2 },
            new object?[] { "U1", "DEAD", 1.4 },
            new object?[] { "U2", "DEAD", 1.2 },
            new object?[] { "", "LIVE", 0.5 },
            new object?[] { null, "EX", 1.0 },
            new object?[] { "U3", "SDL", 0.9 },
            new object?[] { "", "_SCALED_SPECX", -1.0 },
            new object?[] { "WIND1", "DEAD", 1.2 },
            new object?[] { "", "WX", 1.0 },
            new object?[] { "EONLY", "EX", 1.0 });
    }

    private static FakeModel ComboModel()
    {
        return new FakeModel(new Dictionary<string, List<Row>> { ["Load Combination Definitions"] = ComboRows() });
    }

    /// <summary>The made-up loads of the tests (Python: the SHARED dictionary).</summary>
    private static Shared MadeUpShared()
    {
        Shared shared = new()
        {
            Patterns = new Dictionary<string, string>
            {
                ["design_x"] = "EX", ["design_y"] = "EY", ["drift_x"] = "EX_DRIFT", ["drift_y"] = "",
            },
            RsCases = new Dictionary<string, string> { ["x"] = "SpecX", ["y"] = "SpecY" },
            ScaledCombos = new Dictionary<string, string>
            {
                ["design_x"] = "_SCALED_SPECX", ["design_y"] = "", ["drift_x"] = "", ["drift_y"] = "",
            },
            EccentricitySteps = EtabsTables.NewNameDictionary<Dictionary<int, string>>(),
        };
        shared.EccentricitySteps["EX"] = new Dictionary<int, string> { [1] = "no e", [2] = "+e", [3] = "-e" };
        return shared;
    }

    [Fact]
    public void ReadComboFactors_carries_name_forward()
    {
        ComboFactors? factors = EtabsTables.ReadComboFactors(ComboModel());
        Assert.NotNull(factors);
        Dictionary<string, double> u2 = factors!["U2"];
        Assert.Equal(3, u2.Count);
        Assert.Equal(1.2, u2["DEAD"]);
        Assert.Equal(0.5, u2["LIVE"]);
        Assert.Equal(1.0, u2["EX"]);
        Dictionary<string, double> u3 = factors["U3"];
        Assert.Equal(2, u3.Count);
        Assert.Equal(0.9, u3["SDL"]);
        Assert.Equal(-1.0, u3["_SCALED_SPECX"]);
    }

    [Fact]
    public void ReadComboFactors_missing_table_gives_null()
    {
        Assert.Null(EtabsTables.ReadComboFactors(new FakeModel()));
    }

    [Fact]
    public void Dead_and_live_names()
    {
        Assert.True(EtabsTables.IsDeadLoad("DEAD"));
        Assert.True(EtabsTables.IsDeadLoad("sdl"));
        Assert.True(EtabsTables.IsDeadLoad("SW_SLAB"));
        Assert.False(EtabsTables.IsDeadLoad("LIVE"));
        Assert.True(EtabsTables.IsLiveLoad("Live"));
        Assert.True(EtabsTables.IsLiveLoad("LL_ROOF"));
        Assert.False(EtabsTables.IsLiveLoad("DEAD"));
    }

    [Fact]
    public void SeismicStrengthCombos_needs_seismic_and_dead()
    {
        ComboFactors? factors = EtabsTables.ReadComboFactors(ComboModel());
        List<string> combos = EtabsTables.SeismicStrengthCombos(factors, MadeUpShared());
        // U2 (DEAD + EX) and U3 (SDL + scaled RS). Not: the scaled combo itself, U1 (no E),
        // WIND1 (no E), EONLY (no dead load)
        Assert.Equal(new List<string> { "U2", "U3" }, combos);
        Assert.Empty(EtabsTables.SeismicStrengthCombos(null, MadeUpShared()));
    }

    // ================================================================= piers
    [Fact]
    public void ReadPierSections_skips_rows_without_numbers()
    {
        List<Row> rows = TestRows.Make(
            new[] { "Story", "Pier", "Width Bot", "Thick Bot" },
            new object?[] { "L2", "P1", 4.0, 0.25 },
            new object?[] { "L2", "P2", "", 0.25 });
        Dictionary<(string Pier, string Story), PierSection> sections = EtabsTables.ReadPierSections(rows);
        Assert.Single(sections);
        Assert.Equal(new PierSection(4.0, 0.25), sections[("P1", "L2")]);
    }

    // ================================================================= section cuts
    private static Row StoryForceRow(string story, double V_kN, double P_kN)
    {
        return TestRows.One(("Story", story), ("Output Case", "EX"), ("Step Number", 1), ("Location", "Bottom"),
            ("VX", V_kN), ("P", P_kN));
    }

    [Fact]
    public void SectionCutProblems_finds_bad_stories()
    {
        List<Row> rows = new()
        {
            StoryForceRow("L3", -100.0, 0.0),
            StoryForceRow("L2", -90.0, 0.0),       // shear drops going down -> problem
            StoryForceRow("L1", -300.0, 20.0),     // |P| 20 > 0.05 x 300 = 15 -> problem
        };
        List<string> stories = new() { "L3", "L2", "L1" };
        Assert.Equal(new List<string> { "L2", "L1" }, EtabsTables.SectionCutProblems(rows, "EX", stories, "x"));
    }

    [Fact]
    public void SectionCutProblems_none()
    {
        List<Row> rows = new() { StoryForceRow("L2", -100.0, 1.0), StoryForceRow("L1", -200.0, 5.0) };
        Assert.Empty(EtabsTables.SectionCutProblems(rows, "EX", new List<string> { "L2", "L1" }, "x"));
    }

    // ================================================================= eccentricity
    [Fact]
    public void EccentricityLabel_uses_shared_then_defaults()
    {
        Shared shared = MadeUpShared();
        Assert.Equal("+e", EtabsTables.EccentricityLabel(shared, "ex", 2));
        Assert.Equal("-e", EtabsTables.EccentricityLabel(shared, "EY", 3));      // falls back to 1/2/3 labels
        Assert.Equal("step 7", EtabsTables.EccentricityLabel(shared, "EX", 7));
    }
}

/// <summary>
/// The test that changes Settings.DeadLoadWords (Python: monkeypatch). It runs alone (see
/// TestCollections.cs), because other tests use the same Settings lists at the same time.
/// Settings.DeadLoadWords is a "readonly" ARRAY: the array itself cannot be swapped, but its
/// items can be changed, so we overwrite them and put the old ones back afterwards.
/// </summary>
[Collection(TestCollections.Alone)]
public class EtabsTablesSettingsTests
{
    [Fact]
    public void Dead_load_words_come_from_settings()
    {
        string[] oldWords = (string[])Settings.DeadLoadWords.Clone();
        string[] oldStarts = (string[])Settings.DeadLoadStarts.Clone();
        try
        {
            FillWith(Settings.DeadLoadWords, "PATAY");
            FillWith(Settings.DeadLoadStarts, "PATAY");          // Python emptied this list
            Assert.True(EtabsTables.IsDeadLoad("PATAY_1"));
            Assert.False(EtabsTables.IsDeadLoad("DEAD"));
        }
        finally
        {
            oldWords.CopyTo(Settings.DeadLoadWords, 0);
            oldStarts.CopyTo(Settings.DeadLoadStarts, 0);
        }
    }

    private static void FillWith(string[] items, string word)
    {
        for (int index = 0; index < items.Length; index++)
        {
            items[index] = word;
        }
    }
}
