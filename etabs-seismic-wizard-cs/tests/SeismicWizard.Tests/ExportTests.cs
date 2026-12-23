// ExportTests.cs - tests for the wizard runner and the Excel / PDF / raw-table exports.
// Port of tests/test_exports.py.
//
// These tests use FAKE steps and MADE-UP numbers, so they need neither ETABS nor a real model.
// Every test writes its files into its own temporary folder, which is deleted afterwards.

using ClosedXML.Excel;
using SeismicWizard.Exports;

namespace SeismicWizard.Tests;

public class ExportTests : IDisposable
{
    // ================================================================= temporary folder
    private readonly string _folder = Path.Combine(Path.GetTempPath(), "SeismicWizardTests", Guid.NewGuid().ToString("N"));

    public ExportTests()
    {
        Directory.CreateDirectory(_folder);
    }

    /// <summary>xUnit calls this after each test: remove the temporary folder.</summary>
    public void Dispose()
    {
        try
        {
            Directory.Delete(_folder, recursive: true);
        }
        catch (IOException)
        {
            // a file still open (should not happen) - leave it, it is only a temp folder
        }
    }

    private string TempPath(string fileName) => Path.Combine(_folder, fileName);

    // ================================================================= fake steps
    /// <summary>A pretend step: one line and one message with the given status.</summary>
    private class FakeStep : IStep
    {
        private readonly Status _status;

        public FakeStep(string title, Status status)
        {
            Title = title;
            _status = status;
        }

        public string Title { get; }
        public string[] Needs => Array.Empty<string>();
        public string[] Writes => Array.Empty<string>();

        public StepResult Run(IModel model, Shared shared)
        {
            StepResult result = new(Title);
            result.AddLine("Base shear V", 1234.5678, "kN", ">= 1000", Status.Pass);
            result.AddMessage(_status, $"Made-up message with status {StatusText.Upper(_status)}.");
            return result;
        }
    }

    private class CrashingStep : IStep
    {
        public string Title => "0 - Crash";
        public string[] Needs => Array.Empty<string>();
        public string[] Writes => Array.Empty<string>();
        public StepResult Run(IModel model, Shared shared) => throw new DivideByZeroException("division by zero");
    }

    private class MissingTableStep : IStep
    {
        public string Title => "0 - Drift";
        public string[] Needs => Array.Empty<string>();
        public string[] Writes => Array.Empty<string>();
        public StepResult Run(IModel model, Shared shared) =>
            throw new TableMissingException("ETABS table 'Story Drifts' was not found.");
    }

    /// <summary>A pretend step with Needs / Writes. It writes `value` into each of its Writes properties.</summary>
    private class WritingStep : IStep
    {
        private readonly double _value;

        public WritingStep(string title, string[] needs, string[] writes, double value)
        {
            Title = title;
            Needs = needs;
            Writes = writes;
            _value = value;
        }

        public string Title { get; }
        public string[] Needs { get; }
        public string[] Writes { get; }

        public StepResult Run(IModel model, Shared shared)
        {
            foreach (string name in Writes)
            {
                typeof(Shared).GetProperty(name)!.SetValue(shared, _value);
            }
            return new StepResult(Title);
        }
    }

    /// <summary>Just enough of a model for the runner and the raw-table export.</summary>
    private static FakeModel StoryDriftModel()
    {
        List<Row> rows = TestRows.Make(new[] { "Story", "Output Case", "Drift" },
            new object?[] { "L2", "EX", 0.0012 },
            new object?[] { "L1", "EX", 0.0009 });
        return new FakeModel(new Dictionary<string, List<Row>> { ["Story Drifts"] = rows });
    }

    private static Session StartSession(params IStep[] steps)
    {
        return WizardRunner.NewSession(StoryDriftModel(), new UserInputs(), steps.ToList());
    }

    // ================================================================= wizard runner
    [Fact]
    public void RunAll_stops_at_first_block()
    {
        Session session = StartSession(new FakeStep("0 - A", Status.Pass), new FakeStep("1 - B", Status.Block),
            new FakeStep("2 - C", Status.Pass));
        int lastRun = WizardRunner.RunAllUntilBlock(session);
        Assert.Equal(1, lastRun);
        Assert.Equal(Status.Block, session.Results[1]!.Status);
        Assert.Null(session.Results[2]);                         // never reached
        Assert.True(WizardRunner.CanGoTo(session, 1));
        Assert.False(WizardRunner.CanGoTo(session, 2));          // step 1 blocks it
    }

    [Fact]
    public void Fail_and_warn_do_not_stop_the_wizard()
    {
        Session session = StartSession(new FakeStep("0 - A", Status.Fail), new FakeStep("1 - B", Status.Warn),
            new FakeStep("2 - C", Status.Note));
        Assert.Equal(2, WizardRunner.RunAllUntilBlock(session));
        Assert.Equal("FAIL", WizardRunner.OverallStatus(WizardRunner.ResultsThatRan(session)));
    }

    [Fact]
    public void Unexpected_error_becomes_block()
    {
        Session session = StartSession(new CrashingStep());
        StepResult result = WizardRunner.RunStep(session, 0);
        Assert.Equal(Status.Block, result.Status);
        Assert.Contains("Unexpected error in step 0", result.Messages[0].Text);
        Assert.Contains("division by zero", result.Messages[0].Text);
    }

    [Fact]
    public void Missing_table_becomes_block_with_its_message()
    {
        Session session = StartSession(new MissingTableStep());
        StepResult result = WizardRunner.RunStep(session, 0);
        Assert.Equal(Status.Block, result.Status);
        Assert.Contains("Story Drifts", result.Messages[0].Text);
    }

    [Fact]
    public void Recheck_clears_later_results_and_runs_again()
    {
        Session session = StartSession(new FakeStep("0 - A", Status.Pass), new FakeStep("1 - B", Status.Pass),
            new FakeStep("2 - C", Status.Pass));
        WizardRunner.RunAllUntilBlock(session);
        StepResult? oldResult2 = session.Results[2];

        WizardRunner.RunStep(session, 1);                        // re-running step 1 ...
        Assert.Null(session.Results[2]);                         // ... forgets step 2

        WizardRunner.RecheckFrom(session, 1);
        Assert.NotNull(session.Results[2]);
        Assert.NotSame(oldResult2, session.Results[2]);          // a fresh result
        Assert.NotNull(session.Results[0]);                      // earlier steps are kept
    }

    [Fact]
    public void CanGoTo_needs_earlier_steps_run()
    {
        Session session = StartSession(new FakeStep("0 - A", Status.Pass), new FakeStep("1 - B", Status.Pass));
        Assert.True(WizardRunner.CanGoTo(session, 0));
        Assert.False(WizardRunner.CanGoTo(session, 1));
    }

    // ================================================================= Needs / Writes
    [Fact]
    public void Missing_needs_blocks_and_names_the_step()
    {
        Session session = StartSession(
            new WritingStep("0 - A", Array.Empty<string>(), new[] { nameof(Shared.Hn_m) }, 9.0),
            new WritingStep("1 - B", new[] { nameof(Shared.Hn_m) }, new[] { nameof(Shared.SeismicWeightW_kN) }, 100.0));
        StepResult result = WizardRunner.RunStep(session, 1);    // step 0 was never run
        Assert.Equal(Status.Block, result.Status);
        Assert.Contains("Run step 0 first", result.Messages[0].Text);
        Assert.Contains("Hn_m", result.Messages[0].Text);
        Assert.Null(session.Shared.SeismicWeightW_kN);           // the step did not run
    }

    /// <summary>A step that reports whether its Writes value was still there when it started.</summary>
    private class ChecksOldValueStep : IStep
    {
        public string Title => "0 - A";
        public string[] Needs => Array.Empty<string>();
        public string[] Writes => new[] { nameof(Shared.RedundancyRho) };

        public StepResult Run(IModel model, Shared shared)
        {
            StepResult result = new(Title);
            bool oldValueThere = shared.RedundancyRho != null;
            result.AddMessage(Status.Note, $"old value there: {oldValueThere}");
            return result;
        }
    }

    [Fact]
    public void Writes_are_removed_before_the_step_runs()
    {
        Session session = StartSession(new ChecksOldValueStep());
        session.Shared.RedundancyRho = new Dictionary<string, double> { ["x"] = 1.3 };   // stale value from an earlier run
        StepResult result = WizardRunner.RunStep(session, 0);
        Assert.Equal("old value there: False", result.Messages[0].Text);
    }

    [Fact]
    public void Rerunning_a_step_forgets_later_steps_values()
    {
        Session session = StartSession(
            new WritingStep("0 - A", Array.Empty<string>(), new[] { nameof(Shared.Hn_m) }, 9.0),
            new WritingStep("1 - B", new[] { nameof(Shared.Hn_m) }, new[] { nameof(Shared.SeismicWeightW_kN) }, 100.0));
        WizardRunner.RunAllUntilBlock(session);
        Assert.Equal(100.0, session.Shared.SeismicWeightW_kN);
        WizardRunner.RunStep(session, 0);
        Assert.Null(session.Shared.SeismicWeightW_kN);           // step 1 must run again
    }

    [Fact]
    public void Steps_without_needs_or_writes_still_run()
    {
        Session session = StartSession(new FakeStep("0 - A", Status.Pass));
        Assert.Empty(session.Steps[0].Needs);
        Assert.Empty(session.Steps[0].Writes);
        Assert.Equal(Status.Pass, WizardRunner.RunStep(session, 0).Status);
    }

    [Fact]
    public void FormatValue_examples()
    {
        Assert.Equal("2,345,678", Formatting.FormatValue(2345678.4));
        Assert.Equal("187.5", Formatting.FormatValue(187.4567));
        Assert.Equal("9.807", Formatting.FormatValue(9.80665));
        Assert.Equal("1.000", Formatting.FormatValue(1.0));
        Assert.Equal("0.04877", Formatting.FormatValue(0.048765));
        Assert.Equal("12,000", Formatting.FormatValue(12000));
        Assert.Equal("Yes", Formatting.FormatValue(true));
        Assert.Equal("", Formatting.FormatValue(null));
    }

    // ================================================================= exports
    private static readonly Status[] AllStatuses = { Status.Pass, Status.Note, Status.Warn, Status.Fail, Status.Block };

    /// <summary>Made-up results, one of each status, with a wide detail table.</summary>
    private static List<StepResult> MakeResults()
    {
        List<StepResult> results = new();
        foreach (Status status in AllStatuses)
        {
            string word = StatusText.Upper(status);
            StepResult result = new($"Step {word} - check [x/y]?");       // illegal sheet characters on purpose
            result.AddLine("Period T", 0.8123, "s", "<= 1.3·Ta", status);
            result.AddMessage(status, $"Message: δmax/δavg ≤ 1.2 ({word})");
            List<string> headers = new();
            List<object?> row = new();
            for (int number = 0; number < 15; number++)
            {
                headers.Add($"Column {number}");
                row.Add(number * 1.5);
            }
            result.AddTable("Wide table", headers, new List<List<object?>> { row, row });
            result.UsedTable("Story Drifts");
            results.Add(result);
        }
        results.Add(null!);       // a step that has not run (session.Results can hold null): must be skipped
        return results;
    }

    /// <summary>Every cell text of one sheet.</summary>
    private static List<string> AllTexts(IXLWorksheet sheet)
    {
        List<string> texts = new();
        foreach (IXLCell cell in sheet.CellsUsed())
        {
            texts.Add(cell.GetString());
        }
        return texts;
    }

    [Fact]
    public void Excel_export_has_summary_with_statuses()
    {
        string path = TempPath("checks.xlsx");
        ExcelExport.Write(MakeResults(), "Fake model", path, null);
        Assert.True(File.Exists(path));
        using XLWorkbook workbook = new(path);
        List<string> sheetNames = workbook.Worksheets.Select(sheet => sheet.Name).ToList();
        Assert.Equal("Summary", sheetNames[0]);
        Assert.Equal(6, sheetNames.Count);                       // Summary + 5 steps
        List<string> summaryTexts = AllTexts(workbook.Worksheet("Summary"));
        foreach (Status status in AllStatuses)
        {
            Assert.Contains(StatusText.Upper(status), summaryTexts);
        }
        foreach (string sheetName in sheetNames)
        {
            Assert.True(sheetName.Length <= 31);
            Assert.DoesNotContain("[", sheetName);
            Assert.DoesNotContain("?", sheetName);
            Assert.DoesNotContain("/", sheetName);
        }
    }

    [Fact]
    public void Excel_status_cells_are_coloured_and_numbers_stay_numbers()
    {
        string path = TempPath("checks.xlsx");
        ExcelExport.Write(MakeResults(), "Fake model", path, null);
        using XLWorkbook workbook = new(path);
        IXLWorksheet summary = workbook.Worksheet("Summary");
        Assert.Equal("BLOCK", summary.Cell("B4").GetString());                     // overall status
        Assert.Equal(XLColor.FromHtml("#C00000"), summary.Cell("B4").Style.Fill.BackgroundColor);
        IXLWorksheet firstStep = workbook.Worksheet(2);
        Assert.Equal(0.8123, firstStep.Cell(5, 2).Value.GetNumber());               // the line value, as a number
    }

    [Fact]
    public void SafeSheetName_is_short_and_unique()
    {
        List<string> used = new();
        string first = ExcelExport.SafeSheetName("Load Pattern Definitions - Auto Seismic - UBC 97", used);
        used.Add(first);
        string second = ExcelExport.SafeSheetName("Load Pattern Definitions - Auto Seismic - UBC 97", used);
        Assert.True(first.Length <= 31);
        Assert.True(second.Length <= 31);
        Assert.NotEqual(first, second);
    }

    [Fact]
    public void Excel_export_has_inputs_block()
    {
        string path = TempPath("checks.xlsx");
        UserInputs userInputs = new() { WallCrackingStress_kPa = 3000.0, SeismicZone = 4 };
        ExcelExport.Write(MakeResults(), "Fake model", path, userInputs);
        using XLWorkbook workbook = new(path);
        IXLWorksheet summary = workbook.Worksheet("Summary");
        Dictionary<string, IXLCell> valueByName = new();
        foreach (IXLRow row in summary.RowsUsed())
        {
            valueByName[row.Cell(1).GetString()] = row.Cell(2);
        }
        Assert.True(valueByName.ContainsKey("Inputs"));
        Assert.True(valueByName["Inputs"].IsEmpty());
        Assert.Equal(3000.0, valueByName["WallCrackingStress_kPa"].Value.GetNumber());
        Assert.Equal(4.0, valueByName["SeismicZone"].Value.GetNumber());
    }

    [Fact]
    public void Pdf_export_with_inputs_writes_a_pdf()
    {
        string path = TempPath("checks.pdf");
        PdfExport.Write(MakeResults(), "Fake model", path, new UserInputs { SeismicZone = 4 });
        Assert.Equal("%PDF", ReadFirstFourCharacters(path));
    }

    [Fact]
    public void Pdf_export_writes_a_pdf()
    {
        string path = TempPath("checks.pdf");
        PdfExport.Write(MakeResults(), "Fake model", path, null);
        Assert.True(File.Exists(path));
        Assert.Equal("%PDF", ReadFirstFourCharacters(path));
    }

    [Fact]
    public void Pdf_export_with_no_results_still_writes_a_pdf()
    {
        string path = TempPath("empty.pdf");
        PdfExport.Write(new List<StepResult>(), "Fake model", path, null);
        Assert.Equal("%PDF", ReadFirstFourCharacters(path));
    }

    private static string ReadFirstFourCharacters(string path)
    {
        byte[] bytes = File.ReadAllBytes(path);
        return System.Text.Encoding.ASCII.GetString(bytes, 0, 4);
    }

    [Fact]
    public void Raw_tables_can_be_read_back_offline()
    {
        string path = TempPath("tables.xlsx");
        List<StepResult> results = MakeResults();
        Assert.Equal(new List<string> { "Story Drifts" }, RawTablesExport.TablesUsedBy(results));
        RawTablesExport.Write(StoryDriftModel(), results, path);

        OfflineModel offline = new(path);                         // the file must work offline
        List<Row>? rows = offline.ReadRaw("Story Drifts");
        Assert.NotNull(rows);
        Assert.Equal(2, rows!.Count);
        Assert.Equal("L2", rows[0].Get("Story"));
        Assert.Equal("0.0009", rows[1].Get("Drift"));
    }

    [Fact]
    public void Raw_tables_keep_text_that_only_looks_like_a_number()
    {
        // "001" and "1.0" must come back exactly as ETABS wrote them (not as "1").
        List<Row> rows = TestRows.Make(new[] { "Story", "Value" }, new object?[] { "001", "1.0" });
        FakeModel model = new(new Dictionary<string, List<Row>> { ["Story Definitions"] = rows });
        StepResult result = new("0 - A");
        result.UsedTable("Story Definitions");
        string path = TempPath("tables.xlsx");
        RawTablesExport.Write(model, new List<StepResult> { result }, path);

        List<Row> readBack = new OfflineModel(path).ReadRaw("Story Definitions")!;
        Assert.Equal("001", readBack[0].Get("Story"));
        Assert.Equal("1.0", readBack[0].Get("Value"));
    }

    [Fact]
    public void Raw_tables_with_no_steps_run_writes_a_note()
    {
        string path = TempPath("tables.xlsx");
        RawTablesExport.Write(StoryDriftModel(), new List<StepResult>(), path);
        using XLWorkbook workbook = new(path);
        Assert.Equal("No tables", workbook.Worksheet(1).Name);
    }
}
