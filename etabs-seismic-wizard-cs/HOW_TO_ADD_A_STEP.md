# How to add a step (C# version)

A step is **one class in one file** in `src/SeismicWizard.Core/Steps/`. Every step file has the same
layout, in this order:

```csharp
// StepNN....cs - header comment: what it checks (with the code clause), ETABS tables read,
// Shared values read and written.

namespace SeismicWizard.Steps;

public class Step12StoryShearCheck : IStep
{
    public string Title => "12 - Story Shear Check";                    // shown in the window and reports
    public string[] Needs => new[] { nameof(Shared.Patterns), nameof(Shared.SeismicStories) };  // READS
    public string[] Writes => new[] { nameof(Shared.StoryShearProblems) };                       // WRITES

    public StepResult Run(IModel model, Shared shared)                  // Run() comes FIRST
    {
        ...
        return result;
    }

    // ----------------------------------------------------------------- helpers (below Run)
    private static void MyHelper(...) { ... }
}
```

The window, the Excel export, the PDF export and the command-line program all pick the new step
up automatically once it is in `StepList.cs`. You never touch `MainWindow.cs`.

---

## Step 1 – Copy an existing step file

Pick the step that is most like yours (for example `Step02Modal.cs`), copy it in the same folder
and rename the file **and** the class:

```
src/SeismicWizard.Core/Steps/Step12StoryShearCheck.cs      class Step12StoryShearCheck
```

Keep the `StepNN` start of the name so the files stay in order in the folder.

## Step 2 – Write the header comment, Needs and Writes first

At the top of the file say, in plain words:

- what the step checks, with the code clause,
- which ETABS tables it reads,
- which `Shared` values it **reads** and **writes**.

Then fill in the two lists, with `nameof(Shared.Something)` (the compiler then checks the name):

- `Needs` – the `Shared` values the step cannot work without. **You do not check them yourself:**
  `WizardRunner.RunStep` checks them before `Run()` is called. If one is still `null`, the step
  shows BLOCK "Run step N first: missing ...". Optional values (written only sometimes, such as
  `Shared.RedundancyRho`) are **not** put in `Needs`; read them with a null check.
- `Writes` – every `Shared` value your step sets. The runner sets these back to `null` just before
  the step runs (so an old value can never be used by mistake). Write **only** these values.

A new value needs a new property in `src/SeismicWizard.Core/Shared.cs`, in the section of your
step, with a `///` comment that says what it holds and its unit. Make it **nullable** (`?`):
`null` means "not there yet". Units go at the end of the name: `Hn_m`, `StoryMass_ton`.

```csharp
// ================================================================= step 12 story shear check
/// <summary>Stories where the story shear looks wrong (possible bad section cut), top first.</summary>
public List<string>? StoryShearProblems { get; set; }
```

## Step 3 – Write `Run(IModel model, Shared shared)`

Rules (the same for every step):

1. Read tables only with `EtabsTables.ReadTable(model, "Table Name", result)`. Passing `result`
   records the table name, so "Export ETABS tables used" includes it. If a needed table is
   missing, `ReadTable` throws `TableMissingException`; the runner turns that into a BLOCK with a
   clear message, so you do not need a try/catch.
2. For a table that is nice to have but not needed, use `required: false` (you get an empty list)
   and add a NOTE telling the engineer which table to export:
   `result.AddMessage(Status.Note, "Export table 'Story Forces' to run this check.");`
3. Pick rows with the shared helpers in `EtabsTables.cs`, not with your own loops:
   `SelectRows(rows, caseName: ..., story: ..., stepNumber: ..., location: ...)`,
   `LargestAbs(rows, "VX")`, `FindName`, `NameInList`, `ReadComboFactors`,
   `SectionCutProblems`, `EccentricityLabel`.
4. **Names are not case sensitive.** ETABS may write "specx" or "SpecX". Compare names with
   `EtabsTables.SameName(a, b)`, never with `==`. Dictionaries keyed by ETABS names are made with
   `EtabsTables.NewNameDictionary<T>()`.
5. Only use the **seismic stories** (`shared.SeismicStories`, top first) for seismic checks. A
   drift pattern may have its own story range (`shared.PatternStoryRange[pattern]`), for example
   ground to the lower roof only.
6. Read numbers with `EtabsTables.Number(row, "Column")` (or `ToNumber`). It gives `null` when the
   cell is blank: then give a WARN or BLOCK that names the story, table and column. Never use a
   silent 0.0.
7. Put every formula on its own line with the equation and clause in a comment, e.g.
   `double V = Cv * I * W / (R * T);   // NSCP Eq. 208-8 (UBC Eq. 30-4)`.
   Put code formulas in `Nscp2015.cs`.
8. Fill the `StepResult` with `AddLine`, `AddMessage` and `AddTable`. The status becomes the worst
   status you add, by itself.
9. Use `Log.Write("...")` for numbers you may want to trace later. They go to `log\wizard_log.txt`.
10. **Never change the ETABS model.** The tool only reads.
11. Keep methods short (about 30 lines), one job each. Explicit types (`List<Row> rows = ...`),
    no `var`, plain `foreach` loops.

Which status to use:

| Status | Use it when |
|--------|-------------|
| `Status.Pass`  | the check is satisfied |
| `Status.Note`  | information, or the engineer's judgment (nothing wrong) |
| `Status.Warn`  | something to look at; the engineer can continue |
| `Status.Fail`  | a code check is not met; shown red, but the engineer can continue |
| `Status.Block` | later steps would be meaningless until the model is fixed |

## Step 4 – Add it to `StepList.cs`

```csharp
return new List<IStep>
{
    new Step00Preflight(),
    ...
    new Step11LoadCombinations(),
    new Step12StoryShearCheck(),          // <- new
};
```

## Step 5 – Try it without ETABS

```
dotnet run --project src/SeismicWizard.Cli -- --offline C:\Jobs\my_exported_tables.xlsx --out C:\Jobs\reports
```

You see one line per step with its status. If your step crashes, the wizard does not stop: the
step shows **BLOCK** with "Unexpected error in step 12 ..." and the full error (with file and line
number) is in `log\wizard_log.txt`.

Or start the window offline: `dotnet run --project src/SeismicWizard.App -- --offline C:\Jobs\my_exported_tables.xlsx`.

## Step 6 – Add a test with made-up numbers

Make `tests/SeismicWizard.Tests/Step12StoryShearCheckTests.cs`. Use small numbers you can check by
hand (never real project numbers). Use the one pretend ETABS of all tests, `FakeModel`:

```csharp
using SeismicWizard.Steps;

namespace SeismicWizard.Tests;

public class Step12StoryShearCheckTests
{
    [Fact]
    public void Shear_that_gets_smaller_going_down_is_a_warning()
    {
        FakeModel model = new(new Dictionary<string, List<Row>>
        {
            ["Story Forces"] = TestRows.Make(
                new[] { "Story", "Output Case", "Step Number", "Location", "P", "VX" },
                new object?[] { "L2", "EX", 1, "Bottom", 0.0, 100.0 },
                new object?[] { "L1", "EX", 1, "Bottom", 0.0, 80.0 }),     // smaller than L2: suspicious
        });
        Shared shared = new()
        {
            Patterns = new Dictionary<string, string> { ["design_x"] = "EX" },
            SeismicStories = new List<string> { "L2", "L1" },
        };

        StepResult result = new Step12StoryShearCheck().Run(model, shared);

        Assert.Equal(Status.Warn, result.Status);
        Assert.Equal(new List<string> { "L1" }, shared.StoryShearProblems);
    }
}
```

Run all tests with `dotnet test tests/SeismicWizard.Tests`.

---

## Full example: `Step12StoryShearCheck.cs`

This made-up check warns when the story shear of the X seismic pattern gets **smaller** going down
the building (usually a sign of a bad section cut).

```csharp
// Step12StoryShearCheck.cs - STEP 12: story shear should not decrease going down.
//
// What it does
//     For the X seismic pattern (no eccentricity, step 1), lists the shear VX at the bottom of each
//     seismic story and WARNs where the shear is smaller than the story above
//     (EtabsTables.SectionCutProblems).
//
// ETABS tables read
//     "Story Forces" (optional: NOTE if it is not exported)
// Shared values read
//     Patterns          (step 0) real ETABS name of the X seismic pattern ("design_x")
//     SeismicStories    (step 0) story names in the seismic range, top first
// Shared values written
//     StoryShearProblems   story names with a possible bad section cut

namespace SeismicWizard.Steps;

public class Step12StoryShearCheck : IStep
{
    private const string StoryForcesTable = "Story Forces";

    public string Title => "12 - Story Shear Check";
    public string[] Needs => new[] { nameof(Shared.Patterns), nameof(Shared.SeismicStories) };
    public string[] Writes => new[] { nameof(Shared.StoryShearProblems) };

    public StepResult Run(IModel model, Shared shared)
    {
        StepResult result = new(Title);
        string patternX = shared.Patterns!["design_x"];          // e.g. "EX"
        List<string> stories = shared.SeismicStories!;

        List<Row> rows = EtabsTables.ReadTable(model, StoryForcesTable, result, required: false);
        if (rows.Count == 0)
        {
            result.AddMessage(Status.Note, $"Export table '{StoryForcesTable}' to run this check.");
            return result;
        }

        List<string> problems = EtabsTables.SectionCutProblems(rows, patternX, stories, "x");
        shared.StoryShearProblems = problems;
        ReportProblems(problems, patternX, result);
        AddShearTable(rows, patternX, stories, result);
        return result;
    }

    // ----------------------------------------------------------------- helpers
    /// <summary>One WARN per story with a possible bad section cut.</summary>
    private static void ReportProblems(List<string> problems, string patternName, StepResult result)
    {
        foreach (string story in problems)
        {
            result.AddMessage(Status.Warn, $"Story shear of '{patternName}' at {story} looks wrong (smaller " +
                                           "than the story above, or axial force in a lateral case). Check " +
                                           $"the section cut and diaphragm assignment at {story}.");
        }
        Status status = problems.Count == 0 ? Status.Pass : Status.Warn;
        result.AddLine("Stories with decreasing shear", problems.Count, "", "0", status);
    }

    /// <summary>Table: story, VX at the bottom of the story (no e).</summary>
    private static void AddShearTable(List<Row> rows, string patternName, List<string> stories, StepResult result)
    {
        List<List<object?>> tableRows = new();
        foreach (string story in stories)
        {
            List<Row> storyRows = EtabsTables.SelectRows(rows, caseName: patternName, story: story,
                                                         stepNumber: 1, location: "Bottom");
            double? shear_kN = EtabsTables.LargestAbs(storyRows, "VX");     // null if the story has no row
            Log.Write($"Step 12: {story} VX = {shear_kN} kN");
            tableRows.Add(new List<object?> { story, shear_kN });
        }
        result.AddTable("Story shear VX (bottom of story, no e)", new List<string> { "Story", "VX (kN)" }, tableRows);
    }
}
```

That is all. Run the command-line program or the window and the new step appears last in the
list, in the Excel workbook (its own sheet) and in the PDF (its own section).
