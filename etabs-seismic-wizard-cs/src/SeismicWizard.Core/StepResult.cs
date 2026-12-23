// StepResult.cs - the box every step puts its answer in.
//
// Every step's Run() returns one StepResult. The window shows it, and the Excel/PDF exports print
// it. A step never draws on the screen or writes files itself.
//
// Status words, from best to worst:
//     Pass   check is satisfied
//     Note   information for the engineer (engineering judgment, nothing wrong)
//     Warn   something to look at, you can continue
//     Fail   code check not met (shown red in the report), you can continue
//     Block  you must fix the model in ETABS and press Re-check before going on

namespace SeismicWizard;

/// <summary>Best to worst. The order matters: a bigger number is worse.</summary>
public enum Status
{
    Pass = 0,
    Note = 1,
    Warn = 2,
    Fail = 3,
    Block = 4,
}

public static class StatusText
{
    /// <summary>"PASS", "NOTE", ... as shown in the window and the reports.</summary>
    public static string Upper(Status status) => status.ToString().ToUpperInvariant();

    /// <summary>Whichever of the two statuses is worse. Worst(Pass, Warn) -> Warn.</summary>
    public static Status Worst(Status a, Status b) => a >= b ? a : b;
}

/// <summary>One key result, e.g. "Sum UX = 0.981 (>= 0.90) PASS".</summary>
public record ResultLine(string Label, object? Value, string Unit, string Limit, Status Status);

/// <summary>A sentence for the engineer.</summary>
public record StepMessage(Status Status, string Text);

/// <summary>A detail table. Each row has as many cells as there are headers.</summary>
public record DetailTable(string Title, List<string> Headers, List<List<object?>> Rows);

public class StepResult
{
    public string Title { get; }                              // e.g. "2 - Modal Results"
    public Status Status { get; private set; } = Status.Pass; // gets worse when a worse line/message is added
    public List<ResultLine> Lines { get; } = new();
    public List<StepMessage> Messages { get; } = new();
    public List<DetailTable> Tables { get; } = new();
    public List<string> TablesUsed { get; } = new();          // ETABS tables read (for "export raw tables")

    public StepResult(string title)
    {
        Title = title;
    }

    /// <summary>One result line, e.g. AddLine("Sum UX", 0.981, "", ">= 0.90", Status.Pass).</summary>
    public void AddLine(string label, object? value, string unit = "", string limit = "", Status status = Status.Pass)
    {
        Lines.Add(new ResultLine(label, value, unit, limit, status));
        Status = StatusText.Worst(Status, status);
    }

    /// <summary>A sentence for the engineer, e.g. AddMessage(Status.Warn, "Mode 1 is torsional.").</summary>
    public void AddMessage(Status status, string text)
    {
        Messages.Add(new StepMessage(status, text));
        Status = StatusText.Worst(Status, status);
    }

    /// <summary>A detail table. rows = list of rows, each a list of cells (same count as headers).</summary>
    public void AddTable(string title, List<string> headers, List<List<object?>> rows)
    {
        Tables.Add(new DetailTable(title, headers, rows));
    }

    /// <summary>Remember that this step read an ETABS table.</summary>
    public void UsedTable(string tableName)
    {
        if (!TablesUsed.Contains(tableName))
        {
            TablesUsed.Add(tableName);
        }
    }

    /// <summary>False only for Block. Fail still lets you go on (it is shown red in the report).</summary>
    public bool CanContinue() => Status != Status.Block;

    public override string ToString() => $"<StepResult '{Title}' {StatusText.Upper(Status)}, {Lines.Count} lines>";
}
