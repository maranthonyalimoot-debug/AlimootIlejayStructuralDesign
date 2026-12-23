// WizardRunner.cs - runs the steps in order. This is the "brain" of the window, without buttons.
//
// Why a separate file: you can run and test the whole wizard without opening a window.
//
//     Session session = WizardRunner.NewSession(model, new UserInputs());
//     StepResult result = WizardRunner.RunStep(session, 0);      // step 0 (Preflight)
//     if (WizardRunner.CanGoTo(session, 1)) WizardRunner.RunStep(session, 1);
//
// Before a step runs, RunStep:
//     1. checks every Needs value is in Shared (not null). If one is missing: BLOCK "Run step N first".
//     2. sets every Writes value back to null, so an old value can never be used by mistake.
//     3. runs the step. Any crash becomes a BLOCK result instead of closing the program.

using System.Reflection;

namespace SeismicWizard;

/// <summary>One run of the wizard on one model.</summary>
public class Session
{
    public IModel Model { get; }
    public Shared Shared { get; set; }
    public List<IStep> Steps { get; }
    public StepResult?[] Results { get; }          // one per step, null = not run yet

    public Session(IModel model, UserInputs userInputs, List<IStep> steps)
    {
        Model = model;
        Shared = new Shared { UserInputs = userInputs };
        Steps = steps;
        Results = new StepResult?[steps.Count];
    }
}

public static class WizardRunner
{
    // ================================================================= starting a session
    /// <summary>Start a fresh session. `steps` is only given by tests; normally it is StepList.All().</summary>
    public static Session NewSession(IModel model, UserInputs userInputs, List<IStep>? steps = null)
    {
        Session session = new(model, userInputs, steps ?? StepList.All());
        Log.Write($"New session for model '{model.Name}' with {session.Steps.Count} steps");
        return session;
    }

    public static string StepTitle(Session session, int index) => session.Steps[index].Title;

    // ================================================================= Needs / Writes
    /// <summary>The Shared property with this name. A wrong name is a programming error.</summary>
    private static PropertyInfo SharedProperty(string name)
    {
        PropertyInfo? property = typeof(Shared).GetProperty(name);
        if (property == null)
        {
            throw new InvalidOperationException($"Shared has no property '{name}'. Check the step's Needs / Writes.");
        }
        return property;
    }

    /// <summary>True if Shared has a value (not null) in this property.</summary>
    public static bool HasValue(Shared shared, string name) => SharedProperty(name).GetValue(shared) != null;

    /// <summary>Index of the first step whose Writes has `name`, or -1.</summary>
    private static int StepThatWrites(Session session, string name)
    {
        for (int index = 0; index < session.Steps.Count; index++)
        {
            if (session.Steps[index].Writes.Contains(name))
            {
                return index;
            }
        }
        return -1;
    }

    /// <summary>null if every Needs value of step `index` is there, else a friendly BLOCK message.</summary>
    private static string? MissingNeedsMessage(Session session, int index)
    {
        List<string> missing = new();
        foreach (string name in session.Steps[index].Needs)
        {
            if (!HasValue(session.Shared, name))
            {
                missing.Add(name);
            }
        }
        if (missing.Count == 0)
        {
            return null;
        }
        int writerIndex = StepThatWrites(session, missing[0]);
        if (writerIndex < 0)
        {
            return $"Step {index} needs values that are not there yet: {string.Join(", ", missing)}. " +
                   "Run the earlier steps first (Re-check from step 0).";
        }
        return $"Run step {writerIndex} first: missing {string.Join(", ", missing)}. " +
               $"Go back to step {writerIndex}, fix what it reports, then press Re-check.";
    }

    /// <summary>Set the Writes values of step `index` back to null (old values must not be reused).</summary>
    private static void ForgetValuesWrittenBy(Session session, int index)
    {
        foreach (string name in session.Steps[index].Writes)
        {
            SharedProperty(name).SetValue(session.Shared, null);
        }
    }

    // ================================================================= running steps
    private static StepResult BlockResult(string title, string message)
    {
        StepResult result = new(title);
        result.AddMessage(Status.Block, message);
        return result;
    }

    private static StepResult RunOneStepSafely(Session session, int index)
    {
        IStep step = session.Steps[index];
        try
        {
            return step.Run(session.Model, session.Shared);
        }
        catch (TableMissingException error)
        {
            Log.Write($"Step {index}: table missing: {error.Message}");
            return BlockResult(step.Title, error.Message);
        }
        catch (Exception error)
        {
            Log.Write($"Step {index} crashed: {error.Message}", show: true);
            Log.Write(error.ToString(), show: true);
            return BlockResult(step.Title, $"Unexpected error in step {index}: {error.Message}. See {Settings.LogFile}");
        }
    }

    /// <summary>
    /// Run one step and store its result. The results (and Shared values) of all LATER steps are
    /// cleared, because they were based on the old values.
    /// </summary>
    public static StepResult RunStep(Session session, int index)
    {
        string title = StepTitle(session, index);
        Log.Write($"--- Running step {index}: {title}", show: true);
        StepResult result;
        string? missingMessage = MissingNeedsMessage(session, index);
        if (missingMessage != null)
        {
            result = BlockResult(title, missingMessage);
        }
        else
        {
            ForgetValuesWrittenBy(session, index);
            result = RunOneStepSafely(session, index);
        }
        session.Results[index] = result;
        ClearResultsAfter(session, index);
        Log.Write($"Step {index} finished: {StatusText.Upper(result.Status)}", show: true);
        return result;
    }

    private static void ClearResultsAfter(Session session, int index)
    {
        for (int later = index + 1; later < session.Results.Length; later++)
        {
            session.Results[later] = null;
            ForgetValuesWrittenBy(session, later);
        }
    }

    /// <summary>True if every step before `index` has been run and none of them is BLOCK.</summary>
    public static bool CanGoTo(Session session, int index)
    {
        for (int earlier = 0; earlier < index; earlier++)
        {
            StepResult? result = session.Results[earlier];
            if (result == null || result.Status == Status.Block)
            {
                return false;
            }
        }
        return true;
    }

    /// <summary>Run the steps from `startIndex` to the end, stopping after the first BLOCK.
    /// Returns the index of the last step that was run (or -1 if none could run).</summary>
    public static int RunAllUntilBlock(Session session, int startIndex = 0)
    {
        int lastRun = -1;
        for (int index = startIndex; index < session.Steps.Count; index++)
        {
            if (!CanGoTo(session, index))
            {
                break;
            }
            StepResult result = RunStep(session, index);
            lastRun = index;
            if (result.Status == Status.Block)
            {
                break;
            }
        }
        return lastRun;
    }

    /// <summary>Use after you changed the model in ETABS and re-ran the analysis: clears the
    /// results from `index` on, then runs those steps again until a BLOCK.</summary>
    public static int RecheckFrom(Session session, int index)
    {
        Log.Write($"=== Re-check from step {index}", show: true);
        for (int later = index; later < session.Results.Length; later++)
        {
            session.Results[later] = null;
            ForgetValuesWrittenBy(session, later);
        }
        if (index == 0)
        {
            session.Shared = new Shared { UserInputs = session.Shared.UserInputs };   // start completely clean
        }
        return RunAllUntilBlock(session, index);
    }

    // ================================================================= summary helpers
    public static List<StepResult> ResultsThatRan(Session session)
    {
        List<StepResult> finished = new();
        foreach (StepResult? result in session.Results)
        {
            if (result != null)
            {
                finished.Add(result);
            }
        }
        return finished;
    }

    /// <summary>The worst status of all results, e.g. "WARN". "NOT RUN" if the list is empty.</summary>
    public static string OverallStatus(List<StepResult> results)
    {
        if (results.Count == 0)
        {
            return "NOT RUN";
        }
        Status status = Status.Pass;
        foreach (StepResult result in results)
        {
            status = StatusText.Worst(status, result.Status);
        }
        return StatusText.Upper(status);
    }

    /// <summary>The most important sentence of a result: the first message with the worst status.</summary>
    public static string KeyMessage(StepResult result)
    {
        foreach (StepMessage message in result.Messages)
        {
            if (message.Status == result.Status)
            {
                return message.Text;
            }
        }
        foreach (ResultLine line in result.Lines)
        {
            if (line.Status == result.Status && result.Status != Status.Pass)
            {
                return $"{line.Label}: {Formatting.FormatValue(line.Value)} {line.Unit}".Trim();
            }
        }
        return result.Messages.Count > 0 ? result.Messages[0].Text : "";
    }

    public static readonly Dictionary<string, string> StatusIcons = new()
    {
        ["PASS"] = "✓",
        ["NOTE"] = "i",
        ["WARN"] = "!",
        ["FAIL"] = "✗",
        ["BLOCK"] = "■",
        ["NOT RUN"] = "·",
    };

    /// <summary>A readable text table of every step and its status (used by --batch).</summary>
    public static string StatusSummaryText(Session session, int messageLength = 110)
    {
        int titleWidth = session.Steps.Max(step => step.Title.Length);
        List<string> lines = new();
        for (int index = 0; index < session.Steps.Count; index++)
        {
            string title = session.Steps[index].Title.PadRight(titleWidth);
            StepResult? result = session.Results[index];
            if (result == null)
            {
                lines.Add($"  {StatusIcons["NOT RUN"]}  {title}  not run");
                continue;
            }
            string statusWord = StatusText.Upper(result.Status);
            string message = KeyMessage(result);
            if (message.Length > messageLength)
            {
                message = message[..(messageLength - 3)] + "...";
            }
            lines.Add($"  {StatusIcons[statusWord]}  {title}  {statusWord,-6} {message}");
        }
        return string.Join(Environment.NewLine, lines);
    }

    /// <summary>A safe start for report file names: "C:\Jobs\My Model.EDB" -> "My_Model_EDB_20261221_1530".</summary>
    public static string ReportFileStem(string modelName)
    {
        string safe = "";
        foreach (char character in Path.GetFileName(modelName))
        {
            safe += char.IsLetterOrDigit(character) || character == '-' || character == '_' ? character : '_';
        }
        while (safe.Contains("__"))
        {
            safe = safe.Replace("__", "_");
        }
        safe = safe.Trim('_');
        if (safe.Length > 60)
        {
            safe = safe[..60];
        }
        return $"{safe}_{DateTime.Now:yyyyMMdd_HHmm}";
    }
}
