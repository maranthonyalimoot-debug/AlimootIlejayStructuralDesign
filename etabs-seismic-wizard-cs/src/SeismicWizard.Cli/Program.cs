// Program.cs - the command-line runner. Runs every step on tables exported from ETABS, prints the
// status of each step and (with --out) writes the Excel, PDF and raw-table reports.
//
// Used by: you, from a terminal / command prompt (port of main.py --offline ... --batch):
//
//     dotnet run --project src/SeismicWizard.Cli -- --offline tables.xlsx
//     dotnet run --project src/SeismicWizard.Cli -- --offline tables.xlsx --out reports
//     dotnet run --project src/SeismicWizard.Cli -- --offline my_folder --out reports
//
// --offline takes one .xlsx file or a folder of .xlsx files (see OfflineModel.cs).
// The steps run until the first BLOCK (WizardRunner.RunAllUntilBlock).
// The log (log/wizard_log.txt) is next to the program (see Settings.LogFile); the terminal only
// shows the important lines.
// Live ETABS is NOT used here: that is the Windows app.
//
// Exit codes: 0 = ran (whatever the check results), 1 = could not open the model or write a
// report, 2 = wrong command line.

using SeismicWizard.Exports;

namespace SeismicWizard.Cli;

/// <summary>What the user typed after the program name.</summary>
public class CommandLineOptions
{
    public string? OfflinePath { get; set; }
    public string? OutFolder { get; set; }
    public bool ShowHelp { get; set; }
    public string? Error { get; set; }          // not null = the command line is wrong
}

public static class Program
{
    public static int Main(string[] arguments)
    {
        Console.OutputEncoding = System.Text.Encoding.UTF8;    // so ✓ ✗ ■ show in the Windows console
        NumberFormat.UseInvariant();                            // 0.025, never "0,025" (see NumberFormat.cs)

        CommandLineOptions options = ReadCommandLine(arguments);
        if (options.ShowHelp)
        {
            PrintUsage();
            return 0;
        }
        if (options.Error != null)
        {
            Console.WriteLine(options.Error);
            Console.WriteLine();
            PrintUsage();
            return 2;
        }

        string offlinePath = Path.GetFullPath(options.OfflinePath!);
        string? outFolder = options.OutFolder == null ? null : Path.GetFullPath(options.OutFolder);
        Log.StartNew(offlinePath);
        return RunBatch(offlinePath, outFolder);
    }

    // ================================================================= command line
    public static CommandLineOptions ReadCommandLine(string[] arguments)
    {
        CommandLineOptions options = new();
        for (int index = 0; index < arguments.Length; index++)
        {
            string argument = arguments[index];
            if (argument == "--help" || argument == "-h")
            {
                options.ShowHelp = true;
            }
            else if (argument == "--batch")
            {
                // Accepted so the same commands as the Python version work. This program always
                // runs without a window.
            }
            else if (argument == "--offline" || argument == "--out")
            {
                if (index + 1 >= arguments.Length)
                {
                    options.Error = $"{argument} needs a path after it.";
                    return options;
                }
                index++;
                if (argument == "--offline")
                {
                    options.OfflinePath = arguments[index];
                }
                else
                {
                    options.OutFolder = arguments[index];
                }
            }
            else
            {
                options.Error = $"Unknown argument: {argument}";
                return options;
            }
        }
        if (!options.ShowHelp && options.OfflinePath == null)
        {
            options.Error = "--offline <file or folder> is needed (live ETABS is only used by the Windows app).";
        }
        return options;
    }

    private static void PrintUsage()
    {
        Console.WriteLine("ETABS Helper for NSCP 2015 - Seismic: step-by-step seismic checks (no window).");
        Console.WriteLine();
        Console.WriteLine("Usage:");
        Console.WriteLine("    SeismicWizard.Cli --offline PATH [--out FOLDER]");
        Console.WriteLine();
        Console.WriteLine("    --offline PATH   tables exported from ETABS: one .xlsx file or a folder of .xlsx files");
        Console.WriteLine("    --out FOLDER     also write the Excel report, the PDF report and the ETABS tables used");
        Console.WriteLine("    --help           show this text");
        Console.WriteLine();
        Console.WriteLine("Example:");
        Console.WriteLine("    dotnet run --project src/SeismicWizard.Cli -- --offline tables.xlsx --out reports");
    }

    // ================================================================= running
    private static int RunBatch(string offlinePath, string? outFolder)
    {
        OfflineModel? model = OpenModel(offlinePath);
        if (model == null)
        {
            return 1;
        }
        try
        {
            Session session = WizardRunner.NewSession(model, new UserInputs());
            WizardRunner.RunAllUntilBlock(session);
            PrintSummary(session);
            if (outFolder == null)
            {
                Console.WriteLine("Add --out FOLDER to write the Excel and PDF reports.");
                return 0;
            }
            return WriteAllReports(session, outFolder);
        }
        finally
        {
            model.Close();
        }
    }

    /// <summary>The offline model, or null (with a clear message) when the path is wrong.</summary>
    private static OfflineModel? OpenModel(string offlinePath)
    {
        if (!File.Exists(offlinePath) && !Directory.Exists(offlinePath))
        {
            Log.Write($"Could not open the model: no file or folder '{offlinePath}'.", show: true);
            Console.WriteLine("Check the --offline path: it must be an .xlsx file exported from ETABS " +
                              "(File > Export > ETABS Tables to Excel) or a folder with such files.");
            return null;
        }
        OfflineModel model;
        try
        {
            model = new OfflineModel(offlinePath);
        }
        catch (Exception error)
        {
            Log.Write($"Could not open the model: {error.Message}", show: true);
            Console.WriteLine("Is the file an Excel .xlsx file, and is it closed in Excel?");
            return null;
        }
        if (model.AvailableTableNames().Count == 0)
        {
            Console.WriteLine($"Warning: no ETABS tables found in '{offlinePath}'. Each sheet must have " +
                              "\"TABLE:  table name\" in cell A1 (the layout of ETABS Export to Excel).");
        }
        return model;
    }

    private static void PrintSummary(Session session)
    {
        List<StepResult> results = WizardRunner.ResultsThatRan(session);
        string line = new('=', 100);
        Console.WriteLine();
        Console.WriteLine(line);
        Console.WriteLine($"Model: {session.Model.Name}");
        Console.WriteLine($"Overall status: {WizardRunner.OverallStatus(results)}");
        Console.WriteLine(new string('-', 100));
        Console.WriteLine(WizardRunner.StatusSummaryText(session));
        Console.WriteLine(line);
    }

    /// <summary>Excel + PDF + raw tables, named "<model>_<date>_...". Returns the exit code.</summary>
    private static int WriteAllReports(Session session, string outFolder)
    {
        List<StepResult> results = WizardRunner.ResultsThatRan(session);
        string modelName = session.Model.Name;
        string stem = Path.Combine(outFolder, WizardRunner.ReportFileStem(modelName));
        UserInputs userInputs = session.Shared.UserInputs;
        try
        {
            ExcelExport.Write(results, modelName, stem + "_seismic_checks.xlsx", userInputs);
            PdfExport.Write(results, modelName, stem + "_seismic_checks.pdf", userInputs);
            RawTablesExport.Write(session.Model, results, stem + "_etabs_tables_used.xlsx");
        }
        catch (IOException error)
        {
            Log.Write($"Could not write the reports: {error.Message}", show: true);
            Console.WriteLine("Is one of the report files still open (in Excel or a PDF viewer)? Close it and run again.");
            return 1;
        }
        return 0;
    }
}
