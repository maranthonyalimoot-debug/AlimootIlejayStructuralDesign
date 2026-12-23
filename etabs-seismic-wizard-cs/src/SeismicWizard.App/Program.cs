// Program.cs - START HERE. Opens the wizard window.
//
//     SeismicWizard.exe                          window, connected to the ETABS that is open
//     SeismicWizard.exe --offline tables.xlsx    window, using tables exported from ETABS
//     SeismicWizard.exe --offline my_folder      (a folder of .xlsx files works too)
//
// No window at all (batch, writes the reports): use the command-line program SeismicWizard.Cli.
//
// What happens:
//   1. A new log is started (log\wizard_log.txt next to the .exe).
//   2. The model is opened: live ETABS (EtabsModel) or exported tables (OfflineModel).
//      If live ETABS cannot be reached, a dialog explains why and offers to open an Excel export.
//   3. The window is shown. When you close it, the model is closed (ETABS gets its units back).
// Any unexpected error shows a friendly dialog that points at the log file.

namespace SeismicWizard.App;

public static class Program
{
    private const string WindowTitle = "ETABS Helper for NSCP 2015 – Seismic";

    // Shown when this .exe was built on a computer without ETABSv1.dll (see SeismicWizard.App.csproj).
    private const string NoEtabsApiMessage =
        "ETABSv1.dll was not found at build time: offline mode only.\n\n" +
        "To connect to ETABS, build the program on a computer with ETABS installed " +
        "(see README.md, \"Where ETABSv1.dll comes from\").";

    [STAThread]
    public static int Main(string[] args)
    {
        Application.EnableVisualStyles();
        Application.SetCompatibleTextRenderingDefault(false);
        Application.SetHighDpiMode(HighDpiMode.SystemAware);
        CatchUnexpectedErrors();
        NumberFormat.UseInvariant();          // 0.025, never "0,025" on a PC with other regional settings

        string? offlinePath = ReadOfflinePath(args);
        if (offlinePath == null && args.Length > 0)
        {
            ShowUsage();
            return 2;
        }
        Log.StartNew(offlinePath ?? "live ETABS");

        IModel? model = OpenModel(offlinePath);
        if (model == null)
        {
            return 1;                                // the user was told why; nothing to close
        }
        Log.Write($"Model opened: {model.Name}", show: true);

        try
        {
            Session session = WizardRunner.NewSession(model, new UserInputs());
            Application.Run(new MainWindow(session));
        }
        finally
        {
            model.Close();                           // always give ETABS its own units back
        }
        return 0;
    }

    // ================================================================= command line
    /// <summary>The full path after "--offline", or null when the program was started without it
    /// (or with something it does not understand).</summary>
    private static string? ReadOfflinePath(string[] args)
    {
        if (args.Length == 2 && string.Equals(args[0], "--offline", StringComparison.OrdinalIgnoreCase))
        {
            return Path.GetFullPath(args[1]);
        }
        return null;
    }

    private static void ShowUsage()
    {
        MessageBox.Show(
            "Start the program without anything after its name to connect to ETABS, or with\n\n" +
            "    SeismicWizard.exe --offline tables.xlsx\n\n" +
            "to use tables exported from ETABS (an .xlsx file or a folder of .xlsx files).",
            WindowTitle, MessageBoxButtons.OK, MessageBoxIcon.Information);
    }

    // ================================================================= opening the model
    /// <summary>The offline tables if a path was given, otherwise live ETABS. If live ETABS fails, the
    /// user may pick an Excel export instead. null = nothing could be opened (the user was told).</summary>
    private static IModel? OpenModel(string? offlinePath)
    {
        if (offlinePath != null)
        {
            return OpenOffline(offlinePath);
        }
        try
        {
            return ConnectToLiveEtabs();
        }
        catch (Exception error)
        {
            Log.Write($"Could not connect to ETABS: {error.Message}", show: true);
            Log.Write(error.ToString());
            return OfferOfflineInstead(error.Message);
        }
    }

    private static IModel ConnectToLiveEtabs()
    {
#if HAS_ETABS_API
        return new EtabsModel();
#else
        throw new InvalidOperationException(NoEtabsApiMessage);
#endif
    }

    /// <summary>Explain why ETABS could not be reached and ask: open tables exported to Excel instead?</summary>
    private static IModel? OfferOfflineInstead(string reason)
    {
        DialogResult answer = MessageBox.Show(
            $"Could not connect to ETABS:\n\n{reason}\n\n" +
            "Open ETABS v23 with your analysed model and start this program again.\n\n" +
            "Or: do you want to open tables exported from ETABS to Excel instead (offline)?",
            WindowTitle, MessageBoxButtons.YesNo, MessageBoxIcon.Warning);
        if (answer != DialogResult.Yes)
        {
            return null;
        }
        string? path = AskForExcelExport();
        if (path == null)
        {
            return null;                             // the user pressed Cancel
        }
        return OpenOffline(path);
    }

    private static string? AskForExcelExport()
    {
        using OpenFileDialog dialog = new();
        dialog.Title = "Open tables exported from ETABS (File > Export > ETABS Tables to Excel)";
        dialog.Filter = "Excel workbook (*.xlsx)|*.xlsx";
        if (dialog.ShowDialog() != DialogResult.OK)
        {
            return null;
        }
        return dialog.FileName;
    }

    private static IModel? OpenOffline(string path)
    {
        try
        {
            return new OfflineModel(path);
        }
        catch (Exception error)
        {
            Log.Write($"Could not open the offline tables: {error.Message}", show: true);
            Log.Write(error.ToString());
            MessageBox.Show($"Could not open the tables exported from ETABS:\n\n{error.Message}\n\n" +
                            "Check the path, close the file if it is open in Excel, and try again.",
                            WindowTitle, MessageBoxButtons.OK, MessageBoxIcon.Error);
            return null;
        }
    }

    // ================================================================= unexpected errors
    /// <summary>A bug anywhere in the window should not just close the program: show what happened
    /// and where the details are. (A crash INSIDE a step is already caught by WizardRunner.)</summary>
    private static void CatchUnexpectedErrors()
    {
        Application.SetUnhandledExceptionMode(UnhandledExceptionMode.CatchException);
        Application.ThreadException += (sender, eventArgs) => ShowUnexpectedError(eventArgs.Exception);
        AppDomain.CurrentDomain.UnhandledException += (sender, eventArgs) =>
        {
            if (eventArgs.ExceptionObject is Exception error)
            {
                ShowUnexpectedError(error);
            }
        };
    }

    private static void ShowUnexpectedError(Exception error)
    {
        Log.Write($"Unexpected error: {error.Message}", show: true);
        Log.Write(error.ToString());
        Cursor.Current = Cursors.Default;
        MessageBox.Show($"Something went wrong:\n\n{error.Message}\n\n" +
                        $"The full details are in the log file:\n{Settings.LogFile}\n\n" +
                        "You can keep working; if the window looks wrong, close the program and start it again.",
                        WindowTitle, MessageBoxButtons.OK, MessageBoxIcon.Error);
    }
}
