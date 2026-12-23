// Log.cs - write what the program does to log\wizard_log.txt.
//
//     Log.Write("Read table 'Story Drifts': 120 rows");              -> log file only (normal case)
//     Log.Write("Running step 3 - Seismic Parameters", show: true);  -> log file AND the console
//
// When a number looks wrong, open the log to see which table it came from.
// At the start the program calls Log.StartNew(modelName): the old log is renamed to
// wizard_log_previous.txt (so you still have the last run) and a new log starts with a header.

namespace SeismicWizard;

public static class Log
{
    /// <summary>Add one line (with the time in front) to the log file. show = also print it.</summary>
    public static void Write(string text, bool show = false)
    {
        string line = $"{DateTime.Now:HH:mm:ss}  {text}";
        if (show)
        {
            Console.WriteLine(line);
        }
        AppendToFile(line);
    }

    /// <summary>Where the log of the last run is kept: log\wizard_log_previous.txt.</summary>
    public static string PreviousLogPath()
    {
        return Path.Combine(Path.GetDirectoryName(Settings.LogFile)!, "wizard_log_previous.txt");
    }

    /// <summary>Keep the old log as wizard_log_previous.txt and start a new log with a header.</summary>
    public static void StartNew(string modelName)
    {
        try
        {
            Directory.CreateDirectory(Path.GetDirectoryName(Settings.LogFile)!);
            if (File.Exists(Settings.LogFile))
            {
                File.Move(Settings.LogFile, PreviousLogPath(), overwrite: true);
            }
        }
        catch (IOException)
        {
            // never stop the program just because the log could not be moved
        }
        AppendToFile(new string('=', 80));
        AppendToFile($"ETABS Seismic Wizard log, started {DateTime.Now:yyyy-MM-dd HH:mm:ss}");
        AppendToFile($".NET {Environment.Version}");
        AppendToFile($"Model: {modelName}");
        AppendToFile(new string('=', 80));
    }

    private static void AppendToFile(string line)
    {
        try
        {
            Directory.CreateDirectory(Path.GetDirectoryName(Settings.LogFile)!);
            File.AppendAllText(Settings.LogFile, line + Environment.NewLine);
        }
        catch (IOException)
        {
            // never stop the program just because the log could not be written
        }
        catch (UnauthorizedAccessException)
        {
        }
    }
}
