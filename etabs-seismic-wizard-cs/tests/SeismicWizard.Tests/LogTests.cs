// LogTests.cs - tests for Log.cs. Port of tests/test_log_file.py.
//
// The log file is Settings.LogFile (log\wizard_log.txt next to the test program, in bin\...).
// These tests run alone (see TestCollections.cs): they redirect the console and start a new log,
// which would mix with other tests' log lines if they ran at the same time.
// Each test writes a unique text (with a Guid) so it finds its own lines.

namespace SeismicWizard.Tests;

[Collection(TestCollections.Alone)]
public class LogTests
{
    private static string ReadLog() => File.ReadAllText(Settings.LogFile);

    private static string Unique(string text) => $"{text} {Guid.NewGuid():N}";

    [Fact]
    public void Log_goes_to_file_only_by_default()
    {
        string quiet = Unique("quiet line");
        string loud = Unique("loud line");
        TextWriter oldConsole = Console.Out;
        StringWriter printed = new();
        Console.SetOut(printed);
        try
        {
            Log.Write(quiet);
            Log.Write(loud, show: true);
        }
        finally
        {
            Console.SetOut(oldConsole);
        }
        Assert.DoesNotContain(quiet, printed.ToString());
        Assert.Contains(loud, printed.ToString());
        string text = ReadLog();
        Assert.Contains(quiet, text);
        Assert.Contains(loud, text);
    }

    [Fact]
    public void StartNew_keeps_the_previous_log()
    {
        string firstRun = Unique("first run");
        Log.Write(firstRun);
        Log.StartNew("my_model.xlsx");
        Assert.True(File.Exists(Log.PreviousLogPath()));
        Assert.Contains(firstRun, File.ReadAllText(Log.PreviousLogPath()));
        string text = ReadLog();
        Assert.DoesNotContain(firstRun, text);
        Assert.Contains("Model: my_model.xlsx", text);
        Assert.Contains(".NET", text);
    }

    [Fact]
    public void Log_is_next_to_the_program()
    {
        // Python checked that the tests log into a temporary folder. In C# Settings.LogFile cannot
        // be changed, so we check it is in the program folder (bin\...), never in the source tree.
        Assert.StartsWith(AppContext.BaseDirectory, Settings.LogFile);
        Assert.Equal("wizard_log.txt", Path.GetFileName(Settings.LogFile));
    }
}
