// TestCollections.cs - a group of tests that must NOT run at the same time as other tests.
//
// Used by: LogTests.cs and one test in EtabsTablesTests.cs.
//
// Why: xUnit runs test classes in parallel to save time. A few tests change something that
// every test shares - the console, the log file, or a list in Settings. Those tests carry
//     [Collection(TestCollections.Alone)]
// and xUnit then runs them on their own, after the other tests, one at a time.

namespace SeismicWizard.Tests;

public static class TestCollections
{
    public const string Alone = "Runs alone (changes shared things)";
}

[CollectionDefinition(TestCollections.Alone, DisableParallelization = true)]
public class RunsAloneCollection
{
}
