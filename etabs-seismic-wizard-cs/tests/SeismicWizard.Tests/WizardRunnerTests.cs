// WizardRunnerTests.cs - the Needs / Writes rules of WizardRunner, with tiny made-up steps.

namespace SeismicWizard.Tests;

public class WizardRunnerTests
{
    private class WritesHeight : IStep
    {
        public string Title => "A - writes Hn";
        public string[] Needs => Array.Empty<string>();
        public string[] Writes => new[] { nameof(Shared.Hn_m) };
        public StepResult Run(IModel model, Shared shared)
        {
            shared.Hn_m = 12.0;
            return new StepResult(Title);
        }
    }

    private class NeedsHeight : IStep
    {
        public string Title => "B - needs Hn";
        public string[] Needs => new[] { nameof(Shared.Hn_m) };
        public string[] Writes => new[] { nameof(Shared.DriftMaxDcr) };
        public StepResult Run(IModel model, Shared shared)
        {
            shared.DriftMaxDcr = shared.Hn_m!.Value / 24.0;
            return new StepResult(Title);
        }
    }

    private class Crashes : IStep
    {
        public string Title => "C - crashes";
        public string[] Needs => Array.Empty<string>();
        public string[] Writes => Array.Empty<string>();
        public StepResult Run(IModel model, Shared shared) => throw new InvalidOperationException("boom");
    }

    private static Session NewSession(params IStep[] steps)
    {
        return WizardRunner.NewSession(new FakeModel(), new UserInputs(), steps.ToList());
    }

    [Fact]
    public void Missing_need_blocks_and_names_the_step_to_run()
    {
        Session session = NewSession(new WritesHeight(), new NeedsHeight());
        StepResult result = WizardRunner.RunStep(session, 1);
        Assert.Equal(Status.Block, result.Status);
        Assert.Contains("Run step 0 first", result.Messages[0].Text);
    }

    [Fact]
    public void Steps_pass_values_and_rerun_clears_later_values()
    {
        Session session = NewSession(new WritesHeight(), new NeedsHeight());
        Assert.Equal(1, WizardRunner.RunAllUntilBlock(session));
        Assert.Equal(0.5, session.Shared.DriftMaxDcr);
        WizardRunner.RunStep(session, 0);                    // running step 0 again ...
        Assert.Null(session.Shared.DriftMaxDcr);             // ... forgets step 1's value
        Assert.Null(session.Results[1]);
    }

    [Fact]
    public void A_crash_becomes_a_block_result()
    {
        Session session = NewSession(new Crashes());
        StepResult result = WizardRunner.RunStep(session, 0);
        Assert.Equal(Status.Block, result.Status);
        Assert.Contains("boom", result.Messages[0].Text);
    }

    [Fact]
    public void Recheck_from_zero_starts_clean_but_keeps_the_inputs()
    {
        Session session = NewSession(new WritesHeight(), new NeedsHeight());
        session.Shared.UserInputs.WallCrackingStress_kPa = 4000;
        session.Shared.Irregularities = new List<string> { "old" };
        WizardRunner.RecheckFrom(session, 0);
        Assert.Null(session.Shared.Irregularities);
        Assert.Equal(4000, session.Shared.UserInputs.WallCrackingStress_kPa);
    }

    [Theory]
    [InlineData(2345678.4, "2,345,678")]
    [InlineData(187.4567, "187.5")]
    [InlineData(9.80665, "9.807")]
    [InlineData(1.0, "1.000")]
    [InlineData(0.04876, "0.04876")]
    public void Format_value(double value, string expected)
    {
        Assert.Equal(expected, Formatting.FormatValue(value));
    }
}
