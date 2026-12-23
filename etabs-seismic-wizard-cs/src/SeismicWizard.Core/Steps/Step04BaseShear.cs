namespace SeismicWizard.Steps;
public class Step04BaseShear : IStep { public string Title => "Step04BaseShear"; public string[] Needs => new string[0]; public string[] Writes => new string[0]; public StepResult Run(IModel model, Shared shared) => new StepResult(Title); }
