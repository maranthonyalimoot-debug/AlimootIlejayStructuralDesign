namespace SeismicWizard.Steps;
public class Step00Preflight : IStep { public string Title => "Step00Preflight"; public string[] Needs => new string[0]; public string[] Writes => new string[0]; public StepResult Run(IModel model, Shared shared) => new StepResult(Title); }
