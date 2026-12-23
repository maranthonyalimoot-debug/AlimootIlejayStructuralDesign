namespace SeismicWizard.Steps;
public class Step02Modal : IStep { public string Title => "Step02Modal"; public string[] Needs => new string[0]; public string[] Writes => new string[0]; public StepResult Run(IModel model, Shared shared) => new StepResult(Title); }
