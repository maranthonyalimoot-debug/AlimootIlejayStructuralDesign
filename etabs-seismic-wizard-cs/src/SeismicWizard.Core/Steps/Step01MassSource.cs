namespace SeismicWizard.Steps;
public class Step01MassSource : IStep { public string Title => "Step01MassSource"; public string[] Needs => new string[0]; public string[] Writes => new string[0]; public StepResult Run(IModel model, Shared shared) => new StepResult(Title); }
