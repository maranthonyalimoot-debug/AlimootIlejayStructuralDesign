namespace SeismicWizard.Steps;
public class Step06RsScaling : IStep { public string Title => "Step06RsScaling"; public string[] Needs => new string[0]; public string[] Writes => new string[0]; public StepResult Run(IModel model, Shared shared) => new StepResult(Title); }
