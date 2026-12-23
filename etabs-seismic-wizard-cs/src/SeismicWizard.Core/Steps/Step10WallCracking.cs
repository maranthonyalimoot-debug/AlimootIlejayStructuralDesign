namespace SeismicWizard.Steps;
public class Step10WallCracking : IStep { public string Title => "Step10WallCracking"; public string[] Needs => new string[0]; public string[] Writes => new string[0]; public StepResult Run(IModel model, Shared shared) => new StepResult(Title); }
