namespace SeismicWizard.Steps;
public class Step03SeismicParameters : IStep { public string Title => "Step03SeismicParameters"; public string[] Needs => new string[0]; public string[] Writes => new string[0]; public StepResult Run(IModel model, Shared shared) => new StepResult(Title); }
