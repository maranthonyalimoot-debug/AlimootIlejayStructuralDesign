namespace SeismicWizard.Steps;
public class Step07Drift : IStep { public string Title => "Step07Drift"; public string[] Needs => new string[0]; public string[] Writes => new string[0]; public StepResult Run(IModel model, Shared shared) => new StepResult(Title); }
