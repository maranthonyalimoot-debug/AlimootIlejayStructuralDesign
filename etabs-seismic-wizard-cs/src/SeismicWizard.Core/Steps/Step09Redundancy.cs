namespace SeismicWizard.Steps;
public class Step09Redundancy : IStep { public string Title => "Step09Redundancy"; public string[] Needs => new string[0]; public string[] Writes => new string[0]; public StepResult Run(IModel model, Shared shared) => new StepResult(Title); }
