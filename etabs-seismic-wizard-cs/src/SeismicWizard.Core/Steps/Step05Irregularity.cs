namespace SeismicWizard.Steps;
public class Step05Irregularity : IStep { public string Title => "Step05Irregularity"; public string[] Needs => new string[0]; public string[] Writes => new string[0]; public StepResult Run(IModel model, Shared shared) => new StepResult(Title); }
