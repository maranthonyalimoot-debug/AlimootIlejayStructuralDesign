namespace SeismicWizard.Steps;
public class Step08Pdelta : IStep { public string Title => "Step08Pdelta"; public string[] Needs => new string[0]; public string[] Writes => new string[0]; public StepResult Run(IModel model, Shared shared) => new StepResult(Title); }
