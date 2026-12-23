namespace SeismicWizard.Steps;
public class Step11LoadCombinations : IStep { public string Title => "Step11LoadCombinations"; public string[] Needs => new string[0]; public string[] Writes => new string[0]; public StepResult Run(IModel model, Shared shared) => new StepResult(Title); }
