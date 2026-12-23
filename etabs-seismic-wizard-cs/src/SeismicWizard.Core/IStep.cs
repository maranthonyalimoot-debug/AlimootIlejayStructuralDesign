// IStep.cs - what every step looks like. One step = one class in the Steps folder.
//
//     public class Step02Modal : IStep
//     {
//         public string Title => "2 - Modal Results";
//         public string[] Needs => new[] { nameof(Shared.SeismicStories) };
//         public string[] Writes => new[] { nameof(Shared.PeriodT_s), nameof(Shared.ModalSum) };
//         public StepResult Run(IModel model, Shared shared) { ... return result; }   // Run FIRST
//         ... private helpers below Run ...
//     }
//
// See Shared.cs for how Needs / Writes are used.

namespace SeismicWizard;

public interface IStep
{
    string Title { get; }
    string[] Needs { get; }
    string[] Writes { get; }
    StepResult Run(IModel model, Shared shared);
}
