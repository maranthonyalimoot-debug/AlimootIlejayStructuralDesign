// StepList.cs - the steps of the wizard, in order. The window shows them one by one.
// TO ADD A STEP: copy a step class in Steps\, rename it, change Title, Needs, Writes and Run(),
// add its values to Shared.cs, then add it to the list below.

using SeismicWizard.Steps;

namespace SeismicWizard;

public static class StepList
{
    public static List<IStep> All()
    {
        return new List<IStep>
        {
            new Step00Preflight(),
            new Step01MassSource(),
            new Step02Modal(),
            new Step03SeismicParameters(),
            new Step04BaseShear(),
            new Step05Irregularity(),
            new Step06RsScaling(),
            new Step07Drift(),
            new Step08Pdelta(),
            new Step09Redundancy(),
            new Step10WallCracking(),
            new Step11LoadCombinations(),
        };
    }
}
