// UserInputs.cs - the values the engineer types in the Inputs window (and the loads picked in
// the "Choose loads..." window). These are the starting values.

namespace SeismicWizard;

public class UserInputs
{
    // Cracking stress used in the wall cracking check (step 10), kPa (kN/m²).
    // Example: 0.62 x sqrt(28 MPa) = 3.28 MPa = 3280 kPa.
    public double WallCrackingStress_kPa { get; set; } = 3280.0;

    // Ct as typed in the ETABS auto-seismic pattern is in ft units (ETABS stores it that way).
    // true  -> convert to SI:  Ct_SI = Ct_ft / 0.3048^0.75   (0.020 ft -> 0.0488 SI)
    // false -> the value is already SI.
    public bool CtIsInFtUnits { get; set; } = true;

    // Seismic zone (4 or 2). Zone 4 uses the 1.3·Ta cap and the 0.8·Z·Nv·I/R minimum.
    public int SeismicZone { get; set; } = 4;

    // Structural system label, for the report only.
    public string StructuralSystem { get; set; } = "Dual system";

    // Ground floor area A_B used in the redundancy factor ρ (step 9), m². null = not entered.
    public double? GroundFloorArea_m2 { get; set; } = null;

    // Loads picked in the "Choose loads..." window, e.g. {"pattern_design_x": "EQX"}.
    // Empty = the wizard guesses everything. "(none)" = you chose "not used".
    // The keys are listed in Step00Preflight.LoadChoices.
    public Dictionary<string, string> LoadSelection { get; set; } = new();

    /// <summary>A separate copy (so a dialog can edit it and Cancel leaves the original alone).</summary>
    public UserInputs Copy()
    {
        UserInputs copy = (UserInputs)MemberwiseClone();
        copy.LoadSelection = new Dictionary<string, string>(LoadSelection);
        return copy;
    }
}
