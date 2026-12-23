// Settings.cs - every name and default value the wizard uses, in ONE place.
//
// Units: the whole program works in kN, m, seconds. Mass from ETABS comes in ton (= kN·s²/m).
// Used by: every file (Settings.SomeName).

namespace SeismicWizard;

public static class Settings
{
    // ------------------------------------------------------------------ ETABS units
    // ETABS unit code 6 = kN, m, °C. The program switches ETABS to this while reading
    // and puts your own units back when it disconnects.
    public const int EtabsUnitsKnMC = 6;

    // Gravity used to turn mass (ton) into weight (kN). ETABS itself uses 9.80665.
    public const double GravityG = 9.80665;   // m/s²

    // ------------------------------------------------------------------ load patterns / cases
    // The wizard FINDS the seismic patterns by itself (UBC 97 auto-seismic, X/Y direction flags,
    // load type "Seismic" or "Seismic (Drift)"), whatever their names are. These names are only
    // used to choose when ETABS has SEVERAL candidates of the same kind.
    public const string SeismicPatternX = "EX";
    public const string SeismicPatternY = "EY";
    public const string DriftPatternX = "EX_DRIFT";
    public const string DriftPatternY = "EY_DRIFT";

    public const string RsCaseX = "SpecX";
    public const string RsCaseY = "SpecY";

    public const string ScaledRsComboDesignX = "_SCALED_SPECX";
    public const string ScaledRsComboDesignY = "_SCALED_SPECY";
    public const string ScaledRsComboDriftX = "_SCALED_SPECX_DRIFT";
    public const string ScaledRsComboDriftY = "_SCALED_SPECY_DRIFT";

    public const string ModalCase = "Modal";

    // Name matching is NOT case sensitive ("specx" finds "SpecX").

    // ------------------------------------------------------------------ ETABS table names
    // ETABS v23 names. If ETABS cannot find a name, the extra names listed here are tried.
    public static readonly Dictionary<string, string[]> TableAliases = new()
    {
        ["Load Pattern Definitions - Auto Seismic - UBC 97"] = new[] { "Auto Seismic - UBC 97", "Auto Seismic - UBC97" },
        ["Mass Source Definition"] = new[] { "Mass Source Definitions" },
        ["P-Delta Option Definition"] = new[] { "P-Delta Options", "P-Delta Option Definitions" },
        ["Diaphragm Max Over Avg Drifts"] = new[] { "Diaphragm Max Over Average Drifts" },
    };

    // ------------------------------------------------------------------ checks
    public const double ModalMassMinimum = 0.90;          // sum of mass participation, each direction
    public const double BaseShearMatchTolerance = 0.01;   // ETABS vs hand calculation, 1 %
    public const double TorsionIrregularRatio = 1.2;      // δmax / δavg above this = torsional irregularity
    public const double CodeMinimumEccentricity = 0.05;   // 5 % accidental eccentricity
    public const double EccentricityTolerance = 1e-4;     // ETABS Ecc Ratio may be this much below the required value
    public const double RsScalingIrregular = 1.00;        // 100 % of static V (irregular) - code minimum
    public const double RsScalingRegular = 0.90;          // 90 % of static V allowed for regular structures
    public const double RsScalingDefaultTarget = 1.00;    // what the wizard checks against by default
    public const double RsPercentTolerance = 0.05;        // in % points: 99.95 % still counts as 100 %
    public const double PdeltaThetaLimit = 0.10;          // stability coefficient θ limit

    // Ca, Cv, Na, Nv typed in ETABS vs the code table value: within 0.5 % = the same.
    public const double SeismicParameterMatchTolerance = 0.005;

    // 0.7R detection: ratio = V_ETABS / V_static. If |ratio / 0.7R - 1| <= this, the load case
    // (or scaled combination) is taken to include the 0.7R factor (Nscp2015.LooksLike07R).
    public const double Factor07RTolerance = 0.25;

    // Load combination factors within +/- this count as "the same" (step 11).
    public const double ComboFactorTolerance = 0.02;

    // ------------------------------------------------------------------ section cut sanity check
    // A story is flagged "possible bad section cut" (EtabsTables.SectionCutProblems) when its story
    // shear |V| is smaller than the story above by more than this fraction (0.1 %), or ...
    public const double SectionCutShearDrop = 0.001;
    // ... a LATERAL load case shows an axial force |P| bigger than this fraction of the story shear.
    public const double SectionCutAxialLimit = 0.05;

    // ------------------------------------------------------------------ dead / live load names
    // A load pattern is "dead type" if its name CONTAINS one of DeadLoadWords or STARTS WITH one of
    // DeadLoadStarts (not case sensitive). Same idea for live loads. Add your own names here.
    public static readonly string[] DeadLoadWords = { "DEAD", "SDL" };
    public static readonly string[] DeadLoadStarts = { "SD", "SW", "SELF" };
    public static readonly string[] LiveLoadWords = { "LIVE" };
    public static readonly string[] LiveLoadStarts = { "LL" };

    // ------------------------------------------------------------------ files
    // log\ and output\ are made next to the .exe, wherever you start the program from.
    public static readonly string ProgramFolder = AppContext.BaseDirectory;
    public static readonly string LogFile = Path.Combine(ProgramFolder, "log", "wizard_log.txt");
    public static readonly string OutputFolder = Path.Combine(ProgramFolder, "output");
}
