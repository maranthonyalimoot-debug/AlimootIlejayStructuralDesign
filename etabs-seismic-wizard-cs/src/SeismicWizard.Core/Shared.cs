// Shared.cs - the values that steps hand to later steps. This file is the CONTRACT between steps.
//
// HOW IT WORKS
//   Every step declares, by property name:
//       Needs  = { nameof(Shared.SeismicStories), ... }   values it READS (written by earlier steps)
//       Writes = { nameof(Shared.PeriodT_s), ... }        values it WRITES
//   WizardRunner checks them (so a step does NOT check them itself):
//     - a Needs value that is still null -> BLOCK "Run step N first: missing ...", step not run.
//       Put in Needs only values the step cannot work without; read optional ones with a null check.
//     - every Writes value is set back to null just before the step runs, and whenever an earlier
//       step is run again. So a step never sees its own old values, and a later step never uses
//       values of a step that has to be run again.
//     - a step writes ONLY the properties in its Writes list (a test checks this).
//   null always means "not there yet".
//
// NAMES
//   Units are at the end of the name: Hn_m, SeismicWeightW_kN, StoryMass_ton, PeriodT_s.
//   Dictionaries keyed by "x" / "y" hold one value per direction: PeriodT_s["x"].
//   Dictionaries keyed by "design_x", "design_y", "drift_x", "drift_y" hold one value per
//   seismic load kind (same keys as Patterns).
//   Dictionaries keyed by ETABS names (stories, patterns) are NOT case sensitive: make them with
//   EtabsTables.NewNameDictionary<T>().

namespace SeismicWizard;

/// <summary>One story: name, height and elevation of its top, m.</summary>
public record StoryInfo(string Name, double Height_m, double Elevation_m);

/// <summary>The story range of one auto-seismic pattern, as set in ETABS (Top / Bottom Story).</summary>
public record StoryRange(string TopStory, string BaseStory, List<string> Stories, double Hn_m);

/// <summary>One auto-seismic pattern: its parent row ("EX") and its eccentricity variant rows
/// ("EX(1/3)", "EX(2/3)", "EX(3/3)", which hold the real Na, Nv, Period Used, Weight Used, Base Shear).</summary>
public class AutoSeismicGroup
{
    public Row Parent { get; set; } = new();
    public List<Row> Variants { get; set; } = new();
}

/// <summary>Seismic parameters read in step 3 from the design X auto-seismic pattern.</summary>
public class SeismicParams
{
    public double Z { get; set; }
    public string SoilType { get; set; } = "";          // "SA" ... "SF"
    public double Na { get; set; }
    public double Nv { get; set; }
    public double Ca { get; set; }
    public double Cv { get; set; }
    public double I { get; set; }
    public double R { get; set; }
    public double Ct_SI { get; set; }
    public double EccentricityRatio { get; set; }
    public string SourceType { get; set; } = "";        // "A", "B" or "C"
    public double? SourceDistance_km { get; set; }      // null = not given
    public int Zone { get; set; }                       // 4 or 2
}

/// <summary>Step 6 result for one scaled RS combination.</summary>
public class RsScaling
{
    public double? FactorNow { get; set; }              // null = not found
    public double FactorNeeded100 { get; set; }
    public double FactorNeeded90 { get; set; }
    public double? PercentOfStatic { get; set; }        // in %, e.g. 96.0; null when FactorNow is null
    public bool Includes07R { get; set; }               // decided ONCE in step 6; step 7 only reads it
    public double V_RS_kN { get; set; }
    public string Combo { get; set; } = "";
    public string RsCase { get; set; } = "";
    public string FactorBasis { get; set; } = "";
}

public class Shared
{
    // Always there; never in Needs / Writes. Edited by the Inputs and Choose loads windows.
    public UserInputs UserInputs { get; set; } = new();

    // ================================================================= step 0 preflight
    /// <summary>ALL stories, top first (the ETABS "Base" story is added with elevation 0).</summary>
    public List<StoryInfo>? StoriesTopDown { get; set; }
    public Dictionary<string, double>? StoryHeight_m { get; set; }       // story -> height
    public Dictionary<string, double>? StoryElevation_m { get; set; }    // story -> elevation
    /// <summary>Story names in the seismic range, top first (Top Story of the design X pattern
    /// down to, NOT including, its Bottom Story).</summary>
    public List<string>? SeismicStories { get; set; }
    public string? BaseStory { get; set; }                               // Bottom Story of design X
    public double? Hn_m { get; set; }                                    // base story to Top Story
    /// <summary>"design_x", "design_y", "drift_x", "drift_y" -> real ETABS names ("" = none).</summary>
    public Dictionary<string, string>? Patterns { get; set; }
    /// <summary>"x", "y" -> real ETABS RS case names ("" = missing).</summary>
    public Dictionary<string, string>? RsCases { get; set; }
    /// <summary>"design_x", "design_y", "drift_x", "drift_y" -> real combination names or "".</summary>
    public Dictionary<string, string>? ScaledCombos { get; set; }
    public Dictionary<string, AutoSeismicGroup>? AutoSeismic { get; set; }          // pattern -> rows
    /// <summary>pattern -> {1: "no e", 2: "+e", 3: "-e"} (Step Number -> label).
    /// Read it with EtabsTables.EccentricityLabel(shared, pattern, stepNumber).</summary>
    public Dictionary<string, Dictionary<int, string>>? EccentricitySteps { get; set; }
    /// <summary>pattern -> its own story range (a drift pattern may stop lower).</summary>
    public Dictionary<string, StoryRange>? PatternStoryRange { get; set; }
    /// <summary>"patterns", "rs_cases", "combos" -> ETABS names, for the Choose loads drop-downs.</summary>
    public Dictionary<string, List<string>>? LoadOptions { get; set; }

    // ================================================================= step 1 mass source
    public Dictionary<string, double>? StoryMass_ton { get; set; }       // story -> mass
    public double? SeismicWeightW_kN { get; set; }                       // Σ seismic story mass x g
    public Dictionary<string, double>? SeismicWeightByPattern_kN { get; set; }   // pattern -> W of its range

    // ================================================================= step 2 modal
    public Dictionary<string, double>? PeriodT_s { get; set; }           // "x"/"y": modal period (Method B)
    public Dictionary<string, double>? ModalSum { get; set; }            // "x"/"y": Σ UX / Σ UY (0 to 1)

    // ================================================================= step 3 seismic parameters
    public SeismicParams? SeismicParams { get; set; }

    // ================================================================= step 4 base shear
    public Dictionary<string, double>? PeriodTDesign_s { get; set; }     // "x"/"y": T used for design (capped)
    /// <summary>"design_x" ... "drift_y": hand-calculated static base shear, kN.</summary>
    public Dictionary<string, double>? StaticV_kN { get; set; }
    /// <summary>"design_x" ... "drift_y": ETABS base shear (step 1, no e), AS READ (null = none).</summary>
    public Dictionary<string, double?>? EtabsV_kN { get; set; }
    /// <summary>pattern -> {Step Number: |base shear| in its direction}, raw from Base Reactions.
    /// Step 7: ΔM / h = ETABS drift ratio x 0.7R x V_static_drift / V_ETABS.</summary>
    public Dictionary<string, Dictionary<int, double>>? EtabsBaseShear_kN { get; set; }

    // ================================================================= step 5 irregularities
    public bool? IsIrregular { get; set; }
    public List<string>? Irregularities { get; set; }                    // e.g. "Plan Type 1 - Torsional (Y)"
    public Dictionary<string, double>? Ax { get; set; }                  // "x"/"y": Ax on the 5% basis
    public double? RequiredEccentricity { get; set; }                    // 0.05 x max Ax
    public bool? DynamicRequired { get; set; }

    // ================================================================= step 6 RS scaling
    public Dictionary<string, RsScaling>? RsScaling { get; set; }        // "design_x" ... -> result

    // ================================================================= step 7 drift
    public double? DriftMaxDcr { get; set; }

    // ================================================================= step 8 P-delta
    public double? PdeltaThetaMax { get; set; }

    // ================================================================= step 9 redundancy
    /// <summary>"x"/"y" -> ρ. Only the directions that could be computed are in it.</summary>
    public Dictionary<string, double>? RedundancyRho { get; set; }

    // ================================================================= step 10 wall cracking
    public List<(string Pier, string Story)>? CrackedPiers { get; set; }

    // ================================================================= step 11 load combinations
    public List<string>? SeismicStrengthCombos { get; set; }
}
