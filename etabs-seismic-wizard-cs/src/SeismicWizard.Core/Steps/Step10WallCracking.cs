// Step10WallCracking.cs - STEP 10: which wall piers crack under the seismic strength combinations.
//
// Used by: StepList.cs (the wizard).
//
// What it does (REPORT ONLY - the tool does not change ETABS)
//     For each pier and story, under every seismic strength combination:
//         σt = P / A + |M3| / S              // extreme fibre stress, tension positive (kPa)
//         A = l_w x t_w,  S = t_w x l_w² / 6 // RECTANGLE, l_w = pier length, t_w = thickness (m)
//     P is the ETABS pier axial force as read (compression NEGATIVE), so compression lowers σt.
//     σt > cracking stress (you type it in, e.g. fr = 0.62 sqrt(f'c), NSCP 419.2.3.1 (verify))
//     -> CRACKED.
//     Suggested stiffness modifier: 0.35 cracked, 0.70 uncracked
//     (per ACI 318 / NSCP 406.6.3.1.1 (verify); engineer's judgment).
//     If you change modifiers in ETABS, re-run the analysis and Re-check from step 2.
//
// Which combinations are "seismic strength combinations"
//     EtabsTables.SeismicStrengthCombos (the same rule as step 11): combinations with a design
//     seismic pattern, an RS case or a scaled design RS combination AND a dead-type load.
//     The scaled RS combinations themselves are left out.
//
// ETABS tables read
//     "Load Combination Definitions"                                    - optional
//     "Pier Forces" (Story, Pier, Output Case, P, M3)                   - optional
//     "Pier Section Properties" (Story, Pier, Width Bot, Thick Bot)     - optional
//         (column names not confirmed for v23: EtabsTables.ReadPierSections tries others too)
//
// Shared values
//     reads  : Patterns, RsCases, ScaledCombos, UserInputs.WallCrackingStress_kPa
//     writes : CrackedPiers  (list of (pier, story) found cracked; only when the check ran)

namespace SeismicWizard.Steps;

public class Step10WallCracking : IStep
{
    public string Title => "10 - Wall Cracking";

    public string[] Needs => new[] { nameof(Shared.Patterns), nameof(Shared.RsCases), nameof(Shared.ScaledCombos) };

    public string[] Writes => new[] { nameof(Shared.CrackedPiers) };

    private const double ModifierCracked = 0.35;
    private const double ModifierUncracked = 0.70;

    private const string ExportHelp =
        "Export (or show) '" + EtabsTables.ComboTable + "', 'Pier Forces' (for the seismic strength " +
        "combinations) and 'Pier Section Properties', then Re-check.";

    /// <summary>What the check works with, read from the 3 tables.</summary>
    private record Inputs(List<string> Combos, List<Row> PierRows, Dictionary<(string Pier, string Story), PierSection> Sections);

    /// <summary>The largest σt of one pier-story and the combination that gives it.</summary>
    private record LargestStress(double Sigma_kPa, string Combo);

    public StepResult Run(IModel model, Shared shared)
    {
        StepResult result = new(Title);
        double? crackingStress_kPa = CrackingStress_kPa(shared, result);
        if (crackingStress_kPa == null)
        {
            return result;
        }
        Inputs? inputs = ReadInputs(model, shared, result);
        if (inputs == null)
        {
            return result;
        }
        Dictionary<(string Pier, string Story), LargestStress> largest =
            FindLargestStress(result, inputs.PierRows, inputs.Combos, inputs.Sections);
        Log.Write($"Wall cracking: {largest.Count} pier-stories checked");
        if (largest.Count == 0)
        {
            result.AddMessage(Status.Note, "No Pier Forces rows for those combinations. " + ExportHelp);
            return result;
        }
        Report(result, shared, largest, crackingStress_kPa.Value);
        return result;
    }

    // ================================================================= inputs
    /// <summary>The cracking stress the engineer typed in, kPa. null (and a NOTE) if not typed.</summary>
    private static double? CrackingStress_kPa(Shared shared, StepResult result)
    {
        double crackingStress_kPa = shared.UserInputs.WallCrackingStress_kPa;
        if (crackingStress_kPa == 0)
        {
            double example_kPa = Nscp2015.CrackingStressDefault_kPa(28.0);    // fr = 0.62 sqrt(f'c)
            result.AddMessage(Status.Note, "Type the cracking stress (kPa) in the Inputs... window. Example: " +
                                           $"0.62 sqrt(28 MPa) = {example_kPa:F0} kPa.");
            return null;
        }
        result.AddLine("Cracking stress used", crackingStress_kPa, "kPa", "", Status.Pass);
        return crackingStress_kPa;
    }

    /// <summary>Read the 3 tables. null (NOTE added) if something is missing.</summary>
    private static Inputs? ReadInputs(IModel model, Shared shared, StepResult result)
    {
        ComboFactors? comboFactors = EtabsTables.ReadComboFactors(model, result);
        if (comboFactors == null)
        {
            result.AddMessage(Status.Note, $"Table '{EtabsTables.ComboTable}' not found. " + ExportHelp);
            return null;
        }
        List<string> combos = EtabsTables.SeismicStrengthCombos(comboFactors, shared);
        if (combos.Count == 0)
        {
            result.AddMessage(Status.Note, "No strength combination with seismic and dead load was " +
                                           "found (see step 11).");
            return null;
        }
        model.ShowCombos(combos);                         // so ETABS gives Pier Forces for them
        result.AddMessage(Status.Note, "Seismic strength combinations used: " + string.Join(", ", combos));
        List<Row> pierRows = EtabsTables.ReadTable(model, "Pier Forces", result, required: false);
        List<Row> sectionRows = EtabsTables.ReadTable(model, "Pier Section Properties", result, required: false);
        if (pierRows.Count == 0 || sectionRows.Count == 0)
        {
            result.AddMessage(Status.Note, "Pier tables not found. " + ExportHelp);
            return null;
        }
        return new Inputs(combos, pierRows, EtabsTables.ReadPierSections(sectionRows));
    }

    // ================================================================= stresses
    /// <summary>{(pier, story): largest σt and its combination} over all seismic combinations.</summary>
    private static Dictionary<(string Pier, string Story), LargestStress> FindLargestStress(StepResult result,
        List<Row> pierRows, List<string> combos, Dictionary<(string Pier, string Story), PierSection> sections)
    {
        Dictionary<(string Pier, string Story), LargestStress> largest = new();
        int skipped = 0;
        foreach (string combo in combos)
        {
            foreach (Row row in EtabsTables.SelectRows(pierRows, caseName: combo))
            {
                string pier = EtabsTables.Text(row, "Pier");
                string story = EtabsTables.Text(row, "Story");
                PierSection? section = SectionFor(sections, pier, story);
                double? sigma_kPa = SigmaT_kPa(row, section);
                if (sigma_kPa == null)
                {
                    skipped = skipped + 1;
                    continue;
                }
                (string, string) key = (pier, story);
                if (!largest.ContainsKey(key) || sigma_kPa.Value > largest[key].Sigma_kPa)
                {
                    largest[key] = new LargestStress(sigma_kPa.Value, combo);
                }
            }
        }
        if (skipped > 0)
        {
            result.AddMessage(Status.Warn, $"{skipped} 'Pier Forces' rows were skipped (no section size " +
                                           "in 'Pier Section Properties', or blank P / M3).");
        }
        return largest;
    }

    /// <summary>Extreme fibre tension stress of one Pier Forces row, kPa (tension positive). null if unknown.</summary>
    private static double? SigmaT_kPa(Row row, PierSection? section)
    {
        double? P_kN = EtabsTables.Number(row, "P");
        double? M3_kNm = EtabsTables.Number(row, "M3");
        if (section == null || P_kN == null || M3_kNm == null)
        {
            return null;
        }
        double length_m = section.Length_m;
        double thickness_m = section.Thickness_m;
        double area_m2 = length_m * thickness_m;                                  // A = l_w t_w
        double sectionModulus_m3 = thickness_m * (length_m * length_m) / 6.0;     // S = t_w l_w² / 6 (rectangle)
        return Nscp2015.WallExtremeTensionStress_kPa(P_kN.Value, M3_kNm.Value, area_m2, sectionModulus_m3);
    }

    /// <summary>The section of (pier, story), names not case sensitive. null if not there.</summary>
    private static PierSection? SectionFor(Dictionary<(string Pier, string Story), PierSection> sections, string pier, string story)
    {
        foreach (KeyValuePair<(string Pier, string Story), PierSection> section in sections)
        {
            if (EtabsTables.SameName(section.Key.Pier, pier) && EtabsTables.SameName(section.Key.Story, story))
            {
                return section.Value;
            }
        }
        return null;
    }

    // ================================================================= report
    /// <summary>Table of every pier / story, and the cracked list (pier, story) in Shared.</summary>
    private static void Report(StepResult result, Shared shared,
        Dictionary<(string Pier, string Story), LargestStress> largest, double crackingStress_kPa)
    {
        List<List<object?>> tableRows = new();
        List<(string Pier, string Story)> cracked = new();
        foreach (KeyValuePair<(string Pier, string Story), LargestStress> item in largest)
        {
            bool isCracked = item.Value.Sigma_kPa > crackingStress_kPa;
            if (isCracked)
            {
                cracked.Add(item.Key);
            }
            double modifier = isCracked ? ModifierCracked : ModifierUncracked;
            tableRows.Add(new List<object?>
            {
                item.Key.Pier, item.Key.Story, Math.Round(item.Value.Sigma_kPa, 0), item.Value.Combo,
                isCracked ? "YES" : "NO", modifier,
            });
        }
        result.AddTable("Wall cracking per pier and story",
            new List<string> { "Pier", "Story", "Max sigma_t (kPa)", "Combination", "Cracked?", "Suggested modifier" },
            tableRows);
        shared.CrackedPiers = cracked;
        result.AddLine("Cracked pier-stories", cracked.Count, $"of {tableRows.Count}",
            $"sigma_t > {crackingStress_kPa:F0} kPa", Status.Note);
        result.AddMessage(Status.Note, $"Suggested modifiers: {ModifierCracked} cracked, " +
                                       $"{ModifierUncracked} uncracked, per ACI 318 / NSCP 406.6.3.1.1 " +
                                       "(verify); engineer's judgment. The tool does not change ETABS. " +
                                       "If you change modifiers, re-run ETABS and Re-check from step 2.");
        result.AddMessage(Status.Note, "S = t_w l_w² / 6 assumes a RECTANGULAR pier. For flanged piers " +
                                       "(L, T, C shapes) S is wrong: check those piers by hand.");
    }
}
