// Step11LoadCombinations.cs - STEP 11: are the NSCP seismic load combinations in the model?
//
// Used by: StepList.cs (the wizard).
//
// What it does (REPORT ONLY - it never creates or edits combinations)
//     Reads "Load Combination Definitions" and looks for (NSCP 203.3 / 203.4 (verify)):
//       1. 1.2D + 1.0E + f1 L         (dead factor about 1.2, with E and live)
//       2. 0.9D +/- 1.0E              (dead factor about 0.9, with E)
//       3. +X, -X, +Y, -Y             (static patterns used with + and - factors)
//       4. eccentricity               (the 3 steps no e / +e / -e are inside ONE pattern; ETABS
//                                      envelopes the steps in a combination - nothing to check)
//       5. RS combinations            (RS case or scaled design RS combination in a strength combo)
//       6. ρ                          (E factor >= ρ, from step 9)
//       7. Ev = 0.5 Ca I D            (dead factors 1.2 + 0.5 Ca I and 0.9 - 0.5 Ca I)
//       8. Ω0 combinations            (E factor >= 2.0, for collectors / discontinuous elements)
//       9. ASD combinations           (E factor about 1/1.4 = 0.714, NSCP 203.4, for foundations)
//     Items 1 and 2 only count a combination whose |E factor| is between 1.0 and 1.5 (E = ρ Eh,
//     ρ <= 1.5), so an ASD combination (E/1.4) is never taken as a strength combination.
//     FAIL only if NO seismic strength combination exists at all (lead D2). Everything else is
//     WARN / NOTE, because factor choices (f1, Ω0, ASD) are the engineer's judgment.
//
// How loads are recognised (not case sensitive)
//     dead-type / live-type : EtabsTables.IsDeadLoad / IsLiveLoad (word lists in Settings.cs)
//     seismic E             : the design patterns, the RS cases, the scaled design RS combinations
//     seismic strength list : EtabsTables.SeismicStrengthCombos (the same rule as step 10)
//
// ETABS tables read
//     "Load Combination Definitions" (Name, Load Name, SF) - optional (NOTE if missing)
//
// Shared values
//     reads  : Patterns, RsCases, ScaledCombos, SeismicParams (Ca, I);
//              optional: RedundancyRho (x, y), DynamicRequired
//     writes : SeismicStrengthCombos (list of names; only when the table exists)

namespace SeismicWizard.Steps;

public class Step11LoadCombinations : IStep
{
    public string Title => "11 - Load Combinations";

    public string[] Needs => new[]
    {
        nameof(Shared.Patterns), nameof(Shared.RsCases), nameof(Shared.ScaledCombos), nameof(Shared.SeismicParams),
    };

    public string[] Writes => new[] { nameof(Shared.SeismicStrengthCombos) };

    private const double AsdSeismicFactor = 1.0 / 1.4;    // E / 1.4, NSCP 203.4 (verify)
    private const double OmegaMinimumFactor = 2.0;        // an E factor this big is taken as an Ω0 combination
    private const double StrengthELow = 1.0;              // strength combinations: 1.0 E ...
    private const double StrengthEHigh = 1.5;             // ... up to ρ E with ρ <= 1.5

    /// <summary>Summary of one combination: dead factor, has live, seismic factors per direction.</summary>
    private class ComboSummary
    {
        public double Dead { get; set; } = 0.0;            // D factor (largest dead-type)
        public bool HasLive { get; set; } = false;
        public Dictionary<string, List<double>> E { get; } = new()
        {
            ["x"] = new List<double>(),
            ["y"] = new List<double>(),
        };
    }

    public StepResult Run(IModel model, Shared shared)
    {
        StepResult result = new(Title);
        ComboFactors? comboFactors = EtabsTables.ReadComboFactors(model, result);
        if (comboFactors == null)
        {
            result.AddMessage(Status.Note, $"Table '{EtabsTables.ComboTable}' not found. Export it (or show it) to " +
                                           "check the load combinations, then Re-check.");
            return result;
        }
        Dictionary<string, List<string>> seismicNames = SeismicNames(shared);
        Dictionary<string, ComboSummary> strength = EtabsTables.NewNameDictionary<ComboSummary>();
        foreach (string combo in EtabsTables.SeismicStrengthCombos(comboFactors, shared))
        {
            strength[combo] = Describe(comboFactors[combo], seismicNames);
        }
        shared.SeismicStrengthCombos = strength.Keys.ToList();
        Log.Write($"Load combinations: {comboFactors.Count} total, {strength.Count} seismic strength");
        AllCombosTable(result, comboFactors);
        if (strength.Count == 0)
        {
            result.AddMessage(Status.Fail, "No seismic strength combination (dead + E) was found. Add " +
                                           "the NSCP 203.3 combinations in ETABS, then Re-check.");
            return result;
        }
        CheckBasic(result, strength, shared.SeismicParams!);
        CheckSigns(result, strength, shared);
        CheckRs(result, strength, comboFactors, shared);
        CheckRho(result, strength, shared);
        CheckSpecial(result, strength, comboFactors, seismicNames);
        return result;
    }

    // ================================================================= names
    /// <summary>{"x": [...], "y": [...]}: names that are earthquake load in each direction.</summary>
    private static Dictionary<string, List<string>> SeismicNames(Shared shared)
    {
        Dictionary<string, List<string>> names = new();
        foreach (string direction in new[] { "x", "y" })
        {
            string[] candidates =
            {
                shared.Patterns!.GetValueOrDefault("design_" + direction, ""),
                shared.RsCases!.GetValueOrDefault(direction, ""),
                shared.ScaledCombos!.GetValueOrDefault("design_" + direction, ""),
            };
            names[direction] = new List<string>();
            foreach (string name in candidates)
            {
                if (name != "")
                {
                    names[direction].Add(name);
                }
            }
        }
        return names;
    }

    // ================================================================= one combination
    /// <summary>Summary of one combination: dead factor, has live, seismic factors per direction.</summary>
    private static ComboSummary Describe(Dictionary<string, double> loads, Dictionary<string, List<string>> seismicNames)
    {
        ComboSummary summary = new();
        foreach (KeyValuePair<string, double> load in loads)
        {
            if (EtabsTables.IsDeadLoad(load.Key))
            {
                summary.Dead = Math.Max(summary.Dead, load.Value);     // D factor (largest dead-type)
            }
            if (EtabsTables.IsLiveLoad(load.Key) && load.Value != 0)
            {
                summary.HasLive = true;
            }
            foreach (string direction in new[] { "x", "y" })
            {
                if (EtabsTables.NameInList(load.Key, seismicNames[direction]))
                {
                    summary.E[direction].Add(load.Value);
                }
            }
        }
        return summary;
    }

    /// <summary>All seismic factors of a combination (both directions) in one list.</summary>
    private static List<double> SeismicFactors(ComboSummary summary)
    {
        List<double> factors = new();
        factors.AddRange(summary.E["x"]);
        factors.AddRange(summary.E["y"]);
        return factors;
    }

    /// <summary>True if one |E factor| is between 1.0 and 1.5 (+/- tolerance): a STRENGTH level E.</summary>
    private static bool HasStrengthEFactor(ComboSummary summary)
    {
        double tolerance = Settings.ComboFactorTolerance;
        foreach (double factor in SeismicFactors(summary))
        {
            if (StrengthELow - tolerance <= Math.Abs(factor) && Math.Abs(factor) <= StrengthEHigh + tolerance)
            {
                return true;
            }
        }
        return false;
    }

    // ================================================================= items 1, 2, 7
    /// <summary>Names of combos with dead factor in [deadLow, deadHigh] and a strength-level E factor.</summary>
    private static List<string> Find(Dictionary<string, ComboSummary> strength, double deadLow, double deadHigh, bool needsLive)
    {
        List<string> found = new();
        foreach (KeyValuePair<string, ComboSummary> combo in strength)
        {
            ComboSummary summary = combo.Value;
            if (summary.Dead < deadLow || summary.Dead > deadHigh)
            {
                continue;
            }
            if (needsLive && !summary.HasLive)
            {
                continue;
            }
            if (HasStrengthEFactor(summary))
            {
                found.Add(combo.Key);
            }
        }
        return found;
    }

    /// <summary>Items 1, 2 and 7: 1.2D + 1.0E + f1L, 0.9D +/- 1.0E and Ev in the dead factor.</summary>
    private static void CheckBasic(StepResult result, Dictionary<string, ComboSummary> strength, SeismicParams seismicParams)
    {
        double tolerance = Settings.ComboFactorTolerance;
        double EvPart = 0.5 * seismicParams.Ca * seismicParams.I;    // Ev = 0.5 Ca I D, NSCP 208.5.1.1 (verify)
        List<string> gravity = Find(strength, 1.1, 1.2 + EvPart + tolerance, true);
        List<string> uplift = Find(strength, 0.9 - EvPart - tolerance, 1.0, false);
        ChecklistLine(result, "1.2D + 1.0E + f1 L", gravity, Status.Warn);
        ChecklistLine(result, "0.9D +/- 1.0E", uplift, Status.Warn);
        List<string> withEv = new();
        List<string> gravityAndUplift = new();
        gravityAndUplift.AddRange(gravity);
        gravityAndUplift.AddRange(uplift);
        foreach (string combo in gravityAndUplift)
        {
            double dead = strength[combo].Dead;
            if (Math.Abs(dead - (1.2 + EvPart)) <= tolerance || Math.Abs(dead - (0.9 - EvPart)) <= tolerance)
            {
                withEv.Add(combo);
            }
        }
        result.AddMessage(Status.Note, $"Ev = 0.5 Ca I D = {EvPart:F3} D: dead factors " +
                                       $"{1.2 + EvPart:F3} and {0.9 - EvPart:F3} include Ev.");
        ChecklistLine(result, "Ev included in the dead factor", withEv, Status.Warn);
    }

    /// <summary>One checklist line: PASS with the names, or the 'missing' status.</summary>
    private static void ChecklistLine(StepResult result, string label, List<string> combos, Status statusIfMissing)
    {
        if (combos.Count > 0)
        {
            result.AddLine(label, string.Join(", ", combos), "", "present", Status.Pass);
            return;
        }
        result.AddLine(label, "not found", "", "present", statusIfMissing);
        result.AddMessage(statusIfMissing, $"No combination for '{label}' was found. Add it in " +
                                           "ETABS if your design needs it, then Re-check.");
    }

    // ================================================================= items 3, 5, 6
    /// <summary>Item 3: static patterns used with + and - factors.</summary>
    private static void CheckSigns(StepResult result, Dictionary<string, ComboSummary> strength, Shared shared)
    {
        foreach (string direction in new[] { "x", "y" })
        {
            string pattern = shared.Patterns!.GetValueOrDefault("design_" + direction, "");
            bool hasPlus = false;
            bool hasMinus = false;
            foreach (ComboSummary summary in strength.Values)
            {
                foreach (double factor in summary.E[direction])
                {
                    hasPlus = hasPlus || factor > 0;
                    hasMinus = hasMinus || factor < 0;
                }
            }
            Status status = hasPlus && hasMinus ? Status.Pass : Status.Warn;
            string plusText = hasPlus ? "yes" : "no";
            string minusText = hasMinus ? "yes" : "no";
            result.AddLine($"+/- {direction.ToUpper()} ({pattern} and RS)", $"+ {plusText}, - {minusText}",
                "", "both", status);
        }
        result.AddMessage(Status.Note, "RS results are +/- envelopes (Max / Min), so a negative RS " +
                                       "factor is not needed. The eccentricity steps (no e, +e, -e) are " +
                                       "inside one pattern; ETABS envelopes them in a combination.");
    }

    /// <summary>Item 5: RS case or scaled design RS combination used in a strength combination.</summary>
    private static void CheckRs(StepResult result, Dictionary<string, ComboSummary> strength,
        ComboFactors comboFactors, Shared shared)
    {
        List<string> rsNames = new();
        string[] candidates =
        {
            shared.RsCases!.GetValueOrDefault("x", ""), shared.RsCases!.GetValueOrDefault("y", ""),
            shared.ScaledCombos!.GetValueOrDefault("design_x", ""),
            shared.ScaledCombos!.GetValueOrDefault("design_y", ""),
        };
        foreach (string name in candidates)
        {
            if (name != "")
            {
                rsNames.Add(name);
            }
        }
        List<string> rsCombos = new();
        foreach (string combo in strength.Keys)
        {
            if (UsesAny(comboFactors[combo], rsNames))
            {
                rsCombos.Add(combo);
            }
        }
        Status status = shared.DynamicRequired == true ? Status.Warn : Status.Note;
        ChecklistLine(result, "RS in strength combinations", rsCombos, status);
    }

    /// <summary>True if the combination's loads {name: factor} include any of `names`.</summary>
    private static bool UsesAny(Dictionary<string, double> loads, List<string> names)
    {
        foreach (string loadName in loads.Keys)
        {
            if (EtabsTables.NameInList(loadName, names))
            {
                return true;
            }
        }
        return false;
    }

    /// <summary>Item 6: E factor at least ρ (from step 9).</summary>
    private static void CheckRho(StepResult result, Dictionary<string, ComboSummary> strength, Shared shared)
    {
        foreach (string direction in new[] { "x", "y" })
        {
            if (shared.RedundancyRho == null || !shared.RedundancyRho.TryGetValue(direction, out double rho))
            {
                result.AddMessage(Status.Note, $"rho {direction.ToUpper()} not computed (step 9); " +
                                               "E factor = rho could not be checked.");
                continue;
            }
            double largestE = 0.0;
            foreach (ComboSummary summary in strength.Values)
            {
                foreach (double factor in summary.E[direction])
                {
                    largestE = Math.Max(largestE, Math.Abs(factor));
                }
            }
            Status status = largestE >= rho - Settings.ComboFactorTolerance ? Status.Pass : Status.Warn;
            result.AddLine($"E factor {direction.ToUpper()} >= rho", Math.Round(largestE, 3), "",
                $">= {rho:F3}", status);
        }
    }

    // ================================================================= items 8, 9
    /// <summary>Items 8 and 9: Ω0 combinations and ASD combinations (judgment, WARN if missing).</summary>
    private static void CheckSpecial(StepResult result, Dictionary<string, ComboSummary> strength,
        ComboFactors comboFactors, Dictionary<string, List<string>> seismicNames)
    {
        List<string> omega = new();
        foreach (KeyValuePair<string, ComboSummary> combo in strength)
        {
            foreach (double factor in SeismicFactors(combo.Value))
            {
                if (Math.Abs(factor) >= OmegaMinimumFactor)
                {
                    omega.Add(combo.Key);
                    break;
                }
            }
        }
        List<string> asd = new();
        foreach (KeyValuePair<string, Dictionary<string, double>> combo in comboFactors)
        {
            foreach (double factor in SeismicFactors(Describe(combo.Value, seismicNames)))
            {
                if (Math.Abs(Math.Abs(factor) - AsdSeismicFactor) <= Settings.ComboFactorTolerance)
                {
                    asd.Add(combo.Key);
                    break;
                }
            }
        }
        ChecklistLine(result, "Omega_0 combinations (collectors, discontinuous elements)", omega, Status.Warn);
        ChecklistLine(result, "ASD combinations with E/1.4 (foundations, NSCP 203.4)", asd, Status.Warn);
    }

    /// <summary>Detail table: every combination and its loads.</summary>
    private static void AllCombosTable(StepResult result, ComboFactors comboFactors)
    {
        List<List<object?>> rows = new();
        foreach (KeyValuePair<string, Dictionary<string, double>> combo in comboFactors)
        {
            List<string> parts = new();
            foreach (KeyValuePair<string, double> load in combo.Value)
            {
                parts.Add($"{load.Value:G6} {load.Key}");
            }
            rows.Add(new List<object?> { combo.Key, string.Join(" + ", parts) });
        }
        result.AddTable("All load combinations", new List<string> { "Combination", "Loads" }, rows);
    }
}
