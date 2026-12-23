// EtabsTables.cs - read ETABS tables and pick out the rows you need. Shared helpers for all steps.
//
//     List<Row> rows  = EtabsTables.ReadTable(model, "Story Drifts", result);
//     List<Row> exRows = EtabsTables.SelectRows(rows, caseName: "EX", story: "L5", stepNumber: 2);
//     double? drift   = EtabsTables.LargestAbs(exRows, "Drift");      // null = no number found
//
// ReadTable works the same for EtabsModel, OfflineModel and FakeModel.
// All name comparisons are NOT case sensitive ("specx" finds "SpecX").

using System.Globalization;

namespace SeismicWizard;

/// <summary>Thrown when ETABS has no table with that name. The message says what to do.
/// WizardRunner turns it into a BLOCK result.</summary>
public class TableMissingException : Exception
{
    public TableMissingException(string message) : base(message) { }
}

/// <summary>Combination name -> {load / case name -> factor}. Names are not case sensitive.</summary>
public class ComboFactors : Dictionary<string, Dictionary<string, double>>
{
    public ComboFactors() : base(StringComparer.OrdinalIgnoreCase) { }
}

/// <summary>Wall size at the bottom of one pier, from "Pier Section Properties".</summary>
public record PierSection(double Length_m, double Thickness_m);

public static class EtabsTables
{
    public const string ComboTable = "Load Combination Definitions";

    // ================================================================= reading tables
    /// <summary>
    /// Read an ETABS table by its name (also tries the other names in Settings.TableAliases).
    /// result   : the step's StepResult; the table name is recorded in it for the raw-table export.
    /// required : true  -> throw TableMissingException if it is not found
    ///            false -> return an empty list if it is not found
    /// </summary>
    public static List<Row> ReadTable(IModel model, string tableName, StepResult? result = null, bool required = true)
    {
        List<string> namesToTry = new() { tableName };
        if (Settings.TableAliases.TryGetValue(tableName, out string[]? aliases))
        {
            namesToTry.AddRange(aliases);
        }
        foreach (string name in namesToTry)
        {
            List<Row>? rows = model.ReadRaw(name);
            if (rows != null)
            {
                Log.Write($"Read table '{name}': {rows.Count} rows");
                result?.UsedTable(name);
                return rows;
            }
        }
        Log.Write($"Table not found: '{tableName}'");
        if (required)
        {
            throw new TableMissingException(
                $"ETABS table '{tableName}' was not found. Check that the model is analysed " +
                "(and, offline, that this table is in the exported Excel file), then press Re-check.");
        }
        return new List<Row>();
    }

    // ================================================================= cells
    /// <summary>A cell as a number. Blank or text cells give null ("1,234.5" -> 1234.5).</summary>
    public static double? ToNumber(string? text)
    {
        if (text == null)
        {
            return null;
        }
        string clean = text.Trim().Replace(",", "");
        if (clean == "")
        {
            return null;
        }
        if (double.TryParse(clean, NumberStyles.Float, CultureInfo.InvariantCulture, out double value))
        {
            return value;
        }
        return null;
    }

    /// <summary>A cell as a number, or `fallback` when it is blank / text.</summary>
    public static double ToNumber(string? text, double fallback)
    {
        return ToNumber(text) ?? fallback;
    }

    /// <summary>A cell as clean text ("" for blank).</summary>
    public static string ToText(string? text)
    {
        return text == null ? "" : text.Trim();
    }

    /// <summary>ETABS writes "Yes" / "No". True for "Yes" (also "true" and "1").</summary>
    public static bool IsYes(string? text)
    {
        string clean = ToText(text).ToLowerInvariant();
        return clean == "yes" || clean == "true" || clean == "1";
    }

    /// <summary>
    /// The cell of the first column that exists and is not blank. Use it when the column name is
    /// not the same in every ETABS version: GetValue(row, "Ecc Ratio", "Eccentricity Ratio").
    /// </summary>
    public static string? GetValue(Row row, params string[] possibleColumns)
    {
        foreach (string column in possibleColumns)
        {
            string? value = row.Get(column);
            if (!string.IsNullOrEmpty(value))
            {
                return value;
            }
        }
        return null;
    }

    /// <summary>One cell as a number: shortcut for ToNumber(row.Get(column)).</summary>
    public static double? Number(Row row, string column) => ToNumber(row.Get(column));

    /// <summary>One cell as clean text: shortcut for ToText(row.Get(column)).</summary>
    public static string Text(Row row, string column) => ToText(row.Get(column));

    // ================================================================= names
    /// <summary>Compare two ETABS names without caring about upper/lower case or spaces at the ends.</summary>
    public static bool SameName(string? a, string? b)
    {
        return string.Equals(ToText(a), ToText(b), StringComparison.OrdinalIgnoreCase);
    }

    /// <summary>The name in `names` that matches `wanted` (not case sensitive), written as in
    /// `names`. null if it is not there. FindName(["EQX", "EQY"], "eqx") -> "EQX".</summary>
    public static string? FindName(IEnumerable<string> names, string? wanted)
    {
        foreach (string name in names)
        {
            if (SameName(name, wanted))
            {
                return name;
            }
        }
        return null;
    }

    /// <summary>True if `name` is in `names` (not case sensitive).</summary>
    public static bool NameInList(string? name, IEnumerable<string> names)
    {
        return FindName(names, name) != null;
    }

    /// <summary>A dictionary whose keys are ETABS names: "specx" finds "SpecX".</summary>
    public static Dictionary<string, T> NewNameDictionary<T>()
    {
        return new Dictionary<string, T>(StringComparer.OrdinalIgnoreCase);
    }

    // ================================================================= rows
    /// <summary>All rows where `column` has the same text as `value` (not case sensitive).</summary>
    public static List<Row> RowsWhere(List<Row> rows, string column, string value)
    {
        List<Row> matching = new();
        foreach (Row row in rows)
        {
            if (SameName(row.Get(column), value))
            {
                matching.Add(row);
            }
        }
        return matching;
    }

    /// <summary>
    /// Rows that match ALL the filters given. A filter left as null is not applied.
    ///     caseName   -> column "Output Case"   e.g. "EX", "SpecX", "_SCALED_SPECX"
    ///     story      -> column "Story"
    ///     stepNumber -> column "Step Number"   1 = no e, 2 = +e, 3 = -e (see EccentricityLabel).
    ///                   A number only matches rows that HAVE that number.
    ///     direction  -> column "Direction"     "X" or "Y"
    ///     location   -> column "Location"      "Top" or "Bottom"
    ///     stepType   -> column "Step Type"     "Step By Step", "Max", "Min"
    /// Example: SelectRows(rows, caseName: "EX", story: "L5", stepNumber: 2, location: "Bottom")
    /// </summary>
    public static List<Row> SelectRows(List<Row> rows, string? caseName = null, string? story = null,
        int? stepNumber = null, string? direction = null, string? location = null, string? stepType = null)
    {
        List<Row> selected = new();
        foreach (Row row in rows)
        {
            if (!MatchesText(row, "Output Case", caseName)) continue;
            if (!MatchesText(row, "Story", story)) continue;
            if (!MatchesStepNumber(row, stepNumber)) continue;
            if (!MatchesText(row, "Direction", direction)) continue;
            if (!MatchesText(row, "Location", location)) continue;
            if (!MatchesText(row, "Step Type", stepType)) continue;
            selected.Add(row);
        }
        return selected;
    }

    private static bool MatchesText(Row row, string column, string? wanted)
    {
        return wanted == null || SameName(row.Get(column), wanted);
    }

    private static bool MatchesStepNumber(Row row, int? stepNumber)
    {
        if (stepNumber == null)
        {
            return true;
        }
        return Number(row, "Step Number") == stepNumber.Value;
    }

    /// <summary>Largest |value| in `column` over `rows`. Blank / text cells are skipped.
    /// null if no row has a number there (so you can say "missing" instead of using 0.0).</summary>
    public static double? LargestAbs(List<Row> rows, string column)
    {
        double? largest = null;
        foreach (Row row in rows)
        {
            double? value = Number(row, column);
            if (value == null)
            {
                continue;
            }
            if (largest == null || Math.Abs(value.Value) > largest.Value)
            {
                largest = Math.Abs(value.Value);
            }
        }
        return largest;
    }

    // ================================================================= load combinations
    /// <summary>
    /// Read "Load Combination Definitions": {combo name: {load / case name: factor}}.
    /// null if the table is not in the model / export (it is optional).
    /// ETABS writes one row per load in a combination; the combination "Name" is often only on the
    /// FIRST row and blank on the next rows, so the last Name seen is carried forward. A load that
    /// appears twice in one combination has its factors added.
    /// </summary>
    public static ComboFactors? ReadComboFactors(IModel model, StepResult? result = null)
    {
        List<Row> rows = ReadTable(model, ComboTable, result, required: false);
        if (rows.Count == 0)
        {
            return null;
        }
        ComboFactors factors = new();
        string currentName = "";
        foreach (Row row in rows)
        {
            string name = Text(row, "Name");
            if (name != "")
            {
                currentName = name;
            }
            string loadName = Text(row, "Load Name");
            if (currentName == "" || loadName == "")
            {
                continue;
            }
            double factor = ToNumber(row.Get("SF"), 0.0);
            if (!factors.TryGetValue(currentName, out Dictionary<string, double>? loads))
            {
                loads = NewNameDictionary<double>();
                factors[currentName] = loads;
            }
            loads[loadName] = loads.GetValueOrDefault(loadName, 0.0) + factor;
        }
        Log.Write($"Load combinations read: {factors.Count}");
        return factors;
    }

    private static bool NameMatchesKeywords(string name, string[] words, string[] starts)
    {
        string upper = ToText(name).ToUpperInvariant();
        foreach (string word in words)
        {
            if (upper.Contains(word)) return true;
        }
        foreach (string start in starts)
        {
            if (upper.StartsWith(start)) return true;
        }
        return false;
    }

    /// <summary>True for dead-type load patterns (Settings.DeadLoadWords / DeadLoadStarts).</summary>
    public static bool IsDeadLoad(string name) => NameMatchesKeywords(name, Settings.DeadLoadWords, Settings.DeadLoadStarts);

    /// <summary>True for live-type load patterns (Settings.LiveLoadWords / LiveLoadStarts).</summary>
    public static bool IsLiveLoad(string name) => NameMatchesKeywords(name, Settings.LiveLoadWords, Settings.LiveLoadStarts);

    /// <summary>Names that mean "earthquake load (design level)": design patterns, RS cases and the
    /// scaled DESIGN RS combinations. Blank names are left out.</summary>
    private static List<string> DesignSeismicNames(Shared shared)
    {
        List<string> names = new();
        foreach (string direction in new[] { "x", "y" })
        {
            AddIfNotBlank(names, shared.Patterns?.GetValueOrDefault("design_" + direction));
            AddIfNotBlank(names, shared.RsCases?.GetValueOrDefault(direction));
            AddIfNotBlank(names, shared.ScaledCombos?.GetValueOrDefault("design_" + direction));
        }
        return names;
    }

    private static void AddIfNotBlank(List<string> names, string? name)
    {
        if (!string.IsNullOrEmpty(name))
        {
            names.Add(name);
        }
    }

    /// <summary>True if the loads include a seismic name at STRENGTH level (|factor| >= 1.0,
    /// NSCP 203.3) AND a dead-type load. ASD combinations (E / 1.4 = 0.714) are not counted.</summary>
    private static bool HasSeismicAndDead(Dictionary<string, double> loads, List<string> seismicNames)
    {
        double smallestStrengthFactor = 1.0 - Settings.ComboFactorTolerance;
        bool hasSeismic = false;
        bool hasDead = false;
        foreach (KeyValuePair<string, double> load in loads)
        {
            if (NameInList(load.Key, seismicNames) && Math.Abs(load.Value) >= smallestStrengthFactor)
            {
                hasSeismic = true;
            }
            if (IsDeadLoad(load.Key))
            {
                hasDead = true;
            }
        }
        return hasSeismic && hasDead;
    }

    /// <summary>
    /// Names of the SEISMIC STRENGTH combinations: they contain a design seismic pattern, an RS
    /// case or a scaled design RS combination, AND a dead-type load. The scaled RS combinations
    /// themselves are left out (they define E, they are not U = ...). Used by steps 10 and 11.
    /// </summary>
    public static List<string> SeismicStrengthCombos(ComboFactors? comboFactors, Shared shared)
    {
        List<string> combos = new();
        if (comboFactors == null || comboFactors.Count == 0)
        {
            return combos;
        }
        List<string> seismicNames = DesignSeismicNames(shared);
        List<string> scaledNames = shared.ScaledCombos?.Values.ToList() ?? new List<string>();
        foreach (KeyValuePair<string, Dictionary<string, double>> combo in comboFactors)
        {
            if (NameInList(combo.Key, scaledNames))
            {
                continue;
            }
            if (HasSeismicAndDead(combo.Value, seismicNames))
            {
                combos.Add(combo.Key);
            }
        }
        return combos;
    }

    // ================================================================= piers
    /// <summary>
    /// Wall sizes from the "Pier Section Properties" rows: {(pier, story): size} at the BOTTOM
    /// of the pier ("Width Bot", "Thick Bot"; other spellings are tried). Rows without both
    /// numbers are skipped. The key order (pier, story) is the same as Shared.CrackedPiers.
    /// </summary>
    public static Dictionary<(string Pier, string Story), PierSection> ReadPierSections(List<Row> rows)
    {
        Dictionary<(string, string), PierSection> sections = new();
        foreach (Row row in rows)
        {
            double? length_m = ToNumber(GetValue(row, "Width Bot", "Width Bottom", "Length Bot"));
            double? thickness_m = ToNumber(GetValue(row, "Thick Bot", "Thickness Bot", "Thick Bottom"));
            if (length_m is null or 0 || thickness_m is null or 0)
            {
                continue;
            }
            sections[(Text(row, "Pier"), Text(row, "Story"))] = new PierSection(length_m.Value, thickness_m.Value);
        }
        return sections;
    }

    // ================================================================= story forces sanity check
    private static double? StoryValue(List<Row> storyForcesRows, string pattern, string story, string column, int stepNumber)
    {
        List<Row> rows = SelectRows(storyForcesRows, caseName: pattern, story: story, stepNumber: stepNumber, location: "Bottom");
        return LargestAbs(rows, column);
    }

    private static bool IsBadCut(double? V_kN, double? VAbove_kN, double? P_kN)
    {
        if (V_kN == null)
        {
            return false;
        }
        if (VAbove_kN != null && V_kN < VAbove_kN * (1.0 - Settings.SectionCutShearDrop))
        {
            return true;
        }
        return P_kN != null && P_kN > Settings.SectionCutAxialLimit * V_kN;
    }

    /// <summary>
    /// Stories where the "Story Forces" of a LATERAL load pattern look wrong (possible bad section
    /// cut / story definition), at Location "Bottom":
    ///     |V| smaller than the story above by more than Settings.SectionCutShearDrop, or
    ///     |P| > Settings.SectionCutAxialLimit x |V|  (a lateral case should give almost no P).
    /// stories: TOP FIRST.  direction: "x" or "y" (column VX or VY). Empty list = nothing suspicious.
    /// </summary>
    public static List<string> SectionCutProblems(List<Row> storyForcesRows, string pattern, List<string> stories,
        string direction, int stepNumber = 1)
    {
        string shearColumn = "V" + direction.ToUpperInvariant();
        List<string> problems = new();
        double? VAbove_kN = null;
        foreach (string story in stories)
        {
            double? V_kN = StoryValue(storyForcesRows, pattern, story, shearColumn, stepNumber);
            double? P_kN = StoryValue(storyForcesRows, pattern, story, "P", stepNumber);
            if (IsBadCut(V_kN, VAbove_kN, P_kN))
            {
                problems.Add(story);
            }
            if (V_kN != null)
            {
                VAbove_kN = V_kN;
            }
        }
        return problems;
    }

    // ================================================================= eccentricity
    private static readonly Dictionary<int, string> DefaultEccentricityLabels = new()
    {
        [1] = "no e",
        [2] = "+e",
        [3] = "-e",
    };

    /// <summary>Text for one Step Number of an auto-seismic pattern, from Shared.EccentricitySteps
    /// (step 0). Falls back to 1 "no e", 2 "+e", 3 "-e", then to "step N".</summary>
    public static string EccentricityLabel(Shared shared, string pattern, int stepNumber)
    {
        Dictionary<int, string> steps = DefaultEccentricityLabels;
        if (shared.EccentricitySteps != null && shared.EccentricitySteps.TryGetValue(pattern, out Dictionary<int, string>? found))
        {
            steps = found;
        }
        return steps.TryGetValue(stepNumber, out string? label) ? label : $"step {stepNumber}";
    }
}
