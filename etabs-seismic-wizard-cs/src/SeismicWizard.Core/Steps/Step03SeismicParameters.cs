// Step03SeismicParameters.cs - STEP 3: seismic parameters of the auto-seismic patterns.
//
// Used by: StepList.cs.
//
// What it does
//     1. Reads Z, soil type, Na, Nv, Ca, Cv, I, R, Ct, eccentricity, near-source type and distance,
//        period type and story range from the design X "(1/3)" row (that row holds the real Na and
//        Nv; the parent row only has placeholders). A blank number = BLOCK naming the column.
//     2. Recomputes Na, Nv (NSCP Tables 208-4, 208-5) and Ca, Cv (Tables 208-7, 208-8) and compares
//        them with ETABS. A difference of more than Settings.SeismicParameterMatchTolerance = FAIL.
//     3. Checks that the design Y pattern uses the same parameters as design X (WARN if not).
//     4. If a response spectrum function table was exported, compares its Ca / Cv.
//     5. If "Load Case Definitions - Response Spectrum" was exported: checks that the RS cases use
//        scale factor g I / R and the CQC modal combination (NOTE / WARN only).
//     6. Converts Ct to SI units if the user says it is in ft units.
//     ETABS also has a "Seismic Zone factor" column; its meaning is unclear, so it is ignored.
//
// ETABS tables read
//     "Load Pattern Definitions - Auto Seismic - UBC 97" (already read in step 0, kept in Shared),
//     a "Functions - Response Spectrum ..." table (optional),
//     "Load Case Definitions - Response Spectrum" (optional)
//
// Shared values read     Patterns, AutoSeismic, RsCases (optional), UserInputs
// Shared values written  SeismicParams

namespace SeismicWizard.Steps;

public class Step03SeismicParameters : IStep
{
    public string Title => "3 - Seismic Parameters";

    public string[] Needs => new[] { nameof(Shared.Patterns), nameof(Shared.AutoSeismic) };

    public string[] Writes => new[] { nameof(Shared.SeismicParams) };

    private const string AutoSeismicTable = "Load Pattern Definitions - Auto Seismic - UBC 97";
    private const string RsCaseTable = "Load Case Definitions - Response Spectrum";

    // Numbers that must be in the auto-seismic row: name -> ETABS column names
    // (the first one that exists is used; ETABS versions spell some columns differently).
    private static readonly Dictionary<string, string[]> RequiredNumbers = new()
    {
        ["Z"] = new[] { "Z" },
        ["Na"] = new[] { "Na" },
        ["Nv"] = new[] { "Nv" },
        ["Ca"] = new[] { "Ca" },
        ["Cv"] = new[] { "Cv" },
        ["I"] = new[] { "I" },
        ["R"] = new[] { "R" },
        ["Ct"] = new[] { "Ct" },
        ["eccentricity_ratio"] = new[] { "Ecc Ratio", "Eccentricity Ratio" },
    };

    // The values that must be the same in the X and Y patterns: label -> ETABS column.
    private static readonly Dictionary<string, string> ParametersToCompare = new()
    {
        ["Z"] = "Z", ["Soil type"] = "Soil Type", ["Ca"] = "Ca", ["Cv"] = "Cv", ["Na"] = "Na", ["Nv"] = "Nv",
        ["I"] = "I", ["R"] = "R", ["Ct"] = "Ct", ["Eccentricity ratio"] = "Ecc Ratio",
    };

    public StepResult Run(IModel model, Shared shared)
    {
        StepResult result = new(Title);
        UserInputs userInputs = shared.UserInputs;
        string designX = shared.Patterns!["design_x"];
        string designY = shared.Patterns!["design_y"];
        Row rowX = RowWithRealValues(shared, designX, result);
        Row rowY = RowWithRealValues(shared, designY, result);

        SeismicParams? parameters = ReadParameters(rowX, designX, userInputs, result);
        if (parameters == null)
        {
            return result;
        }
        shared.SeismicParams = parameters;
        ReportParameters(rowX, parameters, userInputs, designX, result);
        CheckZoneFactor(parameters, result);
        CheckNearSourceFactors(parameters, result);
        CheckCaCv(parameters, result);
        CompareXAndY(rowX, rowY, designX, designY, result);
        CompareRsFunction(model, parameters, result);
        CheckRsCaseDefinitions(model, shared, parameters, result);
        return result;
    }

    // ============================================================================ reading
    /// <summary>The "(1/3)" variant row (it holds the real Na, Nv). Falls back to the parent row.</summary>
    private static Row RowWithRealValues(Shared shared, string patternName, StepResult result)
    {
        AutoSeismicGroup group = shared.AutoSeismic![patternName];
        if (group.Variants.Count > 0)
        {
            return group.Variants[0];
        }
        result.AddMessage(Status.Warn, $"Pattern '{patternName}' has no '(1/3)' row, so the parent row was used. " +
                                       "Its Na/Nv may be placeholders. Re-run the analysis, then Re-check.");
        return group.Parent;
    }

    /// <summary>{name: number} for RequiredNumbers. null (and a BLOCK) if any cell is blank or text.</summary>
    private static Dictionary<string, double>? ReadRequiredNumbers(Row row, string patternName, StepResult result)
    {
        Dictionary<string, double> numbers = new();
        List<string> missingColumns = new();
        foreach (KeyValuePair<string, string[]> item in RequiredNumbers)
        {
            double? number = EtabsTables.ToNumber(EtabsTables.GetValue(row, item.Value));   // try each column name
            if (number == null)
            {
                missingColumns.Add(item.Value[0]);
            }
            else
            {
                numbers[item.Key] = number.Value;
            }
        }
        if (missingColumns.Count > 0)
        {
            result.AddMessage(Status.Block, $"Pattern '{patternName}' in '{AutoSeismicTable}': " +
                                            $"{string.Join(", ", missingColumns)} blank or not a number. Fill them in the " +
                                            "auto-seismic load pattern in ETABS, run, then Re-check.");
            return null;
        }
        return numbers;
    }

    /// <summary>The SeismicParams (see Shared.cs), or null if numbers are missing.</summary>
    private static SeismicParams? ReadParameters(Row row, string patternName, UserInputs userInputs, StepResult result)
    {
        Dictionary<string, double>? numbers = ReadRequiredNumbers(row, patternName, result);
        if (numbers == null)
        {
            return null;
        }
        double Ct_SI;
        if (userInputs.CtIsInFtUnits)
        {
            Ct_SI = Nscp2015.CtFtToSi(numbers["Ct"]);        // Ct_SI = Ct_ft / 0.3048^0.75
        }
        else
        {
            Ct_SI = numbers["Ct"];
        }
        SeismicParams parameters = new()
        {
            Z = numbers["Z"],
            SoilType = EtabsTables.Text(row, "Soil Type").ToUpperInvariant(),
            Na = numbers["Na"],
            Nv = numbers["Nv"],
            Ca = numbers["Ca"],
            Cv = numbers["Cv"],
            I = numbers["I"],
            R = numbers["R"],
            Ct_SI = Ct_SI,
            EccentricityRatio = numbers["eccentricity_ratio"],
            SourceType = EtabsTables.Text(row, "Source Type").ToUpperInvariant(),
            SourceDistance_km = EtabsTables.Number(row, "Source Distance"),     // null = not given
            Zone = userInputs.SeismicZone,
        };
        Log.Write($"Seismic parameters: Z {parameters.Z}, soil {parameters.SoilType}, Na {parameters.Na}, " +
                  $"Nv {parameters.Nv}, Ca {parameters.Ca}, Cv {parameters.Cv}, I {parameters.I}, R {parameters.R}, " +
                  $"Ct_SI {parameters.Ct_SI}, e {parameters.EccentricityRatio}, zone {parameters.Zone}");
        return parameters;
    }

    // ============================================================================ report
    /// <summary>The parameter table and the key result lines.</summary>
    private static void ReportParameters(Row row, SeismicParams parameters, UserInputs userInputs, string patternName,
        StepResult result)
    {
        result.AddTable($"Seismic parameters of '{patternName}' (as set in ETABS)",
                        new List<string> { "Parameter", "Value", "Unit" },
                        ParameterTableRows(row, parameters, userInputs));
        result.AddLine("Importance factor I", parameters.I);
        result.AddLine("R", parameters.R);
        result.AddLine("Ct (SI)", Math.Round(parameters.Ct_SI, 6));
        result.AddLine("Eccentricity ratio in ETABS", parameters.EccentricityRatio);
    }

    /// <summary>Rows [parameter, value, unit] of the parameter table.</summary>
    private static List<List<object?>> ParameterTableRows(Row row, SeismicParams parameters, UserInputs userInputs)
    {
        string ctUnitText;
        if (userInputs.CtIsInFtUnits)
        {
            ctUnitText = "ft units, converted below";
        }
        else
        {
            ctUnitText = "already SI units";
        }
        return new List<List<object?>>
        {
            new() { "Seismic zone (your input)", parameters.Zone, "" },
            new() { "Zone factor Z", parameters.Z, "" },
            new() { "Soil profile type", parameters.SoilType, "" },
            new() { "Near-source type", parameters.SourceType, "" },
            new() { "Distance to source", parameters.SourceDistance_km, "km" },
            new() { "Na", parameters.Na, "" },
            new() { "Nv", parameters.Nv, "" },
            new() { "Ca", parameters.Ca, "" },
            new() { "Cv", parameters.Cv, "" },
            new() { "Importance factor I", parameters.I, "" },
            new() { "R", parameters.R, "" },
            new() { $"Ct as typed in ETABS ({ctUnitText})", EtabsTables.Number(row, "Ct"), "" },
            new() { "Ct in SI units (hn in m)", Math.Round(parameters.Ct_SI, 6), "" },
            new() { "Eccentricity ratio", parameters.EccentricityRatio, "" },
            new() { "Period type", EtabsTables.Text(row, "Period Type"), "" },
            new() { "Coefficient option", EtabsTables.Text(row, "Coefficient Option"), "" },
            new() { "Top Story", EtabsTables.Text(row, "Top Story"), "" },
            new() { "Bottom Story", EtabsTables.Text(row, "Bottom Story"), "" },
        };
    }

    // ============================================================================ checks
    /// <summary>|a - b| / |b|  (just |a| when b is 0).</summary>
    private static double RelativeDifference(double valueA, double valueB)
    {
        if (valueB == 0)
        {
            return Math.Abs(valueA);
        }
        return Math.Abs(valueA - valueB) / Math.Abs(valueB);
    }

    /// <summary>One PASS / FAIL (or WARN) line comparing an ETABS value with the code value.</summary>
    private static void CompareLine(string label, double etabsValue, double codeValue, StepResult result,
        Status statusIfDifferent = Status.Fail)
    {
        double tolerance = Settings.SeismicParameterMatchTolerance;
        Status status;
        if (RelativeDifference(etabsValue, codeValue) <= tolerance)
        {
            status = Status.Pass;
        }
        else
        {
            status = statusIfDifferent;
        }
        result.AddLine($"{label}: ETABS {etabsValue:F4} vs code", Math.Round(codeValue, 4), "",
                       $"within {tolerance * 100:F1}%", status);
        if (status != Status.Pass)
        {
            result.AddMessage(status, $"{label} in ETABS ({etabsValue:F4}) does not match the code " +
                                      $"({codeValue:F4}). Correct it in ETABS, run, then Re-check.");
        }
    }

    /// <summary>Zone 4 uses Z = 0.4, Zone 2 uses Z = 0.2 (NSCP Table 208-3).</summary>
    private static void CheckZoneFactor(SeismicParams parameters, StepResult result)
    {
        double? expectedZ = null;
        if (parameters.Zone == 4)
        {
            expectedZ = 0.4;
        }
        if (parameters.Zone == 2)
        {
            expectedZ = 0.2;
        }
        if (expectedZ != null && Math.Abs(parameters.Z - expectedZ.Value) > 1e-6)
        {
            result.AddMessage(Status.Warn, $"Z = {parameters.Z} in ETABS but Zone {parameters.Zone} uses Z = " +
                                           $"{expectedZ} (NSCP Table 208-3). Check the zone you entered and the " +
                                           "ETABS pattern.");
        }
    }

    /// <summary>Na, Nv from the source type and distance (NSCP Tables 208-4 and 208-5).</summary>
    private static void CheckNearSourceFactors(SeismicParams parameters, StepResult result)
    {
        if (parameters.SourceType == "" || parameters.SourceDistance_km == null)
        {
            result.AddMessage(Status.Note, "No near-source type/distance in ETABS, so Na and Nv were not " +
                                           "recomputed. Check them by hand.");
            return;
        }
        double NaCode;
        double NvCode;
        try
        {
            NaCode = Nscp2015.NaNearSource(parameters.SourceType, parameters.SourceDistance_km.Value);
            NvCode = Nscp2015.NvNearSource(parameters.SourceType, parameters.SourceDistance_km.Value);
        }
        catch (ArgumentException error)
        {
            result.AddMessage(Status.Fail, $"Na/Nv could not be computed: {error.Message}");
            return;
        }
        CompareLine("Na", parameters.Na, NaCode, result);
        CompareLine("Nv", parameters.Nv, NvCode, result);
    }

    /// <summary>Ca, Cv from soil type, Z and Na/Nv (NSCP Tables 208-7 and 208-8).</summary>
    private static void CheckCaCv(SeismicParams parameters, StepResult result)
    {
        double CaCode;
        double CvCode;
        try
        {
            CaCode = Nscp2015.CaCoefficient(parameters.SoilType, parameters.Z, parameters.Na);
            CvCode = Nscp2015.CvCoefficient(parameters.SoilType, parameters.Z, parameters.Nv);
        }
        catch (ArgumentException error)
        {
            result.AddMessage(Status.Fail, $"Ca/Cv could not be computed: {error.Message}");
            return;
        }
        CompareLine("Ca", parameters.Ca, CaCode, result);
        CompareLine("Cv", parameters.Cv, CvCode, result);
    }

    /// <summary>True if two table cells hold the same number (or the same text).</summary>
    private static bool SameValue(string? valueA, string? valueB)
    {
        double? numberA = EtabsTables.ToNumber(valueA);
        double? numberB = EtabsTables.ToNumber(valueB);
        if (numberA != null && numberB != null)
        {
            return Math.Abs(numberA.Value - numberB.Value) <= 1e-9 + 1e-6 * Math.Abs(numberB.Value);
        }
        return EtabsTables.SameName(valueA, valueB);
    }

    /// <summary>The design Y pattern should use the same seismic parameters as design X.</summary>
    private static void CompareXAndY(Row rowX, Row rowY, string designX, string designY, StepResult result)
    {
        List<string> different = new();
        foreach (KeyValuePair<string, string> item in ParametersToCompare)
        {
            string column = item.Value;
            if (!SameValue(rowX.Get(column), rowY.Get(column)))
            {
                different.Add($"{item.Key} ({EtabsTables.Text(rowX, column)} vs {EtabsTables.Text(rowY, column)})");
            }
        }
        if (different.Count > 0)
        {
            result.AddMessage(Status.Warn, $"'{designY}' does not use the same parameters as '{designX}': " +
                                           $"{string.Join(", ", different)}. Make them the same in ETABS unless intended.");
        }
        else
        {
            result.AddLine($"'{designY}' uses the same parameters as '{designX}'", "Yes");
        }
    }

    // ============================================================================ RS function (optional)
    /// <summary>Name of an exported response spectrum FUNCTION table, or "".</summary>
    private static string FindRsFunctionTable(IModel model)
    {
        foreach (string name in model.AvailableTableNames())
        {
            string lowerName = name.ToLowerInvariant();
            if (lowerName.Contains("response spectrum") && lowerName.Contains("function"))
            {
                return name;
            }
        }
        return "";
    }

    /// <summary>If the RS function table was exported, its Ca and Cv should match the pattern's.</summary>
    private static void CompareRsFunction(IModel model, SeismicParams parameters, StepResult result)
    {
        string tableName = FindRsFunctionTable(model);
        if (tableName == "")
        {
            result.AddMessage(Status.Note, "No response spectrum function table was exported, so the spectrum's " +
                                           "Ca/Cv were not checked. Export 'Functions - Response Spectrum - UBC 97' " +
                                           "to check them.");
            return;
        }
        List<Row> rows = EtabsTables.ReadTable(model, tableName, result, required: false);
        foreach (Row row in rows)
        {
            double? CaFunction = EtabsTables.ToNumber(EtabsTables.GetValue(row, "Ca", "Seismic Coefficient Ca"));
            double? CvFunction = EtabsTables.ToNumber(EtabsTables.GetValue(row, "Cv", "Seismic Coefficient Cv"));
            string functionName = EtabsTables.ToText(EtabsTables.GetValue(row, "Name", "Function"));
            if (CaFunction == null || CvFunction == null)
            {
                continue;
            }
            CompareLine($"RS function '{functionName}' Ca", CaFunction.Value, parameters.Ca, result);
            CompareLine($"RS function '{functionName}' Cv", CvFunction.Value, parameters.Cv, result);
            return;
        }
        result.AddMessage(Status.Note, $"Table '{tableName}' has no Ca/Cv columns. Check the spectrum by hand.");
    }

    // ============================================================================ RS case definitions (optional)
    /// <summary>{case name: its rows}. The Name is often only on the first row of a case: carry it forward.</summary>
    private static Dictionary<string, List<Row>> RowsPerRsCase(List<Row> rows)
    {
        Dictionary<string, List<Row>> cases = EtabsTables.NewNameDictionary<List<Row>>();
        string currentName = "";
        foreach (Row row in rows)
        {
            string name = EtabsTables.Text(row, "Name");
            if (name != "")
            {
                currentName = name;
            }
            if (currentName != "")
            {
                if (!cases.ContainsKey(currentName))
                {
                    cases[currentName] = new List<Row>();
                }
                cases[currentName].Add(row);
            }
        }
        return cases;
    }

    /// <summary>Scale factor = g I / R and CQC for SpecX / SpecY, if the table was exported.</summary>
    private static void CheckRsCaseDefinitions(IModel model, Shared shared, SeismicParams parameters, StepResult result)
    {
        List<Row> rows = EtabsTables.ReadTable(model, RsCaseTable, result, required: false);
        if (rows.Count == 0)
        {
            result.AddMessage(Status.Note, $"Export table '{RsCaseTable}' to check the RS cases' scale factor " +
                                           "(g I / R) and modal combination (CQC).");
            return;
        }
        Dictionary<string, List<Row>> cases = RowsPerRsCase(rows);
        foreach (string direction in new[] { "x", "y" })
        {
            string rsCase = shared.RsCases?.GetValueOrDefault(direction, "") ?? "";
            string? realName = EtabsTables.FindName(cases.Keys, rsCase);      // null if not defined / not found
            if (realName == null)
            {
                continue;
            }
            CheckRsScaleFactor(realName, cases[realName], parameters, result);
            CheckRsModalCombination(realName, cases[realName], result);
        }
    }

    /// <summary>Spectrum in g: scale factor = g I / R (m/s²). Different = WARN (it may be intended).</summary>
    private static void CheckRsScaleFactor(string caseName, List<Row> caseRows, SeismicParams parameters, StepResult result)
    {
        double expectedFactor = Settings.GravityG * parameters.I / parameters.R;   // SF = g I / R  (NSCP 208.6 (verify))
        foreach (Row row in caseRows)
        {
            double? factor = EtabsTables.ToNumber(EtabsTables.GetValue(row, "Scale Factor", "SF", "Load SF"));
            if (factor == null)
            {
                continue;
            }
            string loadName = EtabsTables.ToText(EtabsTables.GetValue(row, "Load Name", "Direction"));
            CompareLine($"RS case '{caseName}' {loadName} scale factor (g I / R)", factor.Value,
                        expectedFactor, result, statusIfDifferent: Status.Warn);
            return;
        }
        result.AddMessage(Status.Note, $"RS case '{caseName}': no 'Scale Factor' column found in " +
                                       $"'{RsCaseTable}'. Check that it is g I / R = {expectedFactor:F4}.");
    }

    /// <summary>The modal combination should be CQC (NSCP 208.6.5.6 (verify) / UBC 1631.5.6).</summary>
    private static void CheckRsModalCombination(string caseName, List<Row> caseRows, StepResult result)
    {
        string method = EtabsTables.ToText(EtabsTables.GetValue(caseRows[0], "Modal Combo", "Modal Combination",
                                                                "Modal Combo Method"));
        if (method == "")
        {
            result.AddMessage(Status.Note, $"RS case '{caseName}': no 'Modal Combo' column found. Check that the " +
                                           "modal combination is CQC.");
            return;
        }
        bool isCqc = EtabsTables.SameName(method, "CQC");
        result.AddLine($"RS case '{caseName}' modal combination", method, "", "CQC",
                       isCqc ? Status.Pass : Status.Warn);
        if (!isCqc)
        {
            result.AddMessage(Status.Warn, $"RS case '{caseName}' uses '{method}'. Use CQC where modes are closely " +
                                           "spaced (NSCP 208.6.5.6 (verify) / UBC 1631.5.6), unless intended.");
        }
    }
}
