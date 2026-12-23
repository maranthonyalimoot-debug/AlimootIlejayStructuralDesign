// Step02Modal.cs - STEP 2: modal results.
//
// Used by: StepList.cs.
//
// What it does
//     1. Sum of mass participation in X and in Y must be at least 90 %
//        (NSCP 208.6.5.2 (verify) / UBC 1631.5.2). Below 90 % = BLOCK: add modes in ETABS.
//     2. Fundamental period in each direction = period of the mode with the largest UX (or UY).
//        This is the Method B period (NSCP 208.5.2.2 (verify) / UBC 1630.2.2 Method B).
//     3. WARN if mode 1 is mainly torsional (RZ larger than UX and UY).
//
// ETABS tables read
//     "Modal Participating Mass Ratios"
//
// Shared values read     none
// Shared values written  PeriodT_s["x"], PeriodT_s["y"], ModalSum["x"], ModalSum["y"]

namespace SeismicWizard.Steps;

public class Step02Modal : IStep
{
    public string Title => "2 - Modal Results";

    public string[] Needs => Array.Empty<string>();

    public string[] Writes => new[] { nameof(Shared.PeriodT_s), nameof(Shared.ModalSum) };

    private const string ModalTable = "Modal Participating Mass Ratios";
    private const int ModesToShow = 12;

    public StepResult Run(IModel model, Shared shared)
    {
        StepResult result = new(Title);
        List<Row> rows = EtabsTables.ReadTable(model, ModalTable, result);
        List<Row> modes = RowsOfModalCase(rows, result);
        if (modes.Count == 0)
        {
            return result;
        }
        if (!CheckMassParticipation(modes, shared, result))
        {
            return result;
        }
        FindPeriods(modes, shared, result);
        CheckFirstMode(modes, result);
        AddModeTable(modes, result);
        return result;
    }

    // ============================================================================ reading
    /// <summary>Mode number of a row (0 if blank, so such a row sorts first).</summary>
    private static double ModeNumber(Row row)
    {
        return EtabsTables.ToNumber(row.Get("Mode"), 0.0);
    }

    /// <summary>The different modal case names in the table.</summary>
    private static List<string> CaseNames(List<Row> rows)
    {
        List<string> caseNames = new();
        foreach (Row row in rows)
        {
            string name = EtabsTables.Text(row, "Case");
            if (name != "" && EtabsTables.FindName(caseNames, name) == null)
            {
                caseNames.Add(name);
            }
        }
        return caseNames;
    }

    /// <summary>Rows of the modal case named in Settings.ModalCase (or the only modal case), sorted by mode.</summary>
    private static List<Row> RowsOfModalCase(List<Row> rows, StepResult result)
    {
        List<Row> modes = EtabsTables.RowsWhere(rows, "Case", Settings.ModalCase);    // not case sensitive
        if (modes.Count == 0)
        {
            List<string> caseNames = CaseNames(rows);
            if (caseNames.Count != 1)
            {
                string casesText = caseNames.Count > 0 ? string.Join(", ", caseNames) : "none";
                result.AddMessage(Status.Block, $"Modal case '{Settings.ModalCase}' was not found (cases in the " +
                                                $"table: {casesText}). Set ModalCase in " +
                                                "Settings.cs, then Re-check.");
                return new List<Row>();
            }
            modes = EtabsTables.RowsWhere(rows, "Case", caseNames[0]);
            result.AddMessage(Status.Note, $"Modal case '{Settings.ModalCase}' was not found; the only modal case " +
                                           $"'{caseNames[0]}' was used.");
        }
        // OrderBy keeps rows with the same mode number in table order (like Python's sort).
        return modes.OrderBy(ModeNumber).ToList();
    }

    // ============================================================================ checks
    /// <summary>Sum UX and Sum UY of the LAST mode must be >= 0.90. Returns false if they cannot be read.</summary>
    private static bool CheckMassParticipation(List<Row> modes, Shared shared, StepResult result)
    {
        Row lastMode = modes[modes.Count - 1];
        double? modalSumUx = EtabsTables.Number(lastMode, "SumUX");
        double? modalSumUy = EtabsTables.Number(lastMode, "SumUY");
        if (modalSumUx == null || modalSumUy == null)
        {
            result.AddMessage(Status.Block, $"Mode {(int)ModeNumber(lastMode)}: 'SumUX' or 'SumUY' in " +
                                            $"'{ModalTable}' is blank or not a number. Re-run the analysis, " +
                                            "then Re-check.");
            return false;
        }
        shared.ModalSum = new Dictionary<string, double>
        {
            ["x"] = modalSumUx.Value,
            ["y"] = modalSumUy.Value,
        };

        string limitText = $">= {Settings.ModalMassMinimum:F2}";
        Status statusX = modalSumUx.Value >= Settings.ModalMassMinimum ? Status.Pass : Status.Block;
        Status statusY = modalSumUy.Value >= Settings.ModalMassMinimum ? Status.Pass : Status.Block;
        result.AddLine("Number of modes", modes.Count);
        result.AddLine("Sum of mass participation UX", Math.Round(modalSumUx.Value, 4), "", limitText, statusX);
        result.AddLine("Sum of mass participation UY", Math.Round(modalSumUy.Value, 4), "", limitText, statusY);
        if (statusX == Status.Block || statusY == Status.Block)
        {
            result.AddMessage(Status.Block, "Mass participation is below 90% (NSCP 208.6.5.2 (verify)). Add modes " +
                                            "to the modal case in ETABS (or use Ritz vectors), run, then Re-check.");
        }
        Log.Write($"Modal sums: UX = {modalSumUx}, UY = {modalSumUy}");
        return true;
    }

    /// <summary>The mode row with the largest value in `column` (e.g. "UX"). Blank cells count as 0.</summary>
    private static Row ModeWithLargest(List<Row> modes, string column)
    {
        Row bestRow = modes[0];
        foreach (Row row in modes)
        {
            if (EtabsTables.ToNumber(row.Get(column), 0.0) > EtabsTables.ToNumber(bestRow.Get(column), 0.0))
            {
                bestRow = row;
            }
        }
        return bestRow;
    }

    /// <summary>Fundamental period per direction = period of the mode with the largest participation.</summary>
    private static void FindPeriods(List<Row> modes, Shared shared, StepResult result)
    {
        Dictionary<string, double> periodT_s = new();
        foreach (string direction in new[] { "x", "y" })
        {
            string column = "U" + direction.ToUpperInvariant();
            Row modeRow = ModeWithLargest(modes, column);
            double? periodT = EtabsTables.Number(modeRow, "Period");
            int modeNumber = (int)ModeNumber(modeRow);
            if (periodT == null)
            {
                result.AddMessage(Status.Block, $"Mode {modeNumber}: 'Period' in '{ModalTable}' is blank or not a " +
                                                "number. Re-run the analysis, then Re-check.");
                continue;
            }
            periodT_s[direction] = periodT.Value;
            result.AddLine($"Period T in {direction.ToUpperInvariant()} (mode {modeNumber}, {column} = " +
                           $"{EtabsTables.ToNumber(modeRow.Get(column), 0.0):F3})", Math.Round(periodT.Value, 3), "s");
            Log.Write($"Period T_{direction} = {periodT} s (mode {modeNumber})");
        }
        // Later steps need BOTH periods: only write them when both were found (else this step is BLOCK).
        if (periodT_s.Count == 2)
        {
            shared.PeriodT_s = periodT_s;
        }
    }

    /// <summary>"X", "Y" or "Torsion (RZ)": which of UX, UY, RZ is largest for this mode.</summary>
    private static string MainDirection(Row row)
    {
        double ux = EtabsTables.ToNumber(row.Get("UX"), 0.0);
        double uy = EtabsTables.ToNumber(row.Get("UY"), 0.0);
        double rz = EtabsTables.ToNumber(row.Get("RZ"), 0.0);
        if (rz > ux && rz > uy)
        {
            return "Torsion (RZ)";
        }
        if (ux >= uy)
        {
            return "X";
        }
        return "Y";
    }

    /// <summary>WARN if mode 1 is torsional. NOTE which of modes 2 and 3 are torsional.</summary>
    private static void CheckFirstMode(List<Row> modes, StepResult result)
    {
        if (MainDirection(modes[0]) == "Torsion (RZ)")
        {
            result.AddMessage(Status.Warn, "Mode 1 is mainly torsional (RZ is larger than UX and UY). This " +
                                           "usually means the lateral system is torsionally flexible. Review the " +
                                           "layout of walls/frames.");
        }
        for (int index = 1; index < modes.Count && index < 3; index++)     // modes 2 and 3
        {
            if (MainDirection(modes[index]) == "Torsion (RZ)")
            {
                result.AddMessage(Status.Note, $"Mode {(int)ModeNumber(modes[index])} is mainly torsional.");
            }
        }
    }

    /// <summary>The first ModesToShow modes, as ETABS gives them.</summary>
    private static void AddModeTable(List<Row> modes, StepResult result)
    {
        List<List<object?>> tableRows = new();
        for (int index = 0; index < modes.Count && index < ModesToShow; index++)
        {
            Row row = modes[index];
            tableRows.Add(new List<object?>
            {
                (int)ModeNumber(row),
                EtabsTables.Number(row, "Period"),
                EtabsTables.Number(row, "UX"),
                EtabsTables.Number(row, "UY"),
                EtabsTables.Number(row, "RZ"),
                EtabsTables.Number(row, "SumUX"),
                EtabsTables.Number(row, "SumUY"),
                MainDirection(row),
            });
        }
        result.AddTable($"First {tableRows.Count} modes",
                        new List<string> { "Mode", "Period (s)", "UX", "UY", "RZ", "Sum UX", "Sum UY", "Main direction" },
                        tableRows);
    }
}
