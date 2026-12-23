// ExcelExport.cs - write the step results to an Excel workbook (.xlsx).
//
// Used by: the window ("Export Excel" button) and the command-line runner (SeismicWizard.Cli --out).
// Port of export_excel.py. ETABS tables read: none (it only prints StepResults).
//
// The workbook has:
//     "Summary"        one row per step: step, status, key message; below it an "Inputs" block
//                      with every value of the UserInputs (if given)
//     one sheet per step: the result lines, the messages, then every detail table
//
//     ExcelExport.Write(results, "My model", @"output\checks.xlsx", shared.UserInputs);
//
// SafeSheetName and SetColumnWidths are also used by RawTablesExport.cs.

using System.Collections;
using System.Globalization;
using System.Reflection;
using ClosedXML.Excel;

namespace SeismicWizard.Exports;

public static class ExcelExport
{
    public const string ReportTitle = "ETABS Helper for NSCP 2015 – Seismic";

    // Fill colour (hex RGB) for each status cell.
    public static readonly Dictionary<string, string> StatusColors = new()
    {
        ["PASS"] = "C6EFCE",      // green
        ["NOTE"] = "DDEBF7",      // blue
        ["WARN"] = "FFE699",      // amber
        ["FAIL"] = "FFC7CE",      // red
        ["BLOCK"] = "C00000",     // dark red (white text)
    };

    private const string HeaderFill = "D9D9D9";
    private const int TitleFontSize = 14;
    private const int MaxColumnWidth = 60;

    // Characters Excel does not allow in a sheet name.
    private const string IllegalSheetCharacters = "[]:*?/\\";

    // ================================================================= main method
    /// <summary>Write all results to `path` (steps that have not run are left out).
    /// userInputs: printed in an "Inputs" block on the Summary sheet (null = left out).</summary>
    public static void Write(List<StepResult> results, string modelName, string path, UserInputs? userInputs = null)
    {
        List<StepResult> finished = OnlyFinished(results);
        using XLWorkbook workbook = new();

        IXLWorksheet summarySheet = workbook.Worksheets.Add("Summary");
        int nextRow = WriteSummarySheet(summarySheet, finished, modelName);
        WriteInputs(summarySheet, userInputs, nextRow + 1);
        SetColumnWidths(summarySheet);

        List<string> usedSheetNames = new() { "Summary" };
        foreach (StepResult result in finished)
        {
            string sheetName = SafeSheetName(result.Title, usedSheetNames);
            usedSheetNames.Add(sheetName);
            IXLWorksheet stepSheet = workbook.Worksheets.Add(sheetName);
            WriteStepSheet(stepSheet, result);
        }

        MakeFolderFor(path);
        workbook.SaveAs(path);
        Log.Write($"Excel report written: {path}", show: true);
    }

    /// <summary>Leave out the steps that have not run (null). The list type says "no nulls",
    /// but a caller may pass session.Results as it is, so we check anyway.</summary>
    public static List<StepResult> OnlyFinished(List<StepResult> results)
    {
        List<StepResult> finished = new();
        foreach (StepResult? result in results)
        {
            if (result != null)
            {
                finished.Add(result);
            }
        }
        return finished;
    }

    /// <summary>Create the folder the file goes into (if it is not there yet).</summary>
    public static void MakeFolderFor(string path)
    {
        string? folder = Path.GetDirectoryName(Path.GetFullPath(path));
        if (!string.IsNullOrEmpty(folder))
        {
            Directory.CreateDirectory(folder);
        }
    }

    // ================================================================= sheet names
    /// <summary>
    /// Excel sheet names: at most 31 characters, none of [ ] : * ? / \ and no duplicates
    /// (Excel ignores upper/lower case). "2 - Modal Results" stays "2 - Modal Results".
    /// </summary>
    public static string SafeSheetName(string title, List<string> usedNames)
    {
        string clean = "";
        foreach (char character in title)
        {
            clean += IllegalSheetCharacters.Contains(character) ? '-' : character;
        }
        clean = clean.Trim().Trim('\'');
        if (clean.Length > 31)
        {
            clean = clean.Substring(0, 31);
        }
        if (clean == "")
        {
            clean = "Step";
        }

        string name = clean;
        int number = 2;
        while (NameIsUsed(name, usedNames))
        {
            string ending = $" ({number})";
            string start = clean.Length > 31 - ending.Length ? clean.Substring(0, 31 - ending.Length) : clean;
            name = start + ending;
            number++;
        }
        return name;
    }

    private static bool NameIsUsed(string name, List<string> usedNames)
    {
        foreach (string used in usedNames)
        {
            if (string.Equals(used, name, StringComparison.OrdinalIgnoreCase))
            {
                return true;
            }
        }
        return false;
    }

    // ================================================================= Summary sheet
    private static int WriteSummarySheet(IXLWorksheet sheet, List<StepResult> results, string modelName)
    {
        sheet.Cell("A1").Value = ReportTitle;
        sheet.Cell("A1").Style.Font.Bold = true;
        sheet.Cell("A1").Style.Font.FontSize = TitleFontSize;
        sheet.Cell("A2").Value = $"Model: {modelName}";
        sheet.Cell("A3").Value = $"Exported: {DateTime.Now:yyyy-MM-dd HH:mm}";
        sheet.Cell("A4").Value = "Overall status:";
        sheet.Cell("B4").Value = WizardRunner.OverallStatus(results);
        ColorStatusCell(sheet.Cell("B4"));

        int headerRow = 6;
        WriteHeaderRow(sheet, headerRow, new List<string> { "Step", "Status", "Key message" });
        int rowNumber = headerRow + 1;
        foreach (StepResult result in results)
        {
            sheet.Cell(rowNumber, 1).Value = result.Title;
            sheet.Cell(rowNumber, 2).Value = StatusText.Upper(result.Status);
            ColorStatusCell(sheet.Cell(rowNumber, 2));
            sheet.Cell(rowNumber, 3).Value = WizardRunner.KeyMessage(result);
            rowNumber++;
        }

        sheet.SheetView.FreezeRows(headerRow);      // the header row stays visible when you scroll
        return rowNumber;
    }

    /// <summary>The "Inputs" block: one row per user input (name, value). Nothing if userInputs is null.</summary>
    private static int WriteInputs(IXLWorksheet sheet, UserInputs? userInputs, int rowNumber)
    {
        if (userInputs == null)
        {
            return rowNumber;
        }
        sheet.Cell(rowNumber, 1).Value = "Inputs";
        sheet.Cell(rowNumber, 1).Style.Font.Bold = true;
        rowNumber++;
        WriteHeaderRow(sheet, rowNumber, new List<string> { "Input", "Value" });
        rowNumber++;
        foreach ((string name, object? value) in InputValues(userInputs))
        {
            sheet.Cell(rowNumber, 1).Value = name;
            SetCellValue(sheet.Cell(rowNumber, 2), value);
            rowNumber++;
        }
        return rowNumber;
    }

    /// <summary>
    /// Every public property of UserInputs as (name, value), in the order they are written in
    /// UserInputs.cs. Python kept the inputs in a dictionary; in C# they are properties, so we
    /// list them with reflection (then a new input appears in the reports without changing this file).
    /// A dictionary (the chosen loads) becomes one text: "pattern_design_x = EQX; ...".
    /// Also used by PdfExport.
    /// </summary>
    public static List<(string Name, object? Value)> InputValues(UserInputs userInputs)
    {
        List<(string, object?)> values = new();
        foreach (PropertyInfo property in typeof(UserInputs).GetProperties(BindingFlags.Public | BindingFlags.Instance))
        {
            object? value = property.GetValue(userInputs);
            if (value is IDictionary dictionary)
            {
                value = DictionaryText(dictionary);
            }
            values.Add((property.Name, value));
        }
        return values;
    }

    private static string DictionaryText(IDictionary dictionary)
    {
        if (dictionary.Count == 0)
        {
            return "(none chosen - the wizard guesses)";
        }
        List<string> parts = new();
        foreach (DictionaryEntry entry in dictionary)
        {
            parts.Add($"{entry.Key} = {entry.Value}");
        }
        return string.Join("; ", parts);
    }

    // ================================================================= one sheet per step
    private static void WriteStepSheet(IXLWorksheet sheet, StepResult result)
    {
        sheet.Cell("A1").Value = result.Title;
        sheet.Cell("A1").Style.Font.Bold = true;
        sheet.Cell("A1").Style.Font.FontSize = TitleFontSize;
        sheet.Cell("A2").Value = "Status:";
        sheet.Cell("B2").Value = StatusText.Upper(result.Status);
        ColorStatusCell(sheet.Cell("B2"));

        int rowNumber = 4;
        rowNumber = WriteLines(sheet, result.Lines, rowNumber);
        rowNumber = WriteMessages(sheet, result.Messages, rowNumber + 1);
        foreach (DetailTable table in result.Tables)
        {
            rowNumber = WriteDetailTable(sheet, table, rowNumber + 1);
        }
        if (result.TablesUsed.Count > 0)
        {
            sheet.Cell(rowNumber + 1, 1).Value = "ETABS tables used:";
            sheet.Cell(rowNumber + 1, 1).Style.Font.Bold = true;
            sheet.Cell(rowNumber + 1, 2).Value = string.Join(", ", result.TablesUsed);
        }

        sheet.SheetView.FreezeRows(3);              // title and status stay visible
        SetColumnWidths(sheet);
    }

    /// <summary>The key results table. Returns the next free row.</summary>
    private static int WriteLines(IXLWorksheet sheet, List<ResultLine> lines, int rowNumber)
    {
        WriteHeaderRow(sheet, rowNumber, new List<string> { "Item", "Value", "Unit", "Limit", "Status" });
        rowNumber++;
        foreach (ResultLine line in lines)
        {
            sheet.Cell(rowNumber, 1).Value = line.Label;
            SetCellValue(sheet.Cell(rowNumber, 2), line.Value);
            sheet.Cell(rowNumber, 3).Value = line.Unit;
            SetCellValue(sheet.Cell(rowNumber, 4), line.Limit);
            sheet.Cell(rowNumber, 5).Value = StatusText.Upper(line.Status);
            ColorStatusCell(sheet.Cell(rowNumber, 5));
            rowNumber++;
        }
        return rowNumber;
    }

    /// <summary>Messages: status in column A, sentence in column B. Returns the next free row.</summary>
    private static int WriteMessages(IXLWorksheet sheet, List<StepMessage> messages, int rowNumber)
    {
        if (messages.Count == 0)
        {
            return rowNumber;
        }
        sheet.Cell(rowNumber, 1).Value = "Messages";
        sheet.Cell(rowNumber, 1).Style.Font.Bold = true;
        rowNumber++;
        foreach (StepMessage message in messages)
        {
            sheet.Cell(rowNumber, 1).Value = StatusText.Upper(message.Status);
            ColorStatusCell(sheet.Cell(rowNumber, 1));
            sheet.Cell(rowNumber, 2).Value = message.Text;
            sheet.Cell(rowNumber, 2).Style.Alignment.WrapText = false;   // one long line, easy to read
            rowNumber++;
        }
        return rowNumber;
    }

    /// <summary>A detail table with its title above it. Returns the next free row.</summary>
    private static int WriteDetailTable(IXLWorksheet sheet, DetailTable table, int rowNumber)
    {
        sheet.Cell(rowNumber, 1).Value = table.Title;
        sheet.Cell(rowNumber, 1).Style.Font.Bold = true;
        rowNumber++;
        WriteHeaderRow(sheet, rowNumber, table.Headers);
        rowNumber++;
        foreach (List<object?> row in table.Rows)
        {
            for (int index = 0; index < row.Count; index++)
            {
                IXLCell cell = sheet.Cell(rowNumber, index + 1);
                SetCellValue(cell, row[index]);
                ColorStatusCell(cell);              // only colours PASS / NOTE / WARN / FAIL / BLOCK
            }
            rowNumber++;
        }
        return rowNumber;
    }

    // ================================================================= small formatting helpers
    private static void WriteHeaderRow(IXLWorksheet sheet, int rowNumber, List<string> headers)
    {
        for (int index = 0; index < headers.Count; index++)
        {
            IXLCell cell = sheet.Cell(rowNumber, index + 1);
            cell.Value = headers[index];
            cell.Style.Font.Bold = true;
            cell.Style.Fill.BackgroundColor = XLColor.FromHtml("#" + HeaderFill);
        }
    }

    /// <summary>
    /// Put a value in a cell. Numbers stay numbers (so Excel can calculate with them);
    /// true/false become Yes/No; a Status becomes "PASS" etc.; null leaves the cell empty.
    /// </summary>
    public static void SetCellValue(IXLCell cell, object? value)
    {
        switch (value)
        {
            case null:
                return;
            case bool flag:
                cell.Value = flag ? "Yes" : "No";
                return;
            case Status status:
                cell.Value = StatusText.Upper(status);
                return;
            case double number:
                cell.Value = number;
                return;
            case float number:
                cell.Value = number;
                return;
            case int number:
                cell.Value = number;
                return;
            case long number:
                cell.Value = number;
                return;
            case decimal number:
                cell.Value = number;
                return;
            default:
                cell.Value = value.ToString() ?? "";
                return;
        }
    }

    /// <summary>Colour a cell that contains PASS / NOTE / WARN / FAIL / BLOCK. Other cells are left alone.</summary>
    public static void ColorStatusCell(IXLCell cell)
    {
        string text = cell.GetString();
        if (!StatusColors.TryGetValue(text, out string? color))
        {
            return;
        }
        cell.Style.Fill.BackgroundColor = XLColor.FromHtml("#" + color);
        cell.Style.Font.Bold = true;
        if (text == "BLOCK")
        {
            cell.Style.Font.FontColor = XLColor.White;      // white on dark red
        }
    }

    /// <summary>Make each column as wide as its longest text (but not wider than MaxColumnWidth).
    /// Row 1 is skipped: the big title there may spill over into the next columns.</summary>
    public static void SetColumnWidths(IXLWorksheet sheet)
    {
        Dictionary<int, int> widths = new();
        foreach (IXLCell cell in sheet.CellsUsed())
        {
            if (cell.Address.RowNumber == 1 || cell.IsEmpty())
            {
                continue;
            }
            int column = cell.Address.ColumnNumber;
            int length = CellTextLength(cell);
            if (length > widths.GetValueOrDefault(column, 0))
            {
                widths[column] = length;
            }
        }
        foreach (KeyValuePair<int, int> width in widths)
        {
            sheet.Column(width.Key).Width = Math.Min(width.Value + 2, MaxColumnWidth);
        }
    }

    /// <summary>How many characters the cell shows (numbers as Python would print them, e.g. "1234.5678").</summary>
    private static int CellTextLength(IXLCell cell)
    {
        XLCellValue value = cell.Value;
        if (value.IsNumber)
        {
            return value.GetNumber().ToString(CultureInfo.InvariantCulture).Length;
        }
        return cell.GetString().Length;
    }
}
