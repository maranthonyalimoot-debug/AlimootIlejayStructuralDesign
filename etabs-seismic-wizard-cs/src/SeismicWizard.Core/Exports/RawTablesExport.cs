// RawTablesExport.cs - save the ETABS tables the steps used, exactly as ETABS gave them.
//
// Used by: the window ("Export ETABS tables used" button) and the command-line runner (--out).
// Port of export_raw_tables.py.
// ETABS tables read: every table named in result.TablesUsed (read again with EtabsTables.ReadTable).
//
// Each table goes on its own sheet in the same layout as ETABS "Export to Excel":
//     row 1:  TABLE:  Story Drifts
//     row 2:  column names
//     row 3:  units (left blank here - everything is kN, m, s)
//     row 4+: data
// So the file can be opened again with OfflineModel (SeismicWizard.Cli --offline that_file.xlsx).
//
// Why it is useful: anyone who checks your report can see the raw numbers behind it.

using System.Globalization;
using ClosedXML.Excel;

namespace SeismicWizard.Exports;

public static class RawTablesExport
{
    /// <summary>Re-read every table the steps used and write them to `path`.</summary>
    public static void Write(IModel model, List<StepResult> results, string path)
    {
        List<string> tableNames = TablesUsedBy(results);
        using XLWorkbook workbook = new();

        List<string> usedSheetNames = new();
        foreach (string tableName in tableNames)
        {
            List<Row> rows = EtabsTables.ReadTable(model, tableName, null, required: false);
            string sheetName = ExcelExport.SafeSheetName(tableName, usedSheetNames);
            usedSheetNames.Add(sheetName);
            WriteTableSheet(workbook.Worksheets.Add(sheetName), tableName, rows);
        }

        if (tableNames.Count == 0)
        {
            // A workbook must have at least one sheet.
            IXLWorksheet sheet = workbook.Worksheets.Add("No tables");
            sheet.Cell("A1").Value = "No step has been run yet, so no ETABS tables were used.";
        }

        ExcelExport.MakeFolderFor(path);
        workbook.SaveAs(path);
        Log.Write($"Raw ETABS tables written: {path} ({tableNames.Count} tables)", show: true);
    }

    /// <summary>All table names in result.TablesUsed of every result, each name once, in order.</summary>
    public static List<string> TablesUsedBy(List<StepResult> results)
    {
        List<string> names = new();
        foreach (StepResult? result in results)
        {
            if (result == null)
            {
                continue;                       // a step that has not run
            }
            foreach (string tableName in result.TablesUsed)
            {
                if (!names.Contains(tableName))
                {
                    names.Add(tableName);
                }
            }
        }
        return names;
    }

    /// <summary>The column names, in the order they first appear in the rows.</summary>
    public static List<string> ColumnNamesOf(List<Row> rows)
    {
        List<string> names = new();
        foreach (Row row in rows)
        {
            foreach (string column in row.Keys)
            {
                if (!names.Contains(column))
                {
                    names.Add(column);
                }
            }
        }
        return names;
    }

    /// <summary>One table in ETABS export layout (title, column names, units, data).</summary>
    private static void WriteTableSheet(IXLWorksheet sheet, string tableName, List<Row> rows)
    {
        List<string> columns = ColumnNamesOf(rows);
        sheet.Cell(1, 1).Value = $"TABLE:  {tableName}";
        sheet.Cell(1, 1).Style.Font.Bold = true;
        for (int index = 0; index < columns.Count; index++)
        {
            sheet.Cell(2, index + 1).Value = columns[index];
            sheet.Cell(2, index + 1).Style.Font.Bold = true;
        }
        if (columns.Count == 0)
        {
            // An empty row 2 would make the file unreadable offline, so write a note there.
            sheet.Cell(2, 1).Value = "(ETABS returned no rows for this table)";
        }
        // row 3 = units, left blank on purpose
        int rowNumber = 4;
        foreach (Row row in rows)
        {
            for (int index = 0; index < columns.Count; index++)
            {
                SetRawCell(sheet.Cell(rowNumber, index + 1), row.Get(columns[index]));
            }
            rowNumber++;
        }
        sheet.SheetView.FreezeRows(3);
        ExcelExport.SetColumnWidths(sheet);
    }

    /// <summary>
    /// ETABS gives every cell as text. A cell that is a plain number ("0.0009") is written as a
    /// NUMBER, so you can calculate with it in Excel. We only do that when the number turns back
    /// into exactly the same text, so OfflineModel reads the very same text again
    /// ("001" or "1.0" stay text; otherwise they would come back as "1").
    /// </summary>
    private static void SetRawCell(IXLCell cell, string? text)
    {
        if (text == null)
        {
            return;                             // blank cell
        }
        if (double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out double number)
            && number.ToString("R", CultureInfo.InvariantCulture) == text)
        {
            cell.Value = number;
            return;
        }
        cell.Value = text;
    }
}
