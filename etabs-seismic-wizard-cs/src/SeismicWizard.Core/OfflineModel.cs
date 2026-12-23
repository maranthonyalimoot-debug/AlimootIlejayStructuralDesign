// OfflineModel.cs - pretend to be ETABS, using tables exported to Excel.
//
// Why: you can run and debug every step at home, without ETABS open (or without a license).
//
// How to make the Excel file in ETABS:  File > Export > ETABS Tables to Excel (kN, m units).
// ETABS writes one sheet per table:
//     row 1:  TABLE:  Story Drifts       <- the table name
//     row 2:  column names
//     row 3:  units
//     row 4+: data
// You can pass one .xlsx file, or a folder with several .xlsx files.

using System.Globalization;
using ClosedXML.Excel;

namespace SeismicWizard;

public class OfflineModel : IModel
{
    private readonly Dictionary<string, List<Row>> _tables = EtabsTables.NewNameDictionary<List<Row>>();
    private readonly List<string> _displayNames = new();

    public string Name { get; }

    public OfflineModel(string path)
    {
        Name = Path.GetFileName(path.TrimEnd('/', '\\')) + " (offline)";
        foreach (string filePath in ExcelFiles(path))
        {
            LoadWorkbook(filePath);
        }
        Log.Write($"Offline model: {path} ({_tables.Count} tables)");
    }

    private static List<string> ExcelFiles(string path)
    {
        if (Directory.Exists(path))
        {
            List<string> files = new();
            foreach (string file in Directory.GetFiles(path, "*.xlsx").OrderBy(name => name))
            {
                if (!Path.GetFileName(file).StartsWith("~$"))       // "~$" = Excel lock file
                {
                    files.Add(file);
                }
            }
            return files;
        }
        if (File.Exists(path))
        {
            return new List<string> { path };
        }
        throw new FileNotFoundException($"Offline tables not found: {path}");
    }

    private void LoadWorkbook(string filePath)
    {
        using XLWorkbook workbook = new(filePath);
        foreach (IXLWorksheet sheet in workbook.Worksheets)
        {
            string title = CellText(sheet.Cell(1, 1)) ?? "";
            if (!title.StartsWith("TABLE:"))
            {
                continue;                                   // not an ETABS table sheet
            }
            string tableName = title.Replace("TABLE:", "").Trim();
            int lastColumn = sheet.LastColumnUsed()?.ColumnNumber() ?? 0;
            int lastRow = sheet.LastRowUsed()?.RowNumber() ?? 0;
            List<string> columnNames = new();
            for (int column = 1; column <= lastColumn; column++)
            {
                columnNames.Add(CellText(sheet.Cell(2, column)) ?? "");
            }
            List<Row> table = new();
            for (int rowNumber = 4; rowNumber <= lastRow; rowNumber++)   // skip title, names, units
            {
                Row row = new();
                bool hasValue = false;
                for (int column = 1; column <= lastColumn; column++)
                {
                    string? text = CellText(sheet.Cell(rowNumber, column));
                    row[columnNames[column - 1]] = text;
                    hasValue = hasValue || text != null;
                }
                if (hasValue)
                {
                    table.Add(row);
                }
            }
            _tables[tableName] = table;
            if (!_displayNames.Contains(tableName))
            {
                _displayNames.Add(tableName);
            }
        }
    }

    /// <summary>The cell as text, the way ETABS writes it (numbers with a "." decimal point). null = empty.</summary>
    private static string? CellText(IXLCell cell)
    {
        if (cell.IsEmpty())
        {
            return null;
        }
        XLCellValue value = cell.Value;
        if (value.IsNumber)
        {
            return value.GetNumber().ToString("R", CultureInfo.InvariantCulture);
        }
        if (value.IsBoolean)
        {
            return value.GetBoolean() ? "Yes" : "No";
        }
        return value.ToString(CultureInfo.InvariantCulture);
    }

    // ------------------------------------------------------------------ same methods as EtabsModel
    public List<string> AvailableTableNames() => new(_displayNames);

    public List<Row>? ReadRaw(string tableName) => _tables.TryGetValue(tableName, out List<Row>? rows) ? rows : null;

    public void ShowCombos(IEnumerable<string> comboNames)
    {
        // an export already contains whatever combinations were selected
    }

    /// <summary>Combination names from "Load Combination Definitions" (if it was exported).</summary>
    public List<string> ComboNames()
    {
        List<string> names = new();
        foreach (Row row in ReadRaw(EtabsTables.ComboTable) ?? new List<Row>())
        {
            string name = EtabsTables.Text(row, "Name");
            if (name != "" && !EtabsTables.NameInList(name, names))
            {
                names.Add(name);
            }
        }
        return names;
    }

    /// <summary>An export with "Base Reactions" means the model was analysed.</summary>
    public bool AnalysisHasRun() => ReadRaw("Base Reactions") != null;

    public void Close()
    {
    }
}
