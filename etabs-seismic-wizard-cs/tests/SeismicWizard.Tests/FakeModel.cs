// FakeModel.cs - ONE pretend ETABS model for every test file.
//
// It does what EtabsModel and OfflineModel do (IModel), so a step cannot tell the difference:
//
//     var model = new FakeModel(new() { ["Story Drifts"] = TestRows.Make(
//         new[] { "Story", "Output Case", "Drift" },
//         new object?[] { "L2", "EX", 0.001 }) });
//
// All numbers in the tests are MADE UP (never a real project's numbers).

namespace SeismicWizard.Tests;

public class FakeModel : IModel
{
    public Dictionary<string, List<Row>> Tables { get; }
    public List<string> Combos { get; }
    public bool Analysed { get; set; }
    public string Name { get; }
    public List<string> ShownCombos { get; } = new();   // every combination asked for (added, like EtabsModel)
    public bool Closed { get; private set; }

    public FakeModel(Dictionary<string, List<Row>>? tables = null, List<string>? combos = null,
        bool analysed = true, string name = "Fake model")
    {
        Tables = tables ?? new Dictionary<string, List<Row>>();
        Combos = combos ?? new List<string>();
        Analysed = analysed;
        Name = name;
    }

    /// <summary>The rows of a table (any upper/lower case), or null if it is not there.</summary>
    public List<Row>? ReadRaw(string tableName)
    {
        foreach (KeyValuePair<string, List<Row>> table in Tables)
        {
            if (string.Equals(table.Key, tableName, StringComparison.OrdinalIgnoreCase))
            {
                return table.Value;
            }
        }
        return null;
    }

    public List<string> AvailableTableNames() => Tables.Keys.ToList();

    public void ShowCombos(IEnumerable<string> comboNames)
    {
        foreach (string name in comboNames)
        {
            if (!string.IsNullOrEmpty(name) && !ShownCombos.Contains(name))
            {
                ShownCombos.Add(name);
            }
        }
    }

    public List<string> ComboNames() => new(Combos);

    public bool AnalysisHasRun() => Analysed;

    public void Close() => Closed = true;
}

public static class TestRows
{
    /// <summary>
    /// Rows from a header list and value lists. Numbers become text the way ETABS writes them
    /// (invariant culture), null stays null (a blank cell).
    ///     TestRows.Make(new[] { "A", "B" }, new object?[] { 1, "x" }, new object?[] { 2.5, null })
    /// </summary>
    public static List<Row> Make(string[] headers, params object?[][] data)
    {
        List<Row> rows = new();
        foreach (object?[] values in data)
        {
            Row row = new();
            for (int i = 0; i < headers.Length; i++)
            {
                row[headers[i]] = i < values.Length ? Cell(values[i]) : null;
            }
            rows.Add(row);
        }
        return rows;
    }

    /// <summary>One row from (column, value) pairs: TestRows.One(("Story", "L2"), ("Drift", 0.001)).</summary>
    public static Row One(params (string Column, object? Value)[] cells)
    {
        Row row = new();
        foreach ((string column, object? value) in cells)
        {
            row[column] = Cell(value);
        }
        return row;
    }

    public static string? Cell(object? value)
    {
        return value switch
        {
            null => null,
            double number => number.ToString("R", System.Globalization.CultureInfo.InvariantCulture),
            float number => number.ToString("R", System.Globalization.CultureInfo.InvariantCulture),
            int number => number.ToString(System.Globalization.CultureInfo.InvariantCulture),
            bool flag => flag ? "Yes" : "No",
            _ => value.ToString(),
        };
    }
}
