// Row.cs - one row of an ETABS table: column name -> cell text.
//
// Every cell is kept as TEXT, the way ETABS gives it ("0.0123", "Yes", "L5"). Turn it into a
// number with EtabsTables.ToNumber(row.Get("Drift")). A column that is not there gives null.

namespace SeismicWizard;

public class Row : Dictionary<string, string?>
{
    public Row() { }

    public Row(IDictionary<string, string?> cells) : base(cells) { }

    /// <summary>The cell text, or null when the row has no such column.</summary>
    public string? Get(string column)
    {
        return TryGetValue(column, out string? value) ? value : null;
    }
}
