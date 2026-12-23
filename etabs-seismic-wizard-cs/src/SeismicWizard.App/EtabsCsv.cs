// EtabsCsv.cs - turn the CSV text that ETABS gives (GetTableForDisplayCSVString / ...CSVFile)
// into column names and rows.
//
// Used by: EtabsModel.cs, only when the normal "array" call for a table fails.
// No ETABS types here, so this file is always compiled (also without ETABSv1.dll).
//
// ETABS CSV text looks like this:
//     TABLE:  Story Drifts          <- title line (one cell): removed
//     Story,Output Case,Drift       <- column names
//     ,,                            <- sometimes a units line ("", "m", "kN" ...): removed
//     L2,EX,0.001                   <- data

using System.Text;

namespace SeismicWizard.App;

public static class EtabsCsv
{
    /// <summary>Words that can appear in an ETABS units line (lower case).</summary>
    private static readonly string[] UnitWords =
    {
        "", "m", "mm", "kn", "kn-m", "kn/m", "ton", "sec", "s", "kn-s²/m", "kn-s2/m", "kpa", "1/m",
    };

    /// <summary>
    /// CSV text -> (column names, rows). Every row has exactly as many cells as there are columns.
    ///     "TABLE: Story Drifts\nStory,Drift\n,\nL2,0.001\n" -> (["Story", "Drift"], [["L2", "0.001"]])
    /// </summary>
    public static (List<string> Columns, List<List<string>> Rows) Parse(string text)
    {
        List<List<string>> lines = NonBlankLines(text);
        while (lines.Count > 0 && lines[0].Count <= 1)        // the "TABLE: ..." title line
        {
            lines.RemoveAt(0);
        }
        if (lines.Count == 0)
        {
            return (new List<string>(), new List<List<string>>());
        }

        List<string> columns = lines[0];
        int firstDataLine = 1;
        if (lines.Count > 1 && LooksLikeUnitsRow(lines[1]))
        {
            firstDataLine = 2;
        }
        List<List<string>> rows = new();
        for (int index = firstDataLine; index < lines.Count; index++)
        {
            rows.Add(PadOrCut(lines[index], columns.Count));
        }
        return (columns, rows);
    }

    /// <summary>True for a line like ["", "", "m", "kN"] (only blanks and unit words, not all blank).</summary>
    public static bool LooksLikeUnitsRow(List<string> row)
    {
        bool hasAWord = false;
        foreach (string cell in row)
        {
            string word = cell.Trim().ToLowerInvariant();
            if (!UnitWords.Contains(word))
            {
                return false;
            }
            if (word != "")
            {
                hasAWord = true;
            }
        }
        return hasAWord;
    }

    /// <summary>Make a row exactly `width` cells long (blank cells added at the end, extra cells cut).</summary>
    private static List<string> PadOrCut(List<string> row, int width)
    {
        List<string> result = new();
        for (int index = 0; index < width; index++)
        {
            result.Add(index < row.Count ? row[index] : "");
        }
        return result;
    }

    /// <summary>All CSV lines, each split into cells, without completely blank lines.</summary>
    private static List<List<string>> NonBlankLines(string text)
    {
        List<List<string>> lines = new();
        foreach (List<string> cells in SplitCsv(text))
        {
            bool hasText = false;
            foreach (string cell in cells)
            {
                if (cell.Trim() != "")
                {
                    hasText = true;
                    break;
                }
            }
            if (hasText)
            {
                lines.Add(cells);
            }
        }
        return lines;
    }

    /// <summary>
    /// A small CSV reader: cells are separated by commas; a cell in "double quotes" may contain
    /// commas, new lines and "" (a quote character).
    /// </summary>
    private static List<List<string>> SplitCsv(string text)
    {
        List<List<string>> lines = new();
        List<string> cells = new();
        StringBuilder cell = new();
        bool insideQuotes = false;
        for (int index = 0; index < text.Length; index++)
        {
            char character = text[index];
            if (insideQuotes)
            {
                if (character == '"' && index + 1 < text.Length && text[index + 1] == '"')
                {
                    cell.Append('"');              // "" inside quotes is one quote character
                    index++;
                }
                else if (character == '"')
                {
                    insideQuotes = false;
                }
                else
                {
                    cell.Append(character);
                }
                continue;
            }
            if (character == '"')
            {
                insideQuotes = true;
            }
            else if (character == ',')
            {
                cells.Add(cell.ToString());
                cell.Clear();
            }
            else if (character == '\n')
            {
                cells.Add(cell.ToString());
                cell.Clear();
                lines.Add(cells);
                cells = new List<string>();
            }
            else if (character != '\r' && character != '\uFEFF')     // skip Windows line ends and the BOM
            {
                cell.Append(character);
            }
        }
        if (cell.Length > 0 || cells.Count > 0)
        {
            cells.Add(cell.ToString());
            lines.Add(cells);
        }
        return lines;
    }
}
