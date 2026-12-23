// PdfExport.cs - write the step results to a PDF report (A4 landscape).
//
// Used by: the window ("Export PDF" button) and the command-line runner (SeismicWizard.Cli --out).
// Port of export_pdf.py. ETABS tables read: none (it only prints StepResults).
//
// The report has:
//     cover block   title, model, date/time, overall status
//     inputs        every value of the UserInputs (if given)
//     summary       one row per step: step, status, key message
//     one section per step: result lines, messages, detail tables
//
//     PdfExport.Write(results, "My model", @"output\checks.pdf", shared.UserInputs);
//
// It uses MigraDoc: you build a "document" of paragraphs and tables, and MigraDoc places them on
// pages for you. Long tables continue on the next page with the header row repeated
// (HeadingFormat). Wide tables get a smaller font so they fit across the page.
// The font comes from ReportFontResolver.cs (works on Windows and Linux).

using MigraDoc.DocumentObjectModel;
using MigraDoc.Rendering;
using PdfCell = MigraDoc.DocumentObjectModel.Tables.Cell;
using PdfRow = MigraDoc.DocumentObjectModel.Tables.Row;          // not SeismicWizard.Row (an ETABS row)
using PdfTable = MigraDoc.DocumentObjectModel.Tables.Table;

namespace SeismicWizard.Exports;

public static class PdfExport
{
    public const string ReportTitle = ExcelExport.ReportTitle;

    // Page: A4 landscape (297 x 210 mm) with 15 mm margins -> 267 mm of usable width.
    private const double MarginMm = 15.0;
    private const double UsableWidthMm = 297.0 - 2 * MarginMm;

    // Same colours as the Excel report, but BLOCK is a lighter red so black text stays readable.
    private static readonly Dictionary<string, Color> StatusColors = new()
    {
        ["PASS"] = Color.Parse("#C6EFCE"),
        ["NOTE"] = Color.Parse("#DDEBF7"),
        ["WARN"] = Color.Parse("#FFE699"),
        ["FAIL"] = Color.Parse("#FFC7CE"),
        ["BLOCK"] = Color.Parse("#E06666"),
    };
    private static readonly Color HeaderColor = Color.Parse("#D9D9D9");
    private static readonly Color GridColor = Color.Parse("#A6A6A6");

    // ================================================================= main method
    /// <summary>Write all results to `path` (steps that have not run are left out).
    /// userInputs: printed in an "Inputs" table (null = left out).</summary>
    public static void Write(List<StepResult> results, string modelName, string path, UserInputs? userInputs = null)
    {
        ReportFontResolver.Install();
        List<StepResult> finished = ExcelExport.OnlyFinished(results);

        Document document = NewDocument(modelName);
        Section section = document.LastSection;
        AddCoverBlock(section, finished, modelName);
        AddInputsBlock(section, userInputs);
        AddSummaryBlock(section, finished);
        foreach (StepResult result in finished)
        {
            AddStepSection(section, result);
        }

        ExcelExport.MakeFolderFor(path);
        PdfDocumentRenderer renderer = new() { Document = document };
        renderer.RenderDocument();
        renderer.PdfDocument.Save(path);
        Log.Write($"PDF report written: {path}", show: true);
    }

    /// <summary>A value as text for the PDF: numbers formatted (Formatting.FormatValue), a Status as "PASS".</summary>
    public static string PdfText(object? value)
    {
        if (value is Status status)
        {
            return StatusText.Upper(status);
        }
        return Formatting.FormatValue(value);
    }

    // ================================================================= page and styles
    private static Document NewDocument(string modelName)
    {
        Document document = new();
        document.Info.Title = ReportTitle;

        Style normal = document.Styles[StyleNames.Normal]!;
        normal.Font.Name = ReportFontResolver.FamilyName;
        normal.Font.Size = 9;

        Section section = document.AddSection();
        section.PageSetup = document.DefaultPageSetup.Clone();
        section.PageSetup.PageFormat = PageFormat.A4;
        section.PageSetup.Orientation = Orientation.Landscape;
        section.PageSetup.LeftMargin = Unit.FromMillimeter(MarginMm);
        section.PageSetup.RightMargin = Unit.FromMillimeter(MarginMm);
        section.PageSetup.TopMargin = Unit.FromMillimeter(MarginMm);
        section.PageSetup.BottomMargin = Unit.FromMillimeter(MarginMm);
        section.PageSetup.FooterDistance = Unit.FromMillimeter(8);

        // Footer on every page: title | model | page N
        Paragraph footer = section.Footers.Primary.AddParagraph();
        footer.Format.Font.Size = 7;
        footer.AddText($"{ReportTitle}   |   {modelName}   |   page ");
        footer.AddPageField();
        return document;
    }

    private static Paragraph AddHeading(Section section, string text, double fontSize, double spaceBeforeMm)
    {
        Paragraph heading = section.AddParagraph(text);
        heading.Format.Font.Bold = true;
        heading.Format.Font.Size = fontSize;
        heading.Format.SpaceBefore = Unit.FromMillimeter(spaceBeforeMm);
        heading.Format.SpaceAfter = Unit.FromMillimeter(2);
        heading.Format.KeepWithNext = true;          // never leave a heading alone at the bottom of a page
        return heading;
    }

    // ================================================================= report parts
    private static void AddCoverBlock(Section section, List<StepResult> results, string modelName)
    {
        Paragraph title = section.AddParagraph(ReportTitle);
        title.Format.Font.Bold = true;
        title.Format.Font.Size = 20;
        title.Format.Alignment = ParagraphAlignment.Center;
        title.Format.SpaceAfter = Unit.FromMillimeter(4);

        List<List<object?>> rows = new()
        {
            new() { "Model", modelName },
            new() { "Date / time", $"{DateTime.Now:yyyy-MM-dd HH:mm}" },
            new() { "Overall status", WizardRunner.OverallStatus(results) },
            new() { "Steps run", results.Count.ToString() },
        };
        AddTable(section, new List<string> { "Item", "Value" }, rows, new[] { 50.0, 150.0 });
    }

    /// <summary>Table of every user input (name, value). Nothing when userInputs is null.</summary>
    private static void AddInputsBlock(Section section, UserInputs? userInputs)
    {
        if (userInputs == null)
        {
            return;
        }
        List<List<object?>> rows = new();
        foreach ((string name, object? value) in ExcelExport.InputValues(userInputs))
        {
            rows.Add(new List<object?> { name, value });
        }
        AddHeading(section, "Inputs", 14, 8);
        AddTable(section, new List<string> { "Input", "Value" }, rows, new[] { 70.0, 130.0 });
    }

    private static void AddSummaryBlock(Section section, List<StepResult> results)
    {
        List<List<object?>> rows = new();
        foreach (StepResult result in results)
        {
            rows.Add(new List<object?> { result.Title, result.Status, WizardRunner.KeyMessage(result) });
        }
        AddHeading(section, "Summary", 14, 8);
        AddTable(section, new List<string> { "Step", "Status", "Key message" }, rows,
            new[] { 70.0, 22.0, UsableWidthMm - 92.0 });
    }

    /// <summary>Everything about one step: heading, lines, messages, detail tables.</summary>
    private static void AddStepSection(Section section, StepResult result)
    {
        AddHeading(section, $"{result.Title}   [{StatusText.Upper(result.Status)}]", 14, 8);
        if (result.Lines.Count > 0)
        {
            AddLinesTable(section, result.Lines);
        }
        if (result.Messages.Count > 0)
        {
            AddSpace(section, 3);
            AddMessagesTable(section, result.Messages);
        }
        foreach (DetailTable table in result.Tables)
        {
            AddHeading(section, table.Title, 10, 4);
            AddTable(section, table.Headers, table.Rows, null);
        }
        if (result.TablesUsed.Count > 0)
        {
            Paragraph used = section.AddParagraph("ETABS tables used: " + string.Join(", ", result.TablesUsed));
            used.Format.SpaceBefore = Unit.FromMillimeter(2);
        }
    }

    private static void AddLinesTable(Section section, List<ResultLine> lines)
    {
        List<List<object?>> rows = new();
        foreach (ResultLine line in lines)
        {
            rows.Add(new List<object?> { line.Label, line.Value, line.Unit, line.Limit, line.Status });
        }
        double[] widths = { 90.0, 45.0, 25.0, UsableWidthMm - 182.0, 22.0 };
        AddTable(section, new List<string> { "Item", "Value", "Unit", "Limit", "Status" }, rows, widths);
    }

    private static void AddMessagesTable(Section section, List<StepMessage> messages)
    {
        List<List<object?>> rows = new();
        foreach (StepMessage message in messages)
        {
            rows.Add(new List<object?> { message.Status, message.Text });
        }
        AddTable(section, new List<string> { "Status", "Message" }, rows, new[] { 22.0, UsableWidthMm - 22.0 });
    }

    /// <summary>Empty space between two tables (an empty paragraph with a tiny font).</summary>
    private static void AddSpace(Section section, double heightMm)
    {
        Paragraph space = section.AddParagraph();
        space.Format.Font.Size = 1;
        space.Format.SpaceBefore = Unit.FromMillimeter(heightMm);
    }

    // ================================================================= building a table
    /// <summary>
    /// A grid table with a grey header row (repeated on each page) and coloured status cells.
    /// widthsMm = width of each column in mm; null = share the page width automatically.
    /// </summary>
    private static void AddTable(Section section, List<string> headers, List<List<object?>> rows, double[]? widthsMm)
    {
        if (headers.Count == 0)
        {
            headers = new List<string> { "" };            // a table needs at least one column
        }
        List<List<string>> textRows = new();
        foreach (List<object?> row in rows)
        {
            textRows.Add(SameLength(row, headers.Count));
        }
        widthsMm ??= AutomaticColumnWidths(headers, textRows);

        PdfTable table = section.AddTable();
        table.Borders.Width = 0.4;
        table.Borders.Color = GridColor;
        table.Format.Font.Size = FontSizeFor(headers.Count);
        table.TopPadding = Unit.FromPoint(2);
        table.BottomPadding = Unit.FromPoint(2);
        foreach (double width in widthsMm)
        {
            table.AddColumn(Unit.FromMillimeter(width));
        }

        PdfRow headerRow = table.AddRow();
        headerRow.HeadingFormat = true;                   // repeated at the top of every page
        headerRow.Shading.Color = HeaderColor;
        headerRow.Format.Font.Bold = true;
        for (int index = 0; index < headers.Count; index++)
        {
            headerRow.Cells[index].AddParagraph(headers[index]);
        }

        foreach (List<string> textRow in textRows)
        {
            PdfRow pdfRow = table.AddRow();
            for (int index = 0; index < textRow.Count; index++)
            {
                PdfCell cell = pdfRow.Cells[index];
                cell.AddParagraph(textRow[index]);
                if (StatusColors.TryGetValue(textRow[index], out Color color))
                {
                    cell.Shading.Color = color;
                }
            }
        }
    }

    /// <summary>Every row as long as the header, as text: pad short rows, cut long ones.</summary>
    private static List<string> SameLength(List<object?> row, int length)
    {
        List<string> fixedRow = new();
        for (int index = 0; index < length; index++)
        {
            fixedRow.Add(index < row.Count ? PdfText(row[index]) : "");
        }
        return fixedRow;
    }

    /// <summary>Wide tables get a smaller font so they fit across the page.</summary>
    private static double FontSizeFor(int numberOfColumns)
    {
        if (numberOfColumns <= 8)
        {
            return 8;
        }
        if (numberOfColumns <= 12)
        {
            return 7;
        }
        return 6;
    }

    /// <summary>Share the page width between the columns, in proportion to their longest text.</summary>
    private static double[] AutomaticColumnWidths(List<string> headers, List<List<string>> rows)
    {
        int[] longest = new int[headers.Count];
        for (int column = 0; column < headers.Count; column++)
        {
            int length = headers[column].Length;
            int rowsToJudge = Math.Min(rows.Count, 200);       // the first 200 rows are enough to judge
            for (int rowIndex = 0; rowIndex < rowsToJudge; rowIndex++)
            {
                length = Math.Max(length, rows[rowIndex][column].Length);
            }
            longest[column] = Math.Min(Math.Max(length, 4), 40);   // not too narrow, not too wide
        }
        double total = longest.Sum();
        double[] widths = new double[headers.Count];
        for (int column = 0; column < headers.Count; column++)
        {
            widths[column] = UsableWidthMm * longest[column] / total;
        }
        return widths;
    }
}
