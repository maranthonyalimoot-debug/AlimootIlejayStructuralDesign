// MainWindow.cs - the wizard window.
//
// Used by: Program.cs (new MainWindow(session), then Application.Run).
// ETABS tables read: none itself. Every button calls WizardRunner (Core), which runs the steps.
// Shared values: replaces Shared.UserInputs (Inputs... window) and UserInputs.LoadSelection
// (Choose loads... window).
//
// Layout:
//     top     model name, "Choose loads..." and "Inputs..." buttons
//     left    list of steps with their status (click one to see its result)
//     right   step title, status banner, then tabs: "Results" (key lines), "Messages",
//             one tab per detail table of the step
//     bottom  Run this step | Next ▶ | Re-check from here    Export Excel | Export PDF | Export ETABS tables used
//             and a status bar ("Reading ETABS..." while a step runs)
//
// No threads on purpose: while a step runs the window waits (busy cursor). That is much easier
// to debug. The window is built in plain code (no designer file), top to bottom.

using SeismicWizard.Exports;

namespace SeismicWizard.App;

public class MainWindow : Form
{
    // ================================================================= colours
    // Background colour of a row / the banner for each status.
    private static readonly Dictionary<string, Color> StatusBackground = new()
    {
        ["PASS"] = ColorTranslator.FromHtml("#C6EFCE"),     // green
        ["NOTE"] = ColorTranslator.FromHtml("#DDEBF7"),     // blue
        ["WARN"] = ColorTranslator.FromHtml("#FFE699"),     // amber
        ["FAIL"] = ColorTranslator.FromHtml("#FFC7CE"),     // red
        ["BLOCK"] = ColorTranslator.FromHtml("#C00000"),    // dark red
        ["NOT RUN"] = ColorTranslator.FromHtml("#F2F2F2"),  // grey
    };

    // Text colour in the step list for each status.
    private static readonly Dictionary<string, Color> StepListTextColor = new()
    {
        ["PASS"] = ColorTranslator.FromHtml("#006100"),
        ["NOTE"] = ColorTranslator.FromHtml("#1F4E79"),
        ["WARN"] = ColorTranslator.FromHtml("#9C5700"),
        ["FAIL"] = ColorTranslator.FromHtml("#C00000"),
        ["BLOCK"] = ColorTranslator.FromHtml("#7F0000"),
        ["NOT RUN"] = ColorTranslator.FromHtml("#808080"),
    };

    /// <summary>Text colour on a status background: white on the dark BLOCK red, black otherwise.</summary>
    private static Color StatusTextColor(string status)
    {
        return status == "BLOCK" ? Color.White : Color.Black;
    }

    // ================================================================= what the window shows
    private readonly Session _session;
    private int _currentIndex = 0;                       // the step selected in the list
    private bool _fillingStepList = false;               // true while the list is redrawn (ignore clicks)

    // The controls the code changes later (the others are made and forgotten in the Build... methods).
    private readonly ListBox _stepList = new();
    private readonly Label _titleLabel = new();
    private readonly Label _banner = new();
    private readonly TabControl _tabs = new();
    private readonly DataGridView _linesGrid;
    private readonly DataGridView _messagesGrid;
    private readonly List<TabPage> _detailTabs = new();  // the detail-table tabs now shown
    private readonly Button _runButton = new();
    private readonly Button _nextButton = new();
    private readonly Button _recheckButton = new();
    private readonly StatusStrip _statusStrip = new();
    private readonly ToolStripStatusLabel _statusLabel = new();

    public MainWindow(Session session)
    {
        _session = session;
        Text = "ETABS Helper for NSCP 2015 – Seismic";
        Size = new Size(1300, 780);
        StartPosition = FormStartPosition.CenterScreen;
        Font = new Font("Segoe UI", 9f);

        _linesGrid = MakeGrid(new List<string> { "Item", "Value", "Unit", "Limit", "Status" },
                              new List<int> { 320, 140, 70, 220, 70 });
        _messagesGrid = MakeGrid(new List<string> { "Status", "Message" }, new List<int> { 70, 900 });

        // WinForms docks the LAST added control first. So: add the area that fills the middle
        // first, then the left list, then the bottom bars, then the top bar (it gets the full width).
        Controls.Add(BuildResultArea());
        Controls.Add(BuildStepList());
        Controls.Add(BuildButtonBar());
        Controls.Add(BuildStatusBar());
        Controls.Add(BuildTopBar());

        SetStatusText("Ready. Press 'Run this step' to start with step 0.");
        ShowEverything();
    }

    // ================================================================= building the window
    private Control BuildTopBar()
    {
        Panel topBar = new() { Dock = DockStyle.Top, Height = 42, Padding = new Padding(6) };
        Label modelLabel = new()
        {
            Text = $"Model:  {_session.Model.Name}",
            Font = new Font("Segoe UI", 11f, FontStyle.Bold),
            AutoSize = true,
            Dock = DockStyle.Left,
            Padding = new Padding(0, 4, 0, 0),
        };
        FlowLayoutPanel rightButtons = MakeButtonRow(FlowDirection.RightToLeft, DockStyle.Right);
        rightButtons.Controls.Add(MakeButton("Inputs...", OnInputsClicked));          // right-most
        rightButtons.Controls.Add(MakeButton("Choose loads...", OnChooseLoadsClicked));
        topBar.Controls.Add(rightButtons);
        topBar.Controls.Add(modelLabel);
        return topBar;
    }

    private Control BuildButtonBar()
    {
        Panel buttonBar = new() { Dock = DockStyle.Bottom, Height = 44, Padding = new Padding(6) };

        FlowLayoutPanel leftButtons = MakeButtonRow(FlowDirection.LeftToRight, DockStyle.Left);
        SetUpButton(_runButton, "Run this step", OnRunStepClicked);
        SetUpButton(_nextButton, "Next ▶", OnNextClicked);
        SetUpButton(_recheckButton, "Re-check from here", OnRecheckClicked);
        leftButtons.Controls.Add(_runButton);
        leftButtons.Controls.Add(_nextButton);
        leftButtons.Controls.Add(_recheckButton);

        FlowLayoutPanel rightButtons = MakeButtonRow(FlowDirection.RightToLeft, DockStyle.Right);
        rightButtons.Controls.Add(MakeButton("Export ETABS tables used", OnExportRawClicked));   // right-most
        rightButtons.Controls.Add(MakeButton("Export PDF", OnExportPdfClicked));
        rightButtons.Controls.Add(MakeButton("Export Excel", OnExportExcelClicked));

        buttonBar.Controls.Add(rightButtons);
        buttonBar.Controls.Add(leftButtons);
        return buttonBar;
    }

    private Control BuildStatusBar()
    {
        _statusLabel.Spring = true;                      // use the whole width
        _statusLabel.TextAlign = ContentAlignment.MiddleLeft;
        _statusStrip.Items.Add(_statusLabel);
        _statusStrip.SizingGrip = true;
        return _statusStrip;
    }

    private Control BuildStepList()
    {
        Panel left = new() { Dock = DockStyle.Left, Width = 340, Padding = new Padding(6) };
        Label heading = new()
        {
            Text = "Steps",
            Font = new Font("Segoe UI", 10f, FontStyle.Bold),
            Dock = DockStyle.Top,
            Height = 24,
        };
        _stepList.Dock = DockStyle.Fill;
        _stepList.Font = new Font("Segoe UI", 10f);
        _stepList.IntegralHeight = false;
        // "Owner draw" so every line can have its own colour (green PASS, red FAIL ...).
        _stepList.DrawMode = DrawMode.OwnerDrawFixed;
        _stepList.ItemHeight = 24;
        _stepList.DrawItem += OnStepListDrawItem;
        _stepList.SelectedIndexChanged += OnStepClicked;
        left.Controls.Add(_stepList);                    // fill: added first (see the constructor)
        left.Controls.Add(heading);
        return left;
    }

    private Control BuildResultArea()
    {
        Panel right = new() { Dock = DockStyle.Fill, Padding = new Padding(6) };

        _titleLabel.Font = new Font("Segoe UI", 13f, FontStyle.Bold);
        _titleLabel.Dock = DockStyle.Top;
        _titleLabel.Height = 30;

        _banner.Font = new Font("Segoe UI", 11f, FontStyle.Bold);
        _banner.Dock = DockStyle.Top;
        _banner.Padding = new Padding(8, 4, 8, 4);
        _banner.TextAlign = ContentAlignment.MiddleLeft;
        _banner.AutoSize = false;                        // its height is set in FitBannerHeight
        _banner.Resize += (sender, eventArgs) => FitBannerHeight();

        Panel gap = new() { Dock = DockStyle.Top, Height = 6 };   // space between banner and tabs

        _tabs.Dock = DockStyle.Fill;
        _tabs.TabPages.Add(MakeTabPage("Results", _linesGrid));
        _tabs.TabPages.Add(MakeTabPage("Messages", _messagesGrid));

        right.Controls.Add(_tabs);                       // fill: added first (see the constructor)
        right.Controls.Add(gap);
        right.Controls.Add(_banner);
        right.Controls.Add(_titleLabel);
        return right;
    }

    // ----------------------------------------------------------------- small building helpers
    private static FlowLayoutPanel MakeButtonRow(FlowDirection direction, DockStyle dock)
    {
        return new FlowLayoutPanel
        {
            FlowDirection = direction,
            Dock = dock,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            WrapContents = false,
        };
    }

    private static Button MakeButton(string text, EventHandler onClick)
    {
        Button button = new();
        SetUpButton(button, text, onClick);
        return button;
    }

    private static void SetUpButton(Button button, string text, EventHandler onClick)
    {
        button.Text = text;
        button.AutoSize = true;
        button.Padding = new Padding(6, 2, 6, 2);
        button.Margin = new Padding(3, 0, 3, 0);
        button.Click += onClick;
    }

    private static TabPage MakeTabPage(string title, Control content)
    {
        TabPage page = new(title);
        page.Controls.Add(content);
        return page;
    }

    /// <summary>A read-only table with the given column headers and widths (pixels).
    /// It scrolls both ways when it is bigger than the window.</summary>
    private static DataGridView MakeGrid(List<string> headers, List<int> widths)
    {
        DataGridView grid = new()
        {
            Dock = DockStyle.Fill,
            ReadOnly = true,
            AllowUserToAddRows = false,
            AllowUserToDeleteRows = false,
            AllowUserToResizeRows = false,
            AllowUserToOrderColumns = false,
            RowHeadersVisible = false,
            SelectionMode = DataGridViewSelectionMode.FullRowSelect,
            AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.None,
            BackgroundColor = Color.White,
            BorderStyle = BorderStyle.None,
            ScrollBars = ScrollBars.Both,
        };
        grid.ColumnHeadersDefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleLeft;
        for (int index = 0; index < headers.Count; index++)
        {
            DataGridViewTextBoxColumn column = new()
            {
                HeaderText = headers[index],
                Width = widths[index],
                MinimumWidth = 40,
                SortMode = DataGridViewColumnSortMode.NotSortable,
            };
            grid.Columns.Add(column);
        }
        return grid;
    }

    /// <summary>Add one row of text to a grid. statusWord ("PASS", "WARN"...) colours the row; null = no colour.</summary>
    private static void AddGridRow(DataGridView grid, string[] cells, string? statusWord)
    {
        int rowIndex = grid.Rows.Add(cells);
        if (statusWord != null && StatusBackground.ContainsKey(statusWord))
        {
            DataGridViewCellStyle style = grid.Rows[rowIndex].DefaultCellStyle;
            style.BackColor = StatusBackground[statusWord];
            style.ForeColor = StatusTextColor(statusWord);
        }
    }

    // ================================================================= showing results
    /// <summary>Redraw the step list, the result of the current step and the buttons.</summary>
    private void ShowEverything()
    {
        FillStepList();
        ShowCurrentStep();
        UpdateButtons();
    }

    private void FillStepList()
    {
        _fillingStepList = true;
        _stepList.BeginUpdate();
        _stepList.Items.Clear();
        for (int index = 0; index < _session.Steps.Count; index++)
        {
            string status = StatusOf(index);
            _stepList.Items.Add($" {WizardRunner.StatusIcons[status]}  {_session.Steps[index].Title}");
        }
        _stepList.SelectedIndex = _currentIndex;
        _stepList.EndUpdate();
        _fillingStepList = false;
    }

    /// <summary>"PASS", "WARN", ... or "NOT RUN" for the step with this index.</summary>
    private string StatusOf(int index)
    {
        StepResult? result = _session.Results[index];
        if (result == null)
        {
            return "NOT RUN";
        }
        return StatusText.Upper(result.Status);
    }

    private void OnStepListDrawItem(object? sender, DrawItemEventArgs e)
    {
        if (e.Index < 0)
        {
            return;
        }
        e.DrawBackground();
        bool isSelected = (e.State & DrawItemState.Selected) == DrawItemState.Selected;
        Color textColor = isSelected ? SystemColors.HighlightText : StepListTextColor[StatusOf(e.Index)];
        string text = _stepList.Items[e.Index].ToString() ?? "";
        TextRenderer.DrawText(e.Graphics, text, e.Font, e.Bounds, textColor,
                              TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis);
        e.DrawFocusRectangle();
    }

    private void ShowCurrentStep()
    {
        StepResult? result = _session.Results[_currentIndex];
        _titleLabel.Text = WizardRunner.StepTitle(_session, _currentIndex);
        ShowBanner(StatusOf(_currentIndex), result);
        FillLines(result);
        FillMessages(result);
        FillDetailTabs(result);
    }

    private void ShowBanner(string status, StepResult? result)
    {
        if (result == null)
        {
            _banner.Text = "Not run yet. Press 'Run this step'.";
        }
        else
        {
            _banner.Text = $"{WizardRunner.StatusIcons[status]}  {status}    {WizardRunner.KeyMessage(result)}";
        }
        _banner.BackColor = StatusBackground[status];
        _banner.ForeColor = StatusTextColor(status);
        FitBannerHeight();
    }

    /// <summary>Make the banner tall enough for its text (a long message wraps onto more lines).</summary>
    private void FitBannerHeight()
    {
        int textWidth = Math.Max(100, _banner.Width - _banner.Padding.Horizontal);
        Size needed = TextRenderer.MeasureText(_banner.Text, _banner.Font, new Size(textWidth, 0),
                                               TextFormatFlags.WordBreak);
        int height = needed.Height + _banner.Padding.Vertical + 4;
        if (_banner.Height != height)
        {
            _banner.Height = height;
        }
    }

    private void FillLines(StepResult? result)
    {
        _linesGrid.Rows.Clear();
        if (result == null)
        {
            return;
        }
        foreach (ResultLine line in result.Lines)
        {
            string status = StatusText.Upper(line.Status);
            string[] cells = { line.Label, Formatting.FormatValue(line.Value), line.Unit, line.Limit, status };
            AddGridRow(_linesGrid, cells, status);
        }
    }

    private void FillMessages(StepResult? result)
    {
        _messagesGrid.Rows.Clear();
        if (result == null)
        {
            return;
        }
        int longest = 0;
        foreach (StepMessage message in result.Messages)
        {
            string status = StatusText.Upper(message.Status);
            AddGridRow(_messagesGrid, new[] { status, message.Text }, status);
            longest = Math.Max(longest, message.Text.Length);
        }
        // Wide enough for the longest message, so the horizontal scrollbar reaches its end.
        _messagesGrid.Columns[1].Width = Math.Max(900, longest * 8);
    }

    /// <summary>Remove the old detail-table tabs, then add one tab per table of this result.</summary>
    private void FillDetailTabs(StepResult? result)
    {
        foreach (TabPage page in _detailTabs)
        {
            _tabs.TabPages.Remove(page);
            page.Dispose();
        }
        _detailTabs.Clear();
        if (result == null)
        {
            return;
        }
        foreach (DetailTable table in result.Tables)
        {
            AddDetailTab(table);
        }
    }

    private void AddDetailTab(DetailTable table)
    {
        DataGridView grid = MakeGrid(table.Headers, ColumnWidths(table));
        foreach (List<object?> row in table.Rows)
        {
            string[] cells = new string[table.Headers.Count];
            for (int column = 0; column < cells.Length; column++)
            {
                cells[column] = column < row.Count ? Formatting.FormatValue(row[column]) : "";
            }
            AddGridRow(grid, cells, null);
        }
        string tabName = table.Title.Length > 30 ? table.Title[..30] : table.Title;
        TabPage page = MakeTabPage(tabName, grid);
        page.ToolTipText = table.Title;                  // the full title when the name is cut
        _tabs.TabPages.Add(page);
        _detailTabs.Add(page);
    }

    /// <summary>About 7 pixels per character of the longest text in each column (60 to 300 px).
    /// Only the first 200 rows are measured (fast enough for big tables).</summary>
    private static List<int> ColumnWidths(DetailTable table)
    {
        List<int> widths = new();
        for (int column = 0; column < table.Headers.Count; column++)
        {
            int longest = table.Headers[column].Length;
            int rowsMeasured = 0;
            foreach (List<object?> row in table.Rows)
            {
                if (rowsMeasured >= 200)
                {
                    break;
                }
                if (column < row.Count)
                {
                    longest = Math.Max(longest, Formatting.FormatValue(row[column]).Length);
                }
                rowsMeasured++;
            }
            widths.Add(Math.Min(Math.Max(longest * 7 + 16, 60), 300));
        }
        return widths;
    }

    /// <summary>"Next" only when this step ran, is not BLOCK, and is not the last step.</summary>
    private void UpdateButtons()
    {
        StepResult? result = _session.Results[_currentIndex];
        bool isLastStep = _currentIndex >= _session.Steps.Count - 1;
        _nextButton.Enabled = result != null && result.Status != Status.Block && !isLastStep;
    }

    // ================================================================= busy / ready
    /// <summary>Show a message in the status bar and redraw now, before a long ETABS call.</summary>
    private void Busy(string text)
    {
        SetStatusText(text);
        UseWaitCursor = true;
        Cursor.Current = Cursors.WaitCursor;
        Refresh();                                       // draw the status bar now: the next call can take a while
    }

    private void Ready(string text)
    {
        SetStatusText(text);
        UseWaitCursor = false;
        Cursor.Current = Cursors.Default;
    }

    private void SetStatusText(string text)
    {
        _statusLabel.Text = text;
    }

    // ================================================================= step buttons
    private void OnStepClicked(object? sender, EventArgs e)
    {
        if (_fillingStepList || _stepList.SelectedIndex < 0 || _stepList.SelectedIndex == _currentIndex)
        {
            return;
        }
        _currentIndex = _stepList.SelectedIndex;
        ShowEverything();
    }

    private void OnRunStepClicked(object? sender, EventArgs e)
    {
        RunCurrentStep();
    }

    private void RunCurrentStep()
    {
        if (!CheckCanRun(_currentIndex))
        {
            return;
        }
        string title = WizardRunner.StepTitle(_session, _currentIndex);
        Busy($"Reading ETABS… running {title}");
        StepResult result = WizardRunner.RunStep(_session, _currentIndex);
        Ready($"{title}: {StatusText.Upper(result.Status)}");
        ShowEverything();
    }

    /// <summary>Go to the next step. A step that has not run yet is run straight away.</summary>
    private void OnNextClicked(object? sender, EventArgs e)
    {
        int nextIndex = _currentIndex + 1;
        if (nextIndex >= _session.Steps.Count)
        {
            return;
        }
        if (_session.Results[nextIndex] == null)
        {
            if (!CheckCanRun(nextIndex))
            {
                return;
            }
            _currentIndex = nextIndex;
            RunCurrentStep();
        }
        else
        {
            _currentIndex = nextIndex;
            ShowEverything();
        }
    }

    /// <summary>After you changed the model in ETABS: run this step and every later step again.</summary>
    private void OnRecheckClicked(object? sender, EventArgs e)
    {
        string title = WizardRunner.StepTitle(_session, _currentIndex);
        if (!CheckCanRun(_currentIndex))
        {
            return;
        }
        Busy($"Reading ETABS… re-checking from {title}");
        int lastRun = WizardRunner.RecheckFrom(_session, _currentIndex);
        Ready($"Re-check done, ran up to step {lastRun}.");
        ShowEverything();
    }

    /// <summary>True if step `index` can run. If not, explain why (an earlier step not run yet,
    /// or an earlier step is BLOCK).</summary>
    private bool CheckCanRun(int index)
    {
        if (WizardRunner.CanGoTo(_session, index))
        {
            return true;
        }
        for (int earlier = 0; earlier < index; earlier++)
        {
            StepResult? result = _session.Results[earlier];
            string title = WizardRunner.StepTitle(_session, earlier);
            if (result == null)
            {
                MessageBox.Show(this, $"Run '{title}' first.", "Not yet",
                                MessageBoxButtons.OK, MessageBoxIcon.Information);
                return false;
            }
            if (result.Status == Status.Block)
            {
                MessageBox.Show(this, $"'{title}' is BLOCK. Fix the model in ETABS, re-run the analysis, " +
                                      "select that step and press 'Re-check from here'.", "Blocked",
                                MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return false;
            }
        }
        return false;
    }

    // ================================================================= exports
    private void OnExportExcelClicked(object? sender, EventArgs e)
    {
        ExportReport("_seismic_checks.xlsx", "Excel workbook",
                     (results, modelName, path, userInputs) => ExcelExport.Write(results, modelName, path, userInputs));
    }

    private void OnExportPdfClicked(object? sender, EventArgs e)
    {
        ExportReport("_seismic_checks.pdf", "PDF file",
                     (results, modelName, path, userInputs) => PdfExport.Write(results, modelName, path, userInputs));
    }

    /// <summary>Shared by the Excel and PDF buttons: ask for a file name, write, report.</summary>
    private void ExportReport(string ending, string fileType, Action<List<StepResult>, string, string, UserInputs> write)
    {
        List<StepResult>? results = ResultsOrWarn();
        if (results == null)
        {
            return;
        }
        string? path = AskSavePath(ending, fileType);
        if (path == null)
        {
            return;                                      // the user pressed Cancel
        }
        Busy($"Writing {path}…");
        try
        {
            write(results, _session.Model.Name, path, _session.Shared.UserInputs);
        }
        catch (Exception error)
        {
            ExportFailed(path, error);
            return;
        }
        Ready($"Saved {path}");
        MessageBox.Show(this, $"Saved:\n{path}", "Export", MessageBoxButtons.OK, MessageBoxIcon.Information);
    }

    /// <summary>The raw ETABS tables the steps read, in ETABS export layout (can be opened again with --offline).</summary>
    private void OnExportRawClicked(object? sender, EventArgs e)
    {
        List<StepResult>? results = ResultsOrWarn();
        if (results == null)
        {
            return;
        }
        string? path = AskSavePath("_etabs_tables_used.xlsx", "Excel workbook");
        if (path == null)
        {
            return;
        }
        Busy("Reading ETABS… writing the tables used");
        try
        {
            RawTablesExport.Write(_session.Model, results, path);
        }
        catch (Exception error)
        {
            ExportFailed(path, error);
            return;
        }
        int tableCount = CountTablesUsed(results);
        Ready($"Saved {tableCount} tables to {path}");
        MessageBox.Show(this, $"Saved {tableCount} tables:\n{path}", "Export",
                        MessageBoxButtons.OK, MessageBoxIcon.Information);
    }

    /// <summary>How many different ETABS tables the steps read (not case sensitive).</summary>
    private static int CountTablesUsed(List<StepResult> results)
    {
        List<string> names = new();
        foreach (StepResult result in results)
        {
            foreach (string name in result.TablesUsed)
            {
                if (!EtabsTables.NameInList(name, names))
                {
                    names.Add(name);
                }
            }
        }
        return names.Count;
    }

    /// <summary>The results of the steps that ran, or null (after a message) if none ran yet.</summary>
    private List<StepResult>? ResultsOrWarn()
    {
        List<StepResult> results = WizardRunner.ResultsThatRan(_session);
        if (results.Count == 0)
        {
            MessageBox.Show(this, "Run at least one step first.", "Nothing to export",
                            MessageBoxButtons.OK, MessageBoxIcon.Information);
            return null;
        }
        return results;
    }

    /// <summary>Ask where to save. Starts in the output folder with a name made from the model name
    /// and the date. null = Cancel.</summary>
    private string? AskSavePath(string ending, string fileType)
    {
        string extension = Path.GetExtension(ending);                // ".xlsx"
        using SaveFileDialog dialog = new();
        dialog.FileName = WizardRunner.ReportFileStem(_session.Model.Name) + ending;
        dialog.DefaultExt = extension.TrimStart('.');
        dialog.Filter = $"{fileType} (*{extension})|*{extension}";
        dialog.OverwritePrompt = true;
        try
        {
            Directory.CreateDirectory(Settings.OutputFolder);
            dialog.InitialDirectory = Settings.OutputFolder;
        }
        catch (Exception error)
        {
            // for example a read-only program folder: the dialog then starts in its usual folder
            Log.Write($"Could not make the output folder {Settings.OutputFolder}: {error.Message}");
        }
        if (dialog.ShowDialog(this) != DialogResult.OK)
        {
            return null;
        }
        return dialog.FileName;
    }

    private void ExportFailed(string path, Exception error)
    {
        Log.Write($"Export failed for {path}: {error.Message}");
        Log.Write(error.ToString());
        Ready("Export failed.");
        MessageBox.Show(this, $"Could not write {path}:\n{error.Message}\n\n" +
                              "Close the file if it is open in Excel or a PDF viewer, then try again.",
                        "Export failed", MessageBoxButtons.OK, MessageBoxIcon.Error);
    }

    // ================================================================= Inputs window
    private void OnInputsClicked(object? sender, EventArgs e)
    {
        // The window edits a COPY: Cancel leaves the inputs in use alone.
        using InputsDialog dialog = new(_session.Shared.UserInputs.Copy());
        if (dialog.ShowDialog(this) != DialogResult.OK)
        {
            return;
        }
        _session.Shared.UserInputs = dialog.EditedInputs;
        Log.Write("User inputs changed: " + InputsDialog.Describe(dialog.EditedInputs));
        SetStatusText("Inputs saved. Select the first step that uses them and press 'Re-check from here'.");
    }

    // ================================================================= Choose loads window
    /// <summary>
    /// A window with one drop-down per load item (seismic patterns, RS cases, scaled RS combos).
    /// The lists come from the model (step 0 reads them); each starts at what is used now.
    /// OK saves your picks in UserInputs.LoadSelection and re-checks from step 0.
    /// </summary>
    private void OnChooseLoadsClicked(object? sender, EventArgs e)
    {
        Shared shared = _session.Shared;
        if (shared.LoadOptions == null)
        {
            MessageBox.Show(this, "Run step 0 (Preflight) first, so the wizard can read the load patterns, " +
                                  "cases and combinations from the model.", "Choose loads",
                            MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }
        using ChooseLoadsDialog dialog = new(shared);
        if (dialog.ShowDialog(this) != DialogResult.OK)
        {
            return;
        }
        Dictionary<string, string> loadSelection = dialog.LoadSelection;
        shared.UserInputs.LoadSelection = loadSelection;
        Log.Write("Loads chosen: " + ChooseLoadsDialog.Describe(loadSelection));

        _currentIndex = 0;
        Busy("Reading ETABS… re-checking with your chosen loads");
        int lastRun = WizardRunner.RecheckFrom(_session, 0);
        Ready($"Loads saved. Re-check done, ran up to step {lastRun}.");
        ShowEverything();
    }
}
