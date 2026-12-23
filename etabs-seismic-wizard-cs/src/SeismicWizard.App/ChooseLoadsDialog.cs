// ChooseLoadsDialog.cs - the "Choose loads..." window: pick the seismic patterns, response spectrum
// cases and scaled RS combinations yourself, from the names that are in your model.
//
// Used by: MainWindow.cs (OnChooseLoadsClicked), after step 0 has run (it fills Shared.LoadOptions).
//
//     using ChooseLoadsDialog dialog = new(session.Shared);
//     if (dialog.ShowDialog(owner) == DialogResult.OK) { use dialog.LoadSelection }
//
// One read-only drop-down per item of Step00Preflight.LoadChoices. Each drop-down lists
// "(none)" + the names in Shared.LoadOptions[choice.Options], and starts at the name the wizard
// uses now (see CurrentChoice). The window itself changes nothing: MainWindow saves the picks in
// UserInputs.LoadSelection and re-checks from step 0.

using SeismicWizard.Steps;

namespace SeismicWizard.App;

public class ChooseLoadsDialog : Form
{
    // choice key ("pattern_design_x", "rs_y", ...) -> its drop-down
    private readonly Dictionary<string, ComboBox> _dropDowns = new();

    /// <summary>The picks, choice key -> ETABS name or "(none)". Only valid after OK.</summary>
    public Dictionary<string, string> LoadSelection { get; } = new();

    public ChooseLoadsDialog(Shared shared)
    {
        Text = "Choose loads";
        FormBorderStyle = FormBorderStyle.FixedDialog;
        MaximizeBox = false;
        MinimizeBox = false;
        ShowInTaskbar = false;
        StartPosition = FormStartPosition.CenterParent;
        AutoSize = true;
        AutoSizeMode = AutoSizeMode.GrowAndShrink;
        Font = new Font("Segoe UI", 9f);
        Controls.Add(BuildLayout(shared));
    }

    // ================================================================= building the window
    /// <summary>Two columns: label | drop-down, one row per load choice. OK / Cancel below, on the right.</summary>
    private Control BuildLayout(Shared shared)
    {
        TableLayoutPanel layout = new()
        {
            ColumnCount = 2,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            Padding = new Padding(8),
        };
        int row = 0;
        foreach (Step00Preflight.LoadChoice choice in Step00Preflight.LoadChoices)
        {
            Label label = new() { Text = choice.Label, AutoSize = true, Anchor = AnchorStyles.Left,
                                  Margin = new Padding(3, 6, 12, 6) };
            ComboBox dropDown = MakeDropDown(shared, choice);
            layout.Controls.Add(label, 0, row);
            layout.Controls.Add(dropDown, 1, row);
            _dropDowns[choice.Key] = dropDown;
            row++;
        }
        Control buttons = BuildButtons();
        layout.Controls.Add(buttons, 0, row);
        layout.SetColumnSpan(buttons, 2);
        return layout;
    }

    private Control BuildButtons()
    {
        FlowLayoutPanel buttons = new()
        {
            FlowDirection = FlowDirection.RightToLeft,
            AutoSize = true,
            Dock = DockStyle.Fill,
            Padding = new Padding(0, 8, 0, 0),
        };
        Button okButton = new() { Text = "OK - re-check", AutoSize = true };
        okButton.Click += OnOkClicked;
        Button cancelButton = new() { Text = "Cancel", AutoSize = true, DialogResult = DialogResult.Cancel };
        buttons.Controls.Add(okButton);                  // right-most
        buttons.Controls.Add(cancelButton);
        AcceptButton = okButton;
        CancelButton = cancelButton;
        return buttons;
    }

    /// <summary>A read-only drop-down: "(none)" + the model's names, starting at the name in use.</summary>
    private static ComboBox MakeDropDown(Shared shared, Step00Preflight.LoadChoice choice)
    {
        ComboBox dropDown = new() { DropDownStyle = ComboBoxStyle.DropDownList, Width = 260, Anchor = AnchorStyles.Left };
        dropDown.Items.Add(Step00Preflight.NoneChoice);
        if (shared.LoadOptions != null && shared.LoadOptions.TryGetValue(choice.Options, out List<string>? names))
        {
            foreach (string name in names)
            {
                dropDown.Items.Add(name);
            }
        }
        SelectName(dropDown, CurrentChoice(shared, choice.Key));
        return dropDown;
    }

    /// <summary>Select `name` in the drop-down (not case sensitive). A name that is not in the list
    /// (for example a pick from before that is no longer in the model) is added, so you can see it.</summary>
    private static void SelectName(ComboBox dropDown, string name)
    {
        for (int index = 0; index < dropDown.Items.Count; index++)
        {
            if (EtabsTables.SameName(dropDown.Items[index]?.ToString(), name))
            {
                dropDown.SelectedIndex = index;
                return;
            }
        }
        dropDown.Items.Add(name);
        dropDown.SelectedIndex = dropDown.Items.Count - 1;
    }

    // ================================================================= what each drop-down starts at
    /// <summary>
    /// What one drop-down starts at: the name step 0 is using now, else your last pick, else "(none)".
    /// choiceKey is e.g. "pattern_design_x", "rs_y" or "combo_drift_x":
    ///     "pattern_..." -> Shared.Patterns,  "rs_..." -> Shared.RsCases,  "combo_..." -> Shared.ScaledCombos
    /// and the part after the first "_" is the key in that dictionary ("design_x", "y", "drift_x").
    /// </summary>
    public static string CurrentChoice(Shared shared, string choiceKey)
    {
        int underscore = choiceKey.IndexOf('_');
        string prefix = underscore < 0 ? choiceKey : choiceKey[..underscore];     // "combo"
        string item = underscore < 0 ? "" : choiceKey[(underscore + 1)..];         // "drift_x"

        Dictionary<string, string>? namesInUse = null;
        if (prefix == "pattern")
        {
            namesInUse = shared.Patterns;
        }
        else if (prefix == "rs")
        {
            namesInUse = shared.RsCases;
        }
        else if (prefix == "combo")
        {
            namesInUse = shared.ScaledCombos;
        }

        if (namesInUse != null && namesInUse.TryGetValue(item, out string? nameInUse) && !string.IsNullOrEmpty(nameInUse))
        {
            return nameInUse;
        }
        if (shared.UserInputs.LoadSelection.TryGetValue(choiceKey, out string? lastPick) && !string.IsNullOrEmpty(lastPick))
        {
            return lastPick;
        }
        return Step00Preflight.NoneChoice;
    }

    // ================================================================= OK
    private void OnOkClicked(object? sender, EventArgs e)
    {
        LoadSelection.Clear();
        foreach (KeyValuePair<string, ComboBox> pair in _dropDowns)
        {
            LoadSelection[pair.Key] = pair.Value.SelectedItem?.ToString() ?? Step00Preflight.NoneChoice;
        }
        DialogResult = DialogResult.OK;                  // closes the window
    }

    /// <summary>One line for the log, e.g. "pattern_design_x = EQX, rs_x = SpecX, ...".</summary>
    public static string Describe(Dictionary<string, string> loadSelection)
    {
        List<string> parts = new();
        foreach (KeyValuePair<string, string> pair in loadSelection)
        {
            parts.Add($"{pair.Key} = {pair.Value}");
        }
        return string.Join(", ", parts);
    }
}
