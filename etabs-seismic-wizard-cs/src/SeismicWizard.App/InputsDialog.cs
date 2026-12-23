// InputsDialog.cs - the "Inputs..." window: the values the engineer types (UserInputs).
//
// Used by: MainWindow.cs (OnInputsClicked).
//
//     using InputsDialog dialog = new(userInputs.Copy());
//     if (dialog.ShowDialog(owner) == DialogResult.OK) { use dialog.EditedInputs }
//
// Save checks the typed values first. A wrong value shows what is wrong and the window stays open.
// The loads picked in "Choose loads..." (UserInputs.LoadSelection) are kept as they are.

using System.Globalization;

namespace SeismicWizard.App;

public class InputsDialog : Form
{
    // The labels for "Structural system" (report only). You may also type your own.
    private static readonly string[] StructuralSystems =
    {
        "Dual system", "Building frame system", "Bearing wall system",
        "Moment-resisting frame system", "Cantilevered column system",
    };

    private readonly TextBox _crackingStressBox = new() { Width = 110 };
    private readonly CheckBox _ctInFtBox = new() { AutoSize = true };
    private readonly ComboBox _zoneBox = new() { Width = 110, DropDownStyle = ComboBoxStyle.DropDownList };
    private readonly ComboBox _systemBox = new() { Width = 230, DropDownStyle = ComboBoxStyle.DropDown };
    private readonly TextBox _areaBox = new() { Width = 110 };

    /// <summary>The inputs with the typed values (only valid after Save = DialogResult.OK).</summary>
    public UserInputs EditedInputs { get; }

    /// <summary>userInputs: a COPY of the inputs in use; Save writes the typed values into it.</summary>
    public InputsDialog(UserInputs userInputs)
    {
        EditedInputs = userInputs;
        Text = "Inputs";
        FormBorderStyle = FormBorderStyle.FixedDialog;
        MaximizeBox = false;
        MinimizeBox = false;
        ShowInTaskbar = false;
        StartPosition = FormStartPosition.CenterParent;
        AutoSize = true;
        AutoSizeMode = AutoSizeMode.GrowAndShrink;
        Font = new Font("Segoe UI", 9f);

        FillBoxes(userInputs);
        Controls.Add(BuildLayout());
    }

    // ================================================================= building the window
    private void FillBoxes(UserInputs userInputs)
    {
        _crackingStressBox.Text = userInputs.WallCrackingStress_kPa.ToString(CultureInfo.InvariantCulture);
        _ctInFtBox.Checked = userInputs.CtIsInFtUnits;
        _zoneBox.Items.AddRange(new object[] { "4", "2" });
        _zoneBox.SelectedItem = userInputs.SeismicZone == 2 ? "2" : "4";
        _systemBox.Items.AddRange(StructuralSystems);
        _systemBox.Text = userInputs.StructuralSystem;
        _areaBox.Text = userInputs.GroundFloorArea_m2 == null
            ? ""
            : userInputs.GroundFloorArea_m2.Value.ToString(CultureInfo.InvariantCulture);
    }

    /// <summary>Three columns: label | box | unit. The Save / Cancel buttons below, on the right.</summary>
    private Control BuildLayout()
    {
        TableLayoutPanel layout = new()
        {
            ColumnCount = 3,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            Padding = new Padding(8),
        };
        AddRow(layout, 0, "Wall cracking stress", _crackingStressBox, "kPa");
        AddRow(layout, 1, "Ct in the ETABS pattern is in ft units", _ctInFtBox, "");
        AddRow(layout, 2, "Seismic zone", _zoneBox, "");
        AddRow(layout, 3, "Structural system (report only)", _systemBox, "");
        AddRow(layout, 4, "Ground floor area (optional)", _areaBox, "m²");

        FlowLayoutPanel buttons = new()
        {
            FlowDirection = FlowDirection.RightToLeft,
            AutoSize = true,
            Dock = DockStyle.Fill,
            Padding = new Padding(0, 8, 0, 0),
        };
        Button saveButton = new() { Text = "Save", AutoSize = true };
        saveButton.Click += OnSaveClicked;
        Button cancelButton = new() { Text = "Cancel", AutoSize = true, DialogResult = DialogResult.Cancel };
        buttons.Controls.Add(saveButton);                // right-most
        buttons.Controls.Add(cancelButton);
        layout.Controls.Add(buttons, 0, 5);
        layout.SetColumnSpan(buttons, 3);

        AcceptButton = saveButton;                       // Enter = Save
        CancelButton = cancelButton;                     // Esc = Cancel
        return layout;
    }

    private static void AddRow(TableLayoutPanel layout, int row, string label, Control box, string unit)
    {
        layout.Controls.Add(new Label { Text = label, AutoSize = true, Anchor = AnchorStyles.Left,
                                        Margin = new Padding(3, 6, 12, 6) }, 0, row);
        box.Anchor = AnchorStyles.Left;
        layout.Controls.Add(box, 1, row);
        layout.Controls.Add(new Label { Text = unit, AutoSize = true, Anchor = AnchorStyles.Left }, 2, row);
    }

    // ================================================================= Save
    private void OnSaveClicked(object? sender, EventArgs e)
    {
        if (!ReadBoxes())
        {
            return;                                      // a box had a wrong value; the window stays open
        }
        DialogResult = DialogResult.OK;                  // closes the window
    }

    /// <summary>Check the typed values and put them in EditedInputs. False (after showing what is
    /// wrong) if a value is not right; then nothing is changed.</summary>
    private bool ReadBoxes()
    {
        double? crackingStress_kPa = NumberOrNull(_crackingStressBox.Text);
        if (crackingStress_kPa == null || crackingStress_kPa <= 0)
        {
            ShowProblem("Wall cracking stress must be a positive number in kPa, e.g. 3280 for 0.62·√28 MPa.");
            return false;
        }
        string areaText = _areaBox.Text.Trim();
        double? groundFloorArea_m2 = NumberOrNull(areaText);
        if (areaText != "" && (groundFloorArea_m2 == null || groundFloorArea_m2 <= 0))
        {
            ShowProblem("Ground floor area must be a positive number in m², or leave it blank.");
            return false;
        }

        EditedInputs.WallCrackingStress_kPa = crackingStress_kPa.Value;
        EditedInputs.CtIsInFtUnits = _ctInFtBox.Checked;
        EditedInputs.SeismicZone = int.Parse((string)_zoneBox.SelectedItem!, CultureInfo.InvariantCulture);
        EditedInputs.StructuralSystem = _systemBox.Text.Trim();
        EditedInputs.GroundFloorArea_m2 = areaText == "" ? null : groundFloorArea_m2;
        return true;
    }

    private void ShowProblem(string text)
    {
        MessageBox.Show(this, text, "Inputs", MessageBoxButtons.OK, MessageBoxIcon.Error);
    }

    /// <summary>"3280" -> 3280.0, "3,280" -> 3280.0, "" or "abc" -> null. A dot is the decimal point.</summary>
    public static double? NumberOrNull(string text)
    {
        string cleaned = text.Replace(",", "").Trim();
        if (double.TryParse(cleaned, NumberStyles.Float, CultureInfo.InvariantCulture, out double number)
            && double.IsFinite(number))
        {
            return number;
        }
        return null;
    }

    /// <summary>One line for the log, e.g. "wall cracking stress 3280 kPa, Ct in ft True, ...".</summary>
    public static string Describe(UserInputs inputs)
    {
        string area = inputs.GroundFloorArea_m2 == null ? "(blank)" : $"{inputs.GroundFloorArea_m2} m²";
        return $"wall cracking stress {inputs.WallCrackingStress_kPa} kPa, Ct in ft units {inputs.CtIsInFtUnits}, " +
               $"seismic zone {inputs.SeismicZone}, structural system '{inputs.StructuralSystem}', " +
               $"ground floor area {area}";
    }
}
