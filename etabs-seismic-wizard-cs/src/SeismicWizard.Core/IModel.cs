// IModel.cs - what a step may ask of "the model". Three classes do this:
//     EtabsModel   (the App project)  the running ETABS, through the ETABS API
//     OfflineModel (this project)     tables exported from ETABS to Excel
//     FakeModel    (the tests)        tables typed by hand in a test
// So a step cannot tell (and does not care) where the tables come from.

namespace SeismicWizard;

public interface IModel
{
    /// <summary>Model file name, shown in the window and the reports.</summary>
    string Name { get; }

    /// <summary>All rows of one table (not case sensitive), or null if there is no such table.
    /// Steps call EtabsTables.ReadTable instead (it also tries other spellings).</summary>
    List<Row>? ReadRaw(string tableName);

    List<string> AvailableTableNames();

    /// <summary>Make these load combinations appear in result tables (ADDED to the ones shown before).</summary>
    void ShowCombos(IEnumerable<string> comboNames);

    List<string> ComboNames();

    bool AnalysisHasRun();

    /// <summary>Disconnect (live ETABS: put the user's units back).</summary>
    void Close();
}
