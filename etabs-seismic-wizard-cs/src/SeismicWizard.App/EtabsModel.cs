// EtabsModel.cs - talk to the ETABS program that is open on your computer (ETABS v23).
//
// Used by: Program.cs (creates an EtabsModel when you start the program without --offline).
// It is one of the three IModel classes (see IModel.cs), so the steps do not know it is "live".
//
//     EtabsModel model = new EtabsModel();          attach to the running ETABS, switch units to kN-m-C
//     List<Row>? rows = model.ReadRaw("Story Drifts"); every row of a table, column TITLE -> text
//     model.ShowCombos(new[] { "_SCALED_SPECX" });     ADD load combinations to the result tables
//     model.Close();                                   put your own ETABS units back
//
// The wizard only READS the model. The only things it changes are the present units (restored in
// Close) and which load patterns / cases / combinations are "selected for display" in the tables.
//
// Every ETABS call returns a number: 0 = OK, anything else = ETABS refused. Each one is written to
// the log (log\wizard_log.txt), so you can see which call failed.
//
// This whole file is only compiled when ETABSv1.dll was found at build time (HAS_ETABS_API, see
// SeismicWizard.App.csproj). Without it the program works offline only.
//
// ABOUT THE ETABS API CALLS: every call to ETABS is in its own small method in the region
// "ETABS API calls" at the bottom, with the CSI signature in a comment. If a newer ETABS changes a
// signature, the compiler points at exactly one small method to fix.

#if HAS_ETABS_API

using ETABSv1;

namespace SeismicWizard.App;

public class EtabsModel : IModel
{
    private readonly cSapModel _sapModel;
    private readonly eUnits _originalUnits;                  // the user's own units, put back in Close()
    private bool _unitsChanged = false;
    private List<string> _tableNames = new();                // table keys, e.g. "Story Drifts"
    private readonly Dictionary<string, List<Row>> _cache = EtabsTables.NewNameDictionary<List<Row>>();
    private readonly List<string> _shownCombos = new();      // every combination asked for so far

    public string Name { get; }

    /// <summary>Attach to the ETABS that is open, switch to kN-m-C and select everything for display.
    /// Throws an exception with a friendly message if ETABS is not open.</summary>
    public EtabsModel()
    {
        _sapModel = Attach();
        Name = ModelFileName();
        _originalUnits = _sapModel.GetPresentUnits();
        Log.Write($"ETABS present units were {_originalUnits}");
        try
        {
            int code = _sapModel.SetPresentUnits(eUnits.kN_m_C);
            Log.Write($"SetPresentUnits(kN_m_C) returned {code}");
            _unitsChanged = true;
            SelectEverythingForDisplay();                    // first: tables only list selected cases
            _tableNames = ReadAvailableTableNames();
        }
        catch
        {
            Close();                                         // give the user's units back before stopping
            throw;
        }
        Log.Write($"Connected to ETABS model: {Name}", show: true);
        Log.Write($"ETABS has {_tableNames.Count} tables available");
    }

    // ================================================================= connect / disconnect
    /// <summary>Attach to the ETABS window that is already open.</summary>
    private static cSapModel Attach()
    {
        cOAPI? etabs;
        try
        {
            // CSI's way for ETABS v23: the Helper object finds the running ETABS.
            cHelper helper = new Helper();
            etabs = helper.GetObject("CSI.ETABS.API.ETABSObject");
        }
        catch (Exception error)
        {
            Log.Write($"Helper.GetObject failed: {error.Message}");
            throw new InvalidOperationException(
                "Could not attach to ETABS. Open ETABS with your analysed model first.\n\n" +
                "If ETABS is open: close it, run RegisterETABS.exe from the ETABS program folder " +
                "(right-click > Run as administrator), open ETABS and your model again.\n\n" +
                $"Details: {error.Message}", error);
        }
        if (etabs == null)
        {
            throw new InvalidOperationException("Could not attach to ETABS. Open ETABS with your analysed model first.");
        }
        return etabs.SapModel;
    }

    private string ModelFileName()
    {
        try
        {
            string fileName = _sapModel.GetModelFilename(true);     // true = with the folder
            return string.IsNullOrWhiteSpace(fileName) ? "ETABS model" : fileName;
        }
        catch (Exception error)
        {
            Log.Write($"GetModelFilename failed: {error.Message}");
            return "ETABS model";
        }
    }

    /// <summary>Put the user's own ETABS units back.</summary>
    public void Close()
    {
        if (!_unitsChanged)
        {
            return;
        }
        try
        {
            int code = _sapModel.SetPresentUnits(_originalUnits);
            Log.Write($"ETABS units restored to {_originalUnits} (return code {code})");
            _unitsChanged = false;
        }
        catch (Exception error)
        {
            Log.Write($"Could not restore ETABS units: {error.Message}");
        }
    }

    // ================================================================= what to show in the tables
    /// <summary>Result tables only contain the cases that are "selected for display". Select all
    /// load patterns and load cases, and no combinations yet (see ShowCombos).</summary>
    private void SelectEverythingForDisplay()
    {
        string[] patterns = LoadPatternNames();
        int code = SetPatternsForDisplay(patterns);
        Log.Write($"SetLoadPatternsSelectedForDisplay ({patterns.Length} patterns) returned {code}");

        string[] cases = LoadCaseNames();
        code = SetCasesForDisplay(cases);
        Log.Write($"SetLoadCasesSelectedForDisplay ({cases.Length} cases) returned {code}");

        code = SetCombosForDisplay(new string[0]);
        Log.Write($"SetLoadCombinationsSelectedForDisplay(none) returned {code}");
    }

    /// <summary>Make these load combinations appear in result tables. The names are ADDED to the
    /// ones asked for before (one step asking for its combos does not hide another step's combos).</summary>
    public void ShowCombos(IEnumerable<string> comboNames)
    {
        foreach (string name in comboNames)
        {
            if (!string.IsNullOrWhiteSpace(name) && !EtabsTables.NameInList(name, _shownCombos))
            {
                _shownCombos.Add(name);
            }
        }
        int code = SetCombosForDisplay(_shownCombos.ToArray());
        _cache.Clear();                                      // results change, so forget tables read before
        string shown = _shownCombos.Count == 0 ? "(none)" : string.Join(", ", _shownCombos);
        Log.Write($"Combinations shown in tables: {shown} (return code {code})");
    }

    public List<string> ComboNames()
    {
        return new List<string>(ComboNameArray());
    }

    public List<string> AvailableTableNames()
    {
        return new List<string>(_tableNames);
    }

    /// <summary>True if at least one load case has finished running (ETABS status 4 = finished).</summary>
    public bool AnalysisHasRun()
    {
        int[] statuses;
        try
        {
            statuses = CaseStatuses();
        }
        catch (Exception error)
        {
            Log.Write($"GetCaseStatus failed: {error.Message}");
            return false;
        }
        foreach (int status in statuses)
        {
            if (status == 4)
            {
                return true;
            }
        }
        return false;
    }

    // ================================================================= reading a table
    /// <summary>Every row of one ETABS table (column TITLE -> text), or null if this ETABS has no
    /// table with that name. Not case sensitive.</summary>
    public List<Row>? ReadRaw(string tableName)
    {
        if (_cache.TryGetValue(tableName, out List<Row>? cached))
        {
            return cached;
        }
        string? exactName = ExactTableName(tableName);
        if (exactName == null)
        {
            return null;
        }

        (List<string> columnKeys, List<List<string>> data) = ReadTableAnyWay(exactName);
        List<string> columnTitles = ColumnTitles(exactName, columnKeys);
        List<Row> table = new();
        foreach (List<string> cells in data)
        {
            Row row = new();
            for (int column = 0; column < columnTitles.Count && column < cells.Count; column++)
            {
                row[columnTitles[column]] = cells[column];
            }
            table.Add(row);
        }
        Log.Write($"Read ETABS table '{exactName}': {table.Count} rows");
        _cache[tableName] = table;
        return table;
    }

    /// <summary>The table name as ETABS spells it. If it is not in the list, read the list again
    /// once (a table can appear after the analysis was run), then give up.</summary>
    private string? ExactTableName(string tableName)
    {
        string? found = EtabsTables.FindName(_tableNames, tableName);
        if (found != null)
        {
            return found;
        }
        _tableNames = ReadAvailableTableNames();
        found = EtabsTables.FindName(_tableNames, tableName);
        if (found == null)
        {
            Log.Write($"ETABS has no table '{tableName}'");
        }
        return found;
    }

    /// <summary>
    /// The API gives column KEYS (e.g. "XDir", "EccRatio"), but the steps use the column TITLES you
    /// see in ETABS and in Excel exports (e.g. "X Dir?", "Ecc Ratio"). Translate keys to titles.
    /// A key without a known title is kept as it is.
    /// </summary>
    private List<string> ColumnTitles(string tableName, List<string> columnKeys)
    {
        Dictionary<string, string> keyToTitle = ReadFieldTitles(tableName);
        List<string> titles = new();
        foreach (string key in columnKeys)
        {
            titles.Add(keyToTitle.TryGetValue(key, out string? title) ? title : key);
        }
        return titles;
    }

    /// <summary>{column key: column title} from GetAllFieldsInTable. Empty if that call fails.</summary>
    private Dictionary<string, string> ReadFieldTitles(string tableName)
    {
        Dictionary<string, string> keyToTitle = new();
        try
        {
            (string[] keys, string[] titles) = FieldKeysAndTitles(tableName);
            for (int index = 0; index < keys.Length && index < titles.Length; index++)
            {
                keyToTitle[keys[index]] = string.IsNullOrEmpty(titles[index]) ? keys[index] : titles[index];
            }
        }
        catch (Exception error)
        {
            Log.Write($"GetAllFieldsInTable('{tableName}') failed: {error.Message}");
        }
        return keyToTitle;
    }

    /// <summary>Some ETABS builds refuse one call or another: try the array call, then CSV text,
    /// then a CSV file. Each Try... returns (column keys, rows) or null, and adds to `attempts`.</summary>
    private (List<string>, List<List<string>>) ReadTableAnyWay(string tableName)
    {
        List<string> attempts = new();
        (List<string>, List<List<string>>)? table = TryArrayCall(tableName, attempts);
        if (table == null)
        {
            table = TryCsvStringCall(tableName, attempts);
        }
        if (table == null)
        {
            table = TryCsvFileCall(tableName, attempts);
        }
        if (table == null)
        {
            throw new InvalidOperationException(
                $"ETABS refused to give table '{tableName}'. Tried: {string.Join("; ", attempts)}");
        }
        return table.Value;
    }

    /// <summary>GetTableForDisplayArray, with group "All" and then "" (all objects).</summary>
    private (List<string>, List<List<string>>)? TryArrayCall(string tableName, List<string> attempts)
    {
        foreach (string group in new[] { "All", "" })
        {
            try
            {
                (int code, string[] fieldKeys, int records, string[] data) = TableArray(tableName, group);
                Log.Write($"GetTableForDisplayArray('{tableName}', group '{group}') returned {code}");
                if (code == 0)
                {
                    return (new List<string>(fieldKeys), CutIntoRows(data, fieldKeys.Length, records, tableName));
                }
                attempts.Add($"array call (group '{group}') returned {code}");
            }
            catch (Exception error)
            {
                attempts.Add($"array call (group '{group}') failed: {error.Message}");
            }
        }
        return null;
    }

    /// <summary>
    /// TableData is ONE long list, row after row: record 0 field 0, record 0 field 1, ...
    /// Cut it into rows of `width` cells.
    ///     ["L2", "0.001", "L1", "0.002"], width 2 -> [["L2", "0.001"], ["L1", "0.002"]]
    /// </summary>
    private static List<List<string>> CutIntoRows(string[] data, int width, int records, string tableName)
    {
        List<List<string>> rows = new();
        if (width == 0 || records == 0)
        {
            return rows;
        }
        if (data.Length != width * records)
        {
            Log.Write($"Table '{tableName}': {data.Length} values for {records} rows x {width} columns; " +
                      "only complete rows are used");
        }
        for (int start = 0; start + width <= data.Length && rows.Count < records; start += width)
        {
            List<string> row = new();
            for (int column = 0; column < width; column++)
            {
                row.Add(data[start + column] ?? "");
            }
            rows.Add(row);
        }
        return rows;
    }

    /// <summary>GetTableForDisplayCSVString, with group "All" and then "".</summary>
    private (List<string>, List<List<string>>)? TryCsvStringCall(string tableName, List<string> attempts)
    {
        foreach (string group in new[] { "All", "" })
        {
            try
            {
                (int code, string csvText) = TableCsvString(tableName, group);
                Log.Write($"GetTableForDisplayCSVString('{tableName}', group '{group}') returned {code}");
                if (code == 0 && !string.IsNullOrEmpty(csvText))
                {
                    return EtabsCsv.Parse(csvText);
                }
                attempts.Add($"CSV call (group '{group}') returned {code}");
            }
            catch (Exception error)
            {
                attempts.Add($"CSV call (group '{group}') failed: {error.Message}");
            }
        }
        return null;
    }

    /// <summary>GetTableForDisplayCSVFile into a temporary file, then read the file.</summary>
    private (List<string>, List<List<string>>)? TryCsvFileCall(string tableName, List<string> attempts)
    {
        string csvPath = Path.Combine(Path.GetTempPath(), $"etabs_wizard_{Environment.ProcessId}.csv");
        try
        {
            int code = TableCsvFile(tableName, "All", csvPath);
            Log.Write($"GetTableForDisplayCSVFile('{tableName}') returned {code}");
            if (code == 0 && File.Exists(csvPath))
            {
                return EtabsCsv.Parse(File.ReadAllText(csvPath));
            }
            attempts.Add($"CSV file call returned {code}");
        }
        catch (Exception error)
        {
            attempts.Add($"CSV file call failed: {error.Message}");
        }
        finally
        {
            if (File.Exists(csvPath))
            {
                File.Delete(csvPath);
            }
        }
        return null;
    }

    private List<string> ReadAvailableTableNames()
    {
        try
        {
            string[] tableKeys = AvailableTableKeys();
            return new List<string>(tableKeys);
        }
        catch (Exception error)
        {
            Log.Write($"GetAvailableTables failed: {error.Message}");
            return new List<string>();
        }
    }

    // ================================================================= ETABS API calls
    // One small method per ETABS call, with the signature from the CSI API help (ETABS v23,
    // ETABSv1.dll). Arrays are filled in BY ETABS: we pass an empty array with `ref`.
    // Every method writes its return code to the log (0 = OK).

    // cLoadPatterns: int GetNameList(ref int NumberNames, ref string[] MyName)
    private string[] LoadPatternNames()
    {
        int count = 0;
        string[] names = new string[0];
        int code = _sapModel.LoadPatterns.GetNameList(ref count, ref names);
        Log.Write($"LoadPatterns.GetNameList returned {code} ({count} names)");
        return names ?? new string[0];
    }

    // cLoadCases: int GetNameList(ref int NumberNames, ref string[] MyName)
    // (SAP2000 has an extra optional CaseType argument; it is left at its default = all cases.)
    private string[] LoadCaseNames()
    {
        int count = 0;
        string[] names = new string[0];
        int code = _sapModel.LoadCases.GetNameList(ref count, ref names);
        Log.Write($"LoadCases.GetNameList returned {code} ({count} names)");
        return names ?? new string[0];
    }

    // cCombo (SapModel.RespCombo): int GetNameList(ref int NumberNames, ref string[] MyName)
    private string[] ComboNameArray()
    {
        int count = 0;
        string[] names = new string[0];
        int code = _sapModel.RespCombo.GetNameList(ref count, ref names);
        Log.Write($"RespCombo.GetNameList returned {code} ({count} names)");
        return names ?? new string[0];
    }

    // cDatabaseTables: int SetLoadPatternsSelectedForDisplay(ref string[] LoadPatternList)
    private int SetPatternsForDisplay(string[] names)
    {
        return _sapModel.DatabaseTables.SetLoadPatternsSelectedForDisplay(ref names);
    }

    // cDatabaseTables: int SetLoadCasesSelectedForDisplay(ref string[] LoadCaseList)
    private int SetCasesForDisplay(string[] names)
    {
        return _sapModel.DatabaseTables.SetLoadCasesSelectedForDisplay(ref names);
    }

    // cDatabaseTables: int SetLoadCombinationsSelectedForDisplay(ref string[] LoadCombinationList)
    private int SetCombosForDisplay(string[] names)
    {
        return _sapModel.DatabaseTables.SetLoadCombinationsSelectedForDisplay(ref names);
    }

    // cAnalyze: int GetCaseStatus(ref int NumberItems, ref string[] CaseName, ref int[] Status)
    // Status: 1 = not run, 2 = could not start, 3 = not finished, 4 = finished.
    private int[] CaseStatuses()
    {
        int count = 0;
        string[] caseNames = new string[0];
        int[] statuses = new int[0];
        int code = _sapModel.Analyze.GetCaseStatus(ref count, ref caseNames, ref statuses);
        Log.Write($"GetCaseStatus returned {code} ({count} cases)");
        return statuses ?? new int[0];
    }

    // cDatabaseTables: int GetAvailableTables(ref int NumberTables, ref string[] TableKey,
    //                                         ref string[] TableName, ref int[] ImportType)
    // TableKey is the name used in all the other table calls (e.g. "Story Drifts").
    private string[] AvailableTableKeys()
    {
        int count = 0;
        string[] tableKeys = new string[0];
        string[] tableNames = new string[0];
        int[] importTypes = new int[0];
        int code = _sapModel.DatabaseTables.GetAvailableTables(ref count, ref tableKeys, ref tableNames, ref importTypes);
        Log.Write($"GetAvailableTables returned {code} ({count} tables)");
        return tableKeys ?? new string[0];
    }

    // cDatabaseTables: int GetAllFieldsInTable(string TableKey, ref int TableVersion,
    //     ref int NumberFields, ref string[] FieldKey, ref string[] FieldName,
    //     ref string[] Description, ref string[] UnitsString, ref bool[] IsImportable)
    // FieldName is the column TITLE shown in ETABS.
    private (string[] Keys, string[] Titles) FieldKeysAndTitles(string tableName)
    {
        int tableVersion = 0;
        int count = 0;
        string[] fieldKeys = new string[0];
        string[] fieldNames = new string[0];
        string[] descriptions = new string[0];
        string[] units = new string[0];
        bool[] isImportable = new bool[0];
        int code = _sapModel.DatabaseTables.GetAllFieldsInTable(tableName, ref tableVersion, ref count,
            ref fieldKeys, ref fieldNames, ref descriptions, ref units, ref isImportable);
        Log.Write($"GetAllFieldsInTable('{tableName}') returned {code} ({count} fields)");
        return (fieldKeys ?? new string[0], fieldNames ?? new string[0]);
    }

    // cDatabaseTables: int GetTableForDisplayArray(string TableKey, ref string[] FieldKeyList,
    //     string GroupName, ref int TableVersion, ref string[] FieldsKeysIncluded,
    //     ref int NumberRecords, ref string[] TableData)
    // An empty FieldKeyList = all columns. TableData is row after row (NumberRecords x fields).
    private (int Code, string[] FieldKeys, int Records, string[] Data) TableArray(string tableName, string group)
    {
        string[] fieldKeyList = new string[0];
        int tableVersion = 0;
        string[] fieldsIncluded = new string[0];
        int records = 0;
        string[] data = new string[0];
        int code = _sapModel.DatabaseTables.GetTableForDisplayArray(tableName, ref fieldKeyList, group,
            ref tableVersion, ref fieldsIncluded, ref records, ref data);
        return (code, fieldsIncluded ?? new string[0], records, data ?? new string[0]);
    }

    // cDatabaseTables: int GetTableForDisplayCSVString(string TableKey, ref string[] FieldKeyList,
    //     string GroupName, ref int TableVersion, ref string csvString, [optional separator])
    // The optional separator argument is left out (default = comma).
    private (int Code, string CsvText) TableCsvString(string tableName, string group)
    {
        string[] fieldKeyList = new string[0];
        int tableVersion = 0;
        string csvText = "";
        int code = _sapModel.DatabaseTables.GetTableForDisplayCSVString(tableName, ref fieldKeyList, group,
            ref tableVersion, ref csvText);
        return (code, csvText ?? "");
    }

    // cDatabaseTables: int GetTableForDisplayCSVFile(string TableKey, ref string[] FieldKeyList,
    //     string GroupName, ref int TableVersion, string csvFilePath, [optional separator])
    private int TableCsvFile(string tableName, string group, string csvPath)
    {
        string[] fieldKeyList = new string[0];
        int tableVersion = 0;
        return _sapModel.DatabaseTables.GetTableForDisplayCSVFile(tableName, ref fieldKeyList, group,
            ref tableVersion, csvPath);
    }
}

#endif
