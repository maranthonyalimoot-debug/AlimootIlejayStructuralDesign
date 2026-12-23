# ETABS Helper for NSCP 2015 – Seismic (C# version)

A Windows program that reads your **analysed ETABS model** and walks you through the NSCP 2015
(UBC-97 basis) seismic checks **one step at a time**. It is the C# version of the Python program
in `../etabs-seismic-wizard/`: same steps, same checks, same window.

Each step shows its result and a status:

| Status | Meaning |
|--------|---------|
| ✓ PASS  | check satisfied (green) |
| i NOTE  | information / engineer's judgment, nothing wrong (blue) |
| ! WARN  | look at it, you can continue (amber) |
| ✗ FAIL  | code check not met (red in the report), you can continue (red) |
| ■ BLOCK | fix the model in ETABS, re-run the analysis, then press **Re-check from here** (dark red) |

**The program never changes your ETABS model.** It only reads tables and tells you the values you
need (required eccentricity, RS scale factor, and so on). You make the changes yourself. The only
things it touches are the display units (switched to kN-m-C while it reads, and put back when you
close the program) and which load cases/combinations are "selected for display" in the tables.

At any time you can export an **Excel** workbook, a **PDF** report and the **raw ETABS tables** the
steps used.

---

## 1. The folders

```
SeismicWizard.sln              open this in Visual Studio
src/
  SeismicWizard.Core/          ALL the engineering: steps, NSCP formulas, table reading, exports.
                               No window and no ETABS, so it builds and is tested on any computer.
    Settings.cs                every name, limit and default value in one place
    Shared.cs                  the values steps hand to later steps (the "contract")
    UserInputs.cs              what you type in the Inputs window
    WizardRunner.cs            runs the steps in order (Needs / Writes, BLOCK rules, Re-check)
    StepList.cs                the ordered list of steps
    Steps/Step00Preflight.cs   ... Steps/Step11LoadCombinations.cs: one class per step
    Nscp2015.cs                the code formulas (no ETABS), easy to test
    EtabsTables.cs             ReadTable and the helpers every step uses (SelectRows, LargestAbs ...)
    OfflineModel.cs            pretend to be ETABS, using tables exported to Excel
    Exports/                   Excel report, PDF report, raw ETABS tables
    Log.cs                     writes log\wizard_log.txt
  SeismicWizard.App/           the Windows program (WinForms) and the live ETABS connection
    Program.cs                 START HERE: opens live ETABS or offline tables, then the window
    MainWindow.cs              the window: step list, result tabs, buttons
    InputsDialog.cs            the "Inputs..." window
    ChooseLoadsDialog.cs       the "Choose loads..." window
    EtabsModel.cs              talks to the running ETABS through the ETABS API (ETABSv1.dll)
    EtabsCsv.cs                reads the CSV text ETABS gives when its normal table call fails
  SeismicWizard.Cli/           command-line program: offline batch run, writes all reports
tests/
  SeismicWizard.Tests/         automatic tests with made-up numbers (FakeModel = pretend ETABS)
```

**Why four projects?** The checks (Core) must not depend on a window or on ETABS: then you can
test every step with made-up tables, run the whole wizard on a laptop without ETABS (offline), and
use the same code from the window (App) and the command line (Cli). Only the App knows about
WinForms and ETABS.

The three "models" all look the same to a step (`IModel`): `EtabsModel` (live ETABS),
`OfflineModel` (Excel export) and `FakeModel` (tests). A step cannot tell where its tables come from.

## 2. What you need

- **Windows** with **ETABS v23** (for live mode). Offline mode needs no ETABS.
- **Visual Studio 2022** (Community is free) with the workload **".NET desktop development"**.
  It includes the .NET 8 SDK. (Or just the .NET 8 SDK from microsoft.com, if you work from the
  command line.)

## 3. Where ETABSv1.dll comes from

`ETABSv1.dll` is the ETABS API. It is installed with ETABS, in the ETABS program folder:

```
C:\Program Files\Computers and Structures\ETABS 23\ETABSv1.dll
```

The App project looks for it there (`EtabsApiFolder` in `src/SeismicWizard.App/SeismicWizard.App.csproj`).

- **ETABS is installed somewhere else** (other drive, other version): change the line
  `<EtabsApiFolder ...>C:\Program Files\Computers and Structures\ETABS 23</EtabsApiFolder>`
  in that file, or build with
  `dotnet build -p:EtabsApiFolder="D:\CSI\ETABS 23"`.
- **The dll is not found** (for example on a computer without ETABS): the program still builds,
  but only offline mode works. When you start it, it says
  "ETABSv1.dll was not found at build time: offline mode only" and offers to open an Excel export.
- The dll is copied next to `SeismicWizard.exe` when you build. After an ETABS update, **build
  again**, so the program uses the dll of the ETABS version you have.
- **"Could not attach to ETABS" although ETABS is open:** close ETABS, run `RegisterETABS.exe` from
  the ETABS program folder with right-click > **Run as administrator** (per the CSI API
  documentation), open ETABS and your model again and start the program.

## 4. Open, build and run in Visual Studio

1. Double-click `SeismicWizard.sln`.
2. In **Solution Explorer**, right-click **SeismicWizard.App** > **Set as Startup Project**.
3. Open ETABS v23 with your model and **run the analysis**.
4. Press **F5** (Start). The window opens and connects to ETABS.

To run it **offline** from Visual Studio: right-click SeismicWizard.App > Properties > Debug >
Open debug launch profiles UI > Command line arguments: `--offline "C:\path\to\tables.xlsx"`.

## 5. Build and run from a command prompt

Open a command prompt in this folder (`etabs-seismic-wizard-cs`):

```
dotnet build
dotnet run --project src/SeismicWizard.App                                     live ETABS
dotnet run --project src/SeismicWizard.App -- --offline C:\Jobs\tables.xlsx    offline, window
dotnet run --project src/SeismicWizard.Cli -- --offline C:\Jobs\tables.xlsx --out C:\Jobs\reports
```

The last line is the **command-line program** (no window): it runs every step until the first
BLOCK, prints one line per step and writes the Excel report, the PDF report and the raw ETABS
tables to the `--out` folder. `--offline` takes one `.xlsx` file or a folder of `.xlsx` files.

**On Linux / macOS** (for example a build server): Core, Cli and the tests build and run normally.
The App builds too (thanks to `EnableWindowsTargeting`) **if your .NET SDK is Microsoft's own
build**; some Linux distribution packages of the SDK (for example Ubuntu's `dotnet-sdk-8.0`) leave
out the Windows desktop part, and then only `dotnet build src/SeismicWizard.Cli` and
`dotnet test tests/SeismicWizard.Tests` work. The App only *runs* on Windows.

## 6. Make one .exe to give to a colleague

```
dotnet publish src/SeismicWizard.App -c Release -r win-x64 --self-contained -p:PublishSingleFile=true
```

The program is then in `src/SeismicWizard.App/bin/Release/net8.0-windows/win-x64/publish/`
(`SeismicWizard.exe`). It runs on a Windows PC without installing .NET. Build it on a PC with
ETABS (so live mode is in it). The `log\` and `output\` folders are made next to the .exe.

## 7. Using the program

1. Open ETABS v23 with your model and **run the analysis**. Start the program.
2. Press **Inputs...** to check the wall cracking stress, Ct units, seismic zone, structural system
   and (optional) ground floor area.
3. Press **Run this step** for step 0, then **Next ▶** for each next step (Next runs a step that has
   not run yet).
4. Click a step in the list on the left to see its result again: **Results** (key numbers),
   **Messages**, and one tab per detail table.
5. If a step is **BLOCK**: fix the model in ETABS, re-run the analysis, select the step and press
   **Re-check from here**. Every later step is run again.
6. **Your load names do not have to match anything.** Step 0 guesses the seismic patterns, the RS
   cases and the scaled RS combinations and shows its guesses in the "What the wizard found" tab.
   If a guess is wrong, press **Choose loads...**: one drop-down per item, filled with the names in
   your model, each starting at the name in use. Pick, press **OK - re-check**: the wizard runs
   again from step 0 with your picks.
7. **Export Excel / Export PDF / Export ETABS tables used** at any time. If saving fails, the file
   is probably open in Excel or a PDF viewer: close it and try again.

## 8. How the steps work (Shared, Needs, Writes)

Every step is one class in `src/SeismicWizard.Core/Steps/` with four things:

```csharp
public string Title  => "2 - Modal Results";                           // shown in the window and reports
public string[] Needs  => new[] { nameof(Shared.SeismicStories) };      // values it READS
public string[] Writes => new[] { nameof(Shared.PeriodT_s), nameof(Shared.ModalSum) };   // values it WRITES
public StepResult Run(IModel model, Shared shared) { ... }
```

- **Shared** (`Shared.cs`) holds the values steps hand to later steps, for example the story list
  (step 0), the seismic weight W (step 1) or the periods (step 2). `null` means "not there yet".
- **Needs**: before a step runs, `WizardRunner` checks that each of these values is there. If one
  is missing the step is not run and shows BLOCK "Run step N first: missing ...". So a step does
  not check its Needs itself.
- **Writes**: just before a step runs, these values are set back to `null`, and again whenever an
  earlier step is run again. So an old value can never be used by mistake. A step writes only the
  values in its Writes list (a test checks this).
- A step reads tables only with `EtabsTables.ReadTable(model, "Table Name", result)`, and puts its
  answer in a `StepResult` (lines, messages, tables). The status is the worst status it added.
- A crash inside a step does not close the program: it becomes BLOCK "Unexpected error in step N"
  and the full error is in the log.

See **HOW_TO_ADD_A_STEP.md** to add your own step.

## 9. Offline: exporting the tables from ETABS

`File > Export > ETABS Tables to Excel`, select the tables, keep **kN, m** units and save the
`.xlsx` file (several files in one folder also work). The tables the steps read are listed in the
Python README (`../etabs-seismic-wizard/README.md`, section 3); a missing optional table gives a
NOTE that names it. When you export, also select the combinations `_SCALED_SPECX`, `_SCALED_SPECY`,
`_SCALED_SPECX_DRIFT`, `_SCALED_SPECY_DRIFT` (or your own scaled RS combinations) and your seismic
strength combinations, so Base Reactions, Story Drifts and Pier Forces contain their results.

The "Export ETABS tables used" file has the same layout, so it can be opened again with `--offline`.

## 10. Reading the log

Every run writes `log\wizard_log.txt` next to the program: every table read (name and number of
rows), every ETABS API call with its return code (0 = OK), the key numbers each step computed and
each step's status. The log of the run before is kept as `log\wizard_log_previous.txt`. If
something unexpected happens, the program shows a message that points to this file. Read an error
from the **top**: the first line says what went wrong, the lines below say in which file and line.

## 11. Running the tests

```
dotnet test tests/SeismicWizard.Tests
```

(or in Visual Studio: **Test > Run All Tests**). All tests use small made-up numbers, so they run
without ETABS. All tests should pass.
