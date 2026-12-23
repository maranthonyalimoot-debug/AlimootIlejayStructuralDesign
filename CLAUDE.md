# Instructions for Claude in this repository

## ETABS seismic wizard: keep the Python and C# versions the same

The wizard exists twice:

- `etabs-seismic-wizard/` is the Python version.
- `etabs-seismic-wizard-cs/` is the C# version.

**Rule: any change to the Python version is also made in the C# version, in the same piece of work** (and the other way round). This covers new checks, changed formulas, messages, statuses, Settings values, steps, exports and the window. A change is not finished until both versions have it.

Where the two versions match up:

| Python | C# |
|---|---|
| `step_NN_*.py` | `src/SeismicWizard.Core/Steps/StepNN*.cs` |
| `nscp2015.py` | `src/SeismicWizard.Core/Nscp2015.cs` |
| `etabs_tables.py` | `src/SeismicWizard.Core/EtabsTables.cs` |
| `settings.py` | `src/SeismicWizard.Core/Settings.cs` and `UserInputs.cs` (user inputs) |
| `shared` keys, documented in `step_list.py` | `Shared` properties, documented in `Shared.cs`. A new key needs both. |
| `wizard_runner.py` | `src/SeismicWizard.Core/WizardRunner.cs` |
| `export_*.py` | `src/SeismicWizard.Core/Exports/*.cs` |
| `window.py` | `src/SeismicWizard.App/MainWindow.cs`, `InputsDialog.cs`, `ChooseLoadsDialog.cs` |
| `etabs_connect.py` | `src/SeismicWizard.App/EtabsModel.cs` |
| `tests/` (pytest) | `tests/SeismicWizard.Tests/` (xUnit) |

What to do for every change:

1. Make the change in both versions. Messages use the same text; in the C# version, "settings.py" in a message becomes "Settings.cs".
2. Add or update the test in both versions.
3. Run both test suites:
   - Python: `cd etabs-seismic-wizard && python3 -m pytest -q tests`
   - C#: `cd etabs-seismic-wizard-cs && dotnet test tests/SeismicWizard.Tests`
4. If the private sample tables are present, run both offline batches on them and compare. Use only `etabs-seismic-wizard/private/`, which is git-ignored, and never commit or quote it.
   - Python: `python3 main.py --offline private/sample_project_tables.xlsx --batch --out DIR`
   - C#: `dotnet run --project src/SeismicWizard.Cli -- --offline ../etabs-seismic-wizard/private/sample_project_tables.xlsx --out DIR`
5. Tell the user that both versions were changed and tested.

The WinForms app does not build with the Linux .NET SDK. To check it, build the Cli and the Tests projects by path instead of the whole solution.

## Privacy

- Never commit or push anything from `etabs-seismic-wizard/private/`.
- Never commit or push the client project name or the user's file paths.
- Tests use made-up numbers only.

## Code style (the owner is learning to code)

Keep both versions easy to read:

- short functions and methods
- plain loops
- comments that explain the engineering, with NSCP clause numbers
- in C#, explicit types instead of `var`
