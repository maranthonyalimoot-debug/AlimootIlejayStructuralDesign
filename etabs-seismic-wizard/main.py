"""
main.py - START HERE. Opens the wizard window (or runs everything without a window).

Used by: you, from a terminal / command prompt:

    python main.py                                   window, connected to the ETABS that is open
    python main.py --offline tables.xlsx             window, using tables exported from ETABS
    python main.py --offline tables.xlsx --batch     no window: run all steps, write the reports
    python main.py --offline my_folder --batch --out reports

ETABS tables read: none itself (the steps read them).
`shared` keys: creates "user_inputs" (through wizard_runner.new_session).

--offline takes one .xlsx file or a folder of .xlsx files (see offline_model.py).
The log (log/wizard_log.txt) and the default output folder are next to this file, wherever you
start from (see settings.PROGRAM_FOLDER). The terminal only shows the important lines.
--batch runs the steps until the first BLOCK, prints the status of each step, then writes the
Excel report, the PDF report and the raw ETABS tables to the --out folder (default "output").
"""

import argparse
import os
import sys

import settings
import wizard_runner
from log_file import log, start_new_log


# ============================================================================= command line
def read_command_line(arguments=None):
    """What the user typed after 'python main.py'."""
    parser = argparse.ArgumentParser(
        description="ETABS Helper for NSCP 2015 - Seismic: step-by-step seismic checks.")
    parser.add_argument("--offline", metavar="PATH",
                        help="use tables exported from ETABS (.xlsx file or folder) instead of live ETABS")
    parser.add_argument("--batch", action="store_true",
                        help="no window: run all steps and write Excel, PDF and raw tables")
    parser.add_argument("--out", metavar="FOLDER", default=None,
                        help=f"folder for the --batch reports (default: {settings.OUTPUT_FOLDER})")
    return parser.parse_args(arguments)


def main(arguments=None):
    options = read_command_line(arguments)
    offline_path = _absolute_or_none(options.offline)
    out_folder = _absolute_or_none(options.out)
    start_new_log(offline_path or "live ETABS")

    if options.batch and offline_path is None:
        print("--batch needs --offline <file or folder>. Example:")
        print("    python main.py --offline tables.xlsx --batch")
        return 2
    if out_folder is None:
        out_folder = settings.OUTPUT_FOLDER

    if options.batch:
        return run_batch(offline_path, out_folder)
    return run_window(offline_path)


def _absolute_or_none(path):
    """Turn a path typed by the user into a full path."""
    if path is None:
        return None
    return os.path.abspath(path)


# ============================================================================= opening the model
def open_model(offline_path):
    """OfflineModel if a path was given, otherwise attach to the running ETABS."""
    if offline_path is not None:
        from offline_model import OfflineModel
        return OfflineModel(offline_path)
    from etabs_connect import EtabsModel
    return EtabsModel()


# ============================================================================= with a window
def run_window(offline_path):
    import window                            # imported here: tkinter is only needed for the window
    try:
        model = open_model(offline_path)
    except Exception as error:
        log(f"Could not open the model: {error}", show=True)
        window.show_error_dialog(
            "Could not open the model",
            f"{error}\n\nOpen ETABS with your analysed model (or check the --offline path), "
            f"then start the program again.")
        return 1

    try:
        session = wizard_runner.new_session(model, wizard_runner.default_user_inputs())
        wizard_window = window.WizardWindow(session)
        wizard_window.run()
    finally:
        model.close()                        # always give ETABS its own units back
    return 0


# ============================================================================= without a window
def run_batch(offline_path, out_folder):
    try:
        model = open_model(offline_path)
    except Exception as error:
        log(f"Could not open the model: {error}", show=True)
        return 1

    try:
        session = wizard_runner.new_session(model, wizard_runner.default_user_inputs())
        wizard_runner.run_all_until_block(session)
        print_summary(session)
        write_all_reports(session, out_folder)
    finally:
        model.close()
    return 0


def print_summary(session):
    results = wizard_runner.results_that_ran(session)
    print()
    print("=" * 100)
    print(f"Model: {session['model'].name}")
    print(f"Overall status: {wizard_runner.overall_status(results)}")
    print("-" * 100)
    print(wizard_runner.status_summary_text(session))
    print("=" * 100)


def write_all_reports(session, out_folder):
    """Excel + PDF + raw tables. Returns the three file paths."""
    from export_excel import export_results_excel
    from export_pdf import export_results_pdf
    from export_raw_tables import export_raw_tables

    model = session["model"]
    results = session["results"]
    stem = os.path.join(out_folder, wizard_runner.report_file_stem(model.name))
    user_inputs = session["shared"]["user_inputs"]
    excel_path = export_results_excel(results, model.name, stem + "_seismic_checks.xlsx", user_inputs)
    pdf_path = export_results_pdf(results, model.name, stem + "_seismic_checks.pdf", user_inputs)
    raw_path = stem + "_etabs_tables_used.xlsx"
    export_raw_tables(model, results, raw_path)
    return excel_path, pdf_path, raw_path


if __name__ == "__main__":
    sys.exit(main())
