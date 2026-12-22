"""
test_exports.py - tests for the wizard runner and the Excel / PDF / raw-table exports.

Run:  python -m pytest -q tests

These tests use FAKE steps and MADE-UP numbers, so they need neither ETABS nor a real model.
The window (window.py) is not tested here: tkinter may not be installed where tests run.
"""

import types

import openpyxl

import wizard_runner
from etabs_tables import TableMissing
from export_excel import export_results_excel, safe_sheet_name
from export_pdf import export_results_pdf
from export_raw_tables import export_raw_tables
from offline_model import OfflineModel
from step_result import StepResult
from fake_model import FakeModel


# ============================================================================= fake steps
def make_fake_step(title, status):
    """A pretend step module: it has TITLE and run(model, shared), like a real step file."""
    def run(model, shared):
        result = StepResult(title)
        result.add_line("Base shear V", 1234.5678, "kN", ">= 1000", "PASS")
        result.add_message(status, f"Made-up message with status {status}.")
        shared[title] = "ran"                        # lets the tests see which steps ran
        return result
    return types.SimpleNamespace(TITLE=title, run=run)


def make_crashing_step(title):
    def run(model, shared):
        raise ZeroDivisionError("division by zero")
    return types.SimpleNamespace(TITLE=title, run=run)


def make_missing_table_step(title):
    def run(model, shared):
        raise TableMissing("ETABS table 'Story Drifts' was not found.")
    return types.SimpleNamespace(TITLE=title, run=run)


def story_drift_model():
    """Just enough of a model for the runner and the raw-table export."""
    return FakeModel({"Story Drifts": [{"Story": "L2", "Output Case": "EX", "Drift": 0.0012},
                                       {"Story": "L1", "Output Case": "EX", "Drift": 0.0009}]})


def start_session(steps):
    return wizard_runner.new_session(story_drift_model(), wizard_runner.default_user_inputs(), steps=steps)


# ============================================================================= wizard_runner
def test_run_all_stops_at_first_block():
    steps = [make_fake_step("0 - A", "PASS"), make_fake_step("1 - B", "BLOCK"),
             make_fake_step("2 - C", "PASS")]
    session = start_session(steps)
    last_run = wizard_runner.run_all_until_block(session)
    assert last_run == 1
    assert session["results"][1].status == "BLOCK"
    assert session["results"][2] is None                 # never reached
    assert wizard_runner.can_go_to(session, 1) is True
    assert wizard_runner.can_go_to(session, 2) is False  # step 1 blocks it


def test_fail_and_warn_do_not_stop_the_wizard():
    steps = [make_fake_step("0 - A", "FAIL"), make_fake_step("1 - B", "WARN"),
             make_fake_step("2 - C", "NOTE")]
    session = start_session(steps)
    assert wizard_runner.run_all_until_block(session) == 2
    assert wizard_runner.overall_status(session["results"]) == "FAIL"


def test_unexpected_error_becomes_block():
    session = start_session([make_crashing_step("0 - Crash")])
    result = wizard_runner.run_step(session, 0)
    assert result.status == "BLOCK"
    assert "Unexpected error in step 0" in result.messages[0]["text"]
    assert "division by zero" in result.messages[0]["text"]


def test_missing_table_becomes_block_with_its_message():
    session = start_session([make_missing_table_step("0 - Drift")])
    result = wizard_runner.run_step(session, 0)
    assert result.status == "BLOCK"
    assert "Story Drifts" in result.messages[0]["text"]


def test_recheck_clears_later_results_and_runs_again():
    steps = [make_fake_step("0 - A", "PASS"), make_fake_step("1 - B", "PASS"),
             make_fake_step("2 - C", "PASS")]
    session = start_session(steps)
    wizard_runner.run_all_until_block(session)
    old_result_2 = session["results"][2]

    wizard_runner.run_step(session, 1)                    # re-running step 1 ...
    assert session["results"][2] is None                  # ... forgets step 2

    wizard_runner.recheck_from(session, 1)
    assert session["results"][2] is not None
    assert session["results"][2] is not old_result_2      # a fresh result
    assert session["results"][0] is not None              # earlier steps are kept


def test_can_go_to_needs_earlier_steps_run():
    session = start_session([make_fake_step("0 - A", "PASS"), make_fake_step("1 - B", "PASS")])
    assert wizard_runner.can_go_to(session, 0) is True
    assert wizard_runner.can_go_to(session, 1) is False


# ============================================================================= NEEDS / WRITES
def make_writing_step(title, needs, writes, value):
    """A pretend step with NEEDS / WRITES. It writes `value` into each of its WRITES keys."""
    def run(model, shared):
        result = StepResult(title)
        for key in writes:
            shared[key] = value
        return result
    return types.SimpleNamespace(TITLE=title, NEEDS=needs, WRITES=writes, run=run)


def test_missing_needs_blocks_and_names_the_step():
    steps = [make_writing_step("0 - A", [], ["hn_m"], 9.0),
             make_writing_step("1 - B", ["hn_m"], ["W"], 100.0)]
    session = start_session(steps)
    result = wizard_runner.run_step(session, 1)          # step 0 was never run
    assert result.status == "BLOCK"
    assert "Run step 0 first" in result.messages[0]["text"]
    assert "hn_m" in result.messages[0]["text"]
    assert "W" not in session["shared"]                  # the step did not run


def test_writes_are_removed_before_the_step_runs():
    def run(model, shared):
        result = StepResult("0 - A")
        result.add_message("NOTE", f"old value there: {'rho' in shared}")
        return result
    step = types.SimpleNamespace(TITLE="0 - A", NEEDS=[], WRITES=["rho"], run=run)
    session = start_session([step])
    session["shared"]["rho"] = 1.3                       # stale value from an earlier run
    result = wizard_runner.run_step(session, 0)
    assert result.messages[0]["text"] == "old value there: False"


def test_rerunning_a_step_forgets_later_steps_values():
    steps = [make_writing_step("0 - A", [], ["hn_m"], 9.0),
             make_writing_step("1 - B", ["hn_m"], ["W"], 100.0)]
    session = start_session(steps)
    wizard_runner.run_all_until_block(session)
    assert session["shared"]["W"] == 100.0
    wizard_runner.run_step(session, 0)
    assert "W" not in session["shared"]                  # step 1 must run again


def test_steps_without_needs_or_writes_still_run():
    session = start_session([make_fake_step("0 - A", "PASS")])
    assert wizard_runner.step_needs(session["steps"][0]) == []
    assert wizard_runner.step_writes(session["steps"][0]) == []
    assert wizard_runner.run_step(session, 0).status == "PASS"


def test_format_value_examples():
    assert wizard_runner.format_value(2345678.4) == "2,345,678"
    assert wizard_runner.format_value(187.4567) == "187.5"
    assert wizard_runner.format_value(9.80665) == "9.807"
    assert wizard_runner.format_value(1.0) == "1.000"
    assert wizard_runner.format_value(0.048765) == "0.04877"
    assert wizard_runner.format_value(12000) == "12,000"
    assert wizard_runner.format_value(True) == "Yes"
    assert wizard_runner.format_value(None) == ""


# ============================================================================= exports
def make_results():
    """Made-up results, one of each status, with a wide detail table."""
    results = []
    for status in ["PASS", "NOTE", "WARN", "FAIL", "BLOCK"]:
        result = StepResult(f"Step {status} - check [x/y]?")       # illegal sheet characters on purpose
        result.add_line("Period T", 0.8123, "s", "<= 1.3·Ta", status)
        result.add_message(status, f"Message: δmax/δavg ≤ 1.2 ({status})")
        headers = []
        row = []
        for number in range(15):
            headers.append(f"Column {number}")
            row.append(number * 1.5)
        result.add_table("Wide table", headers, [row, row])
        result.used_table("Story Drifts")
        results.append(result)
    results.append(None)                                  # a step that has not run
    return results


def test_excel_export_has_summary_with_statuses(tmp_path):
    path = tmp_path / "checks.xlsx"
    export_results_excel(make_results(), "Fake model", str(path))
    assert path.exists()
    workbook = openpyxl.load_workbook(path)
    assert workbook.sheetnames[0] == "Summary"
    assert len(workbook.sheetnames) == 6                  # Summary + 5 steps
    summary_text = []
    for row in workbook["Summary"].iter_rows(values_only=True):
        for value in row:
            summary_text.append(str(value))
    for status in ["PASS", "NOTE", "WARN", "FAIL", "BLOCK"]:
        assert status in summary_text
    for sheet_name in workbook.sheetnames:
        assert len(sheet_name) <= 31
        assert "[" not in sheet_name and "?" not in sheet_name and "/" not in sheet_name


def test_safe_sheet_name_is_short_and_unique():
    used = []
    first = safe_sheet_name("Load Pattern Definitions - Auto Seismic - UBC 97", used)
    used.append(first)
    second = safe_sheet_name("Load Pattern Definitions - Auto Seismic - UBC 97", used)
    assert len(first) <= 31 and len(second) <= 31
    assert first != second


def test_excel_export_has_inputs_block(tmp_path):
    path = tmp_path / "checks.xlsx"
    user_inputs = {"wall_cracking_stress_kPa": 3000.0, "seismic_zone": 4}
    export_results_excel(make_results(), "Fake model", str(path), user_inputs)
    values = []
    for row in openpyxl.load_workbook(path)["Summary"].iter_rows(values_only=True):
        values.append(row[:2])
    assert ("Inputs", None) in values
    assert ("wall_cracking_stress_kPa", 3000.0) in values
    assert ("seismic_zone", 4) in values


def test_pdf_export_with_inputs_writes_a_pdf(tmp_path):
    path = tmp_path / "checks.pdf"
    export_results_pdf(make_results(), "Fake model", str(path), {"seismic_zone": 4})
    assert path.read_bytes()[:4] == b"%PDF"


def test_pdf_export_writes_a_pdf(tmp_path):
    path = tmp_path / "checks.pdf"
    export_results_pdf(make_results(), "Fake model", str(path))
    assert path.exists()
    assert path.read_bytes()[:4] == b"%PDF"


def test_raw_tables_can_be_read_back_offline(tmp_path):
    path = tmp_path / "tables.xlsx"
    names = export_raw_tables(story_drift_model(), make_results(), str(path))
    assert names == ["Story Drifts"]
    offline = OfflineModel(str(path))                     # the file must work with --offline
    rows = offline.read_raw("Story Drifts")
    assert len(rows) == 2
    assert rows[0]["Story"] == "L2"
    assert rows[1]["Drift"] == 0.0009
