"""
wizard_runner.py - runs the steps in order. This is the "brain" of the window, without any buttons.

Used by: window.py (every button calls a function here), main.py --batch, tests/test_exports.py.
ETABS tables read: none itself (the steps read them).
`shared` keys: creates "user_inputs"; everything else is written by the steps (see step_list.py).

NEEDS and WRITES (each step file declares them, see step_list.py)
    NEEDS  = ["seismic_stories", "hn_m"]     shared keys the step reads (written by earlier steps)
    WRITES = ["seismic_weight_W_kN"]         shared keys the step puts in shared
    Before a step runs, run_step():
        1. checks every NEEDS key is in shared. If one is missing: BLOCK "Run step N first ...".
        2. removes every WRITES key from shared, so an old value can never be used by mistake.
        3. runs the step.
    A step without NEEDS / WRITES is treated as NEEDS = [] and WRITES = [].

Why a separate file: you can run and test the whole wizard without opening a window.

    session = new_session(model, default_user_inputs())
    result  = run_step(session, 0)          # run step 0 (Preflight)
    if can_go_to(session, 1):
        run_step(session, 1)

A "session" is a plain dict:
    session["model"]    EtabsModel or OfflineModel
    session["shared"]   the dict all steps share (see step_list.py)
    session["results"]  one StepResult per step, None = not run yet
    session["steps"]    the list of step modules (normally step_list.STEPS)
"""

import datetime
import os
import traceback

import settings
from etabs_tables import TableMissing
from log_file import log
from step_result import StepResult, worst_status


# ============================================================================= starting a session
def default_user_inputs():
    """The values the Inputs dialog starts with (a copy, so the defaults in settings stay as they are)."""
    user_inputs = dict(settings.DEFAULT_USER_INPUTS)
    if "ground_floor_area_m2" not in user_inputs:
        user_inputs["ground_floor_area_m2"] = None      # optional, used by the redundancy step
    return user_inputs


def _default_steps():
    """step_list is imported only when needed, so tests can pass their own fake steps."""
    import step_list
    return step_list.STEPS


def new_session(model, user_inputs, steps=None):
    """Start a fresh session. `steps` is only given by tests; normally it is step_list.STEPS."""
    if steps is None:
        steps = _default_steps()
    session = {
        "model": model,
        "shared": {"user_inputs": user_inputs},
        "results": [None] * len(steps),
        "steps": steps,
    }
    log(f"New session for model '{getattr(model, 'name', 'model')}' with {len(steps)} steps")
    return session


# ============================================================================= running steps
def step_title(session, index):
    """The TITLE of step number `index`, e.g. "2 - Modal Results"."""
    return session["steps"][index].TITLE


def _block_result(title, message):
    """A StepResult that only says BLOCK and why."""
    result = StepResult(title)
    result.add_message("BLOCK", message)
    return result


def step_needs(step):
    """The step's NEEDS list (shared keys it reads). [] if the step file has none."""
    return list(getattr(step, "NEEDS", []))


def step_writes(step):
    """The step's WRITES list (shared keys it writes). [] if the step file has none."""
    return list(getattr(step, "WRITES", []))


def _step_that_writes(session, key):
    """Index of the first step whose WRITES has `key`, or None if no step declares it."""
    for index, step in enumerate(session["steps"]):
        if key in step_writes(step):
            return index
    return None


def _missing_needs_message(session, index):
    """None if every NEEDS key of step `index` is in shared, else a friendly BLOCK message."""
    shared = session["shared"]
    missing = []
    for key in step_needs(session["steps"][index]):
        if key not in shared:
            missing.append(key)
    if not missing:
        return None
    writer_index = _step_that_writes(session, missing[0])
    if writer_index is None:
        return (f"Step {index} needs values that are not there yet: {', '.join(missing)}. "
                "Run the earlier steps first (Re-check from step 0).")
    return (f"Run step {writer_index} first: missing {', '.join(missing)}. "
            f"Go back to step {writer_index}, fix what it reports, then press Re-check.")


def _forget_values_written_by(session, index):
    """Remove the WRITES keys of step `index` from shared (old values must not be reused)."""
    shared = session["shared"]
    for key in step_writes(session["steps"][index]):
        if key in shared:
            del shared[key]


def _run_one_step_safely(session, index):
    """Call step.run(). Any error becomes a BLOCK result instead of crashing the program."""
    step = session["steps"][index]
    try:
        return step.run(session["model"], session["shared"])
    except TableMissing as error:
        log(f"Step {index}: table missing: {error}")
        return _block_result(step.TITLE, str(error))
    except Exception as error:
        log(f"Step {index} crashed: {error}", show=True)
        log(traceback.format_exc(), show=True)
        message = (f"Unexpected error in step {index}: {error}. "
                   f"See {settings.LOG_FILE}")
        return _block_result(step.TITLE, message)


def run_step(session, index):
    """
    Run one step and store its result.
        1. NEEDS check: if an earlier step's value is missing -> BLOCK, the step does not run.
        2. The step's own WRITES keys are removed from shared, then the step runs.
    The results (and shared values) of all LATER steps are cleared, because they were based on
    the old values.
    """
    title = step_title(session, index)
    log(f"--- Running step {index}: {title}", show=True)
    missing_message = _missing_needs_message(session, index)
    if missing_message is not None:
        result = _block_result(title, missing_message)
    else:
        _forget_values_written_by(session, index)
        result = _run_one_step_safely(session, index)
    if result is None:
        result = _block_result(title, f"Step {index} returned nothing. Its run() must end with 'return result'.")
    session["results"][index] = result
    _clear_results_after(session, index)
    log(f"Step {index} finished: {result.status}", show=True)
    return result


def _clear_results_after(session, index):
    """Forget the results AND the shared values of the steps after `index`."""
    for later_index in range(index + 1, len(session["results"])):
        session["results"][later_index] = None
        _forget_values_written_by(session, later_index)


def can_go_to(session, index):
    """True if every step before `index` has been run and none of them is BLOCK."""
    for earlier_index in range(index):
        result = session["results"][earlier_index]
        if result is None:
            return False
        if result.status == "BLOCK":
            return False
    return True


def run_all_until_block(session, start_index=0):
    """
    Run the steps from `start_index` to the end, stopping after the first BLOCK.
    Returns the index of the last step that was run (or -1 if none could run).
    """
    last_run = -1
    for index in range(start_index, len(session["steps"])):
        if not can_go_to(session, index):
            break
        result = run_step(session, index)
        last_run = index
        if result.status == "BLOCK":
            break
    return last_run


def recheck_from(session, index):
    """
    Use this after you changed the model in ETABS and re-ran the analysis.
    Clears the results from `index` on, then runs those steps again until a BLOCK.
    """
    log(f"=== Re-check from step {index}", show=True)
    for later_index in range(index, len(session["results"])):
        session["results"][later_index] = None
        _forget_values_written_by(session, later_index)
    if index == 0:
        user_inputs = session["shared"]["user_inputs"]
        session["shared"] = {"user_inputs": user_inputs}       # start completely clean
    return run_all_until_block(session, index)


# ============================================================================= summary helpers
def results_that_ran(session):
    """List of the StepResults that exist (steps not run yet are left out)."""
    finished = []
    for result in session["results"]:
        if result is not None:
            finished.append(result)
    return finished


def overall_status(results):
    """The worst status of all results, e.g. "WARN". "NOT RUN" if the list is empty."""
    if not results:
        return "NOT RUN"
    status = "PASS"
    for result in results:
        status = worst_status(status, result.status)
    return status


def key_message(result):
    """The most important sentence of a result: the first message with the worst status."""
    for message in result.messages:
        if message["status"] == result.status:
            return message["text"]
    for line in result.lines:
        if line["status"] == result.status and result.status != "PASS":
            return f"{line['label']}: {format_value(line['value'])} {line['unit']}".strip()
    if result.messages:
        return result.messages[0]["text"]
    return ""


def status_summary_text(session, message_length=110):
    """A readable text table of every step and its status (used by main.py --batch)."""
    title_width = 0
    for step in session["steps"]:
        title_width = max(title_width, len(step.TITLE))
    text_lines = []
    for index, step in enumerate(session["steps"]):
        result = session["results"][index]
        if result is None:
            text_lines.append(f"  {STATUS_ICONS['NOT RUN']}  {step.TITLE:<{title_width}}  not run")
            continue
        icon = STATUS_ICONS.get(result.status, "?")
        message = key_message(result)
        if len(message) > message_length:
            message = message[:message_length - 3] + "..."
        text_lines.append(f"  {icon}  {step.TITLE:<{title_width}}  {result.status:<6} {message}")
    return "\n".join(text_lines)


# ============================================================================= showing numbers
STATUS_ICONS = {
    "PASS": "✓",
    "NOTE": "i",
    "WARN": "!",
    "FAIL": "✗",
    "BLOCK": "■",
    "NOT RUN": "·",
}


def format_value(value):
    """
    Turn a value into nice text for the window and the PDF.
        2345678.4  -> "2,345,678"     (big numbers: thousands separators, no decimals)
        187.4567   -> "187.5"
        9.80665    -> "9.807"
        1.0        -> "1.000"
        0.04876    -> "0.04876"       (small numbers: about 4 significant digits)
        True       -> "Yes"
    """
    if value is None:
        return ""
    if isinstance(value, bool):
        return "Yes" if value else "No"
    if isinstance(value, int):
        return f"{value:,}"
    if isinstance(value, float):
        return _format_float(value)
    return str(value)


def _format_float(number):
    """Pick the number of decimals from the size of the number."""
    size = abs(number)
    if size == 0:
        return "0"
    if size >= 1000:
        return f"{number:,.0f}"
    if size >= 100:
        return f"{number:,.1f}"
    if size >= 1:
        return f"{number:.3f}"          # keep the zeros: 1.000 shows it is not rounded away
    return f"{number:.4g}"


def report_file_stem(model_name):
    """
    A safe start for report file names:
        'C:/Jobs/My Model.EDB' -> 'My_Model_EDB_20261221_1530'
    """
    safe_name = ""
    for character in os.path.basename(model_name):
        if character.isalnum() or character in "-_":
            safe_name += character
        else:
            safe_name += "_"
    while "__" in safe_name:
        safe_name = safe_name.replace("__", "_")
    time_stamp = datetime.datetime.now().strftime("%Y%m%d_%H%M")
    return f"{safe_name.strip('_')[:60]}_{time_stamp}"
