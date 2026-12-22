"""
log_file.py - write what the program does to log/wizard_log.txt.

Used by: every file. Call log("some text") to add a line with the time in front.
ETABS tables read: none.  `shared` keys: none.

    log("Read table 'Story Drifts': 120 rows")              -> log file only (normal case)
    log("Running step 3 - Seismic Parameters", show=True)   -> log file AND the terminal

Only a few important lines are shown in the terminal (show=True): "Running step N",
"Step N finished: STATUS", crash text, model-open errors and "report written".
Everything else only goes to the file, so the terminal stays quiet.
When a number looks wrong, open the log to see which table it came from.

At the start of the program main.py calls start_new_log(model_name): the old log is renamed to
wizard_log_previous.txt (so you still have the last run) and a new log starts with a header.
"""

import datetime
import os
import platform

import settings


def log(text, show=False):
    """Add one line to the log file. show=True also prints it in the terminal."""
    time_now = datetime.datetime.now().strftime("%H:%M:%S")
    line = f"{time_now}  {text}"
    if show:
        print(line)
    _append_to_file(line)


def _append_to_file(line):
    """Write one line at the end of the log file. Never stops the program if it fails."""
    try:
        os.makedirs(os.path.dirname(settings.LOG_FILE), exist_ok=True)
        with open(settings.LOG_FILE, "a", encoding="utf-8") as log_file:
            log_file.write(line + "\n")
    except OSError:
        pass          # never stop the program just because the log could not be written


def previous_log_path():
    """Where the log of the last run is kept: log/wizard_log_previous.txt."""
    folder = os.path.dirname(settings.LOG_FILE)
    return os.path.join(folder, "wizard_log_previous.txt")


def start_new_log(model_name):
    """
    Keep the old log as wizard_log_previous.txt and start a new log with a header:
    date and time, Python version and the model name.
    """
    try:
        os.makedirs(os.path.dirname(settings.LOG_FILE), exist_ok=True)
        if os.path.exists(settings.LOG_FILE):
            os.replace(settings.LOG_FILE, previous_log_path())     # replaces an older "previous"
    except OSError:
        pass
    date_now = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    _append_to_file("=" * 80)
    _append_to_file(f"ETABS Seismic Wizard log, started {date_now}")
    _append_to_file(f"Python {platform.python_version()}")
    _append_to_file(f"Model: {model_name}")
    _append_to_file("=" * 80)
