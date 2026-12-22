"""
test_log_file.py - tests for log_file.py. conftest.py sends the log to a temporary folder.

Run:  python3 -m pytest -q tests
"""

import os

import settings
from log_file import log, previous_log_path, start_new_log


def read_log():
    with open(settings.LOG_FILE, encoding="utf-8") as log_file:
        return log_file.read()


def test_log_goes_to_file_only_by_default(capsys):
    log("quiet line")
    log("loud line", show=True)
    printed = capsys.readouterr().out
    assert "quiet line" not in printed
    assert "loud line" in printed
    text = read_log()
    assert "quiet line" in text and "loud line" in text


def test_start_new_log_keeps_the_previous_one():
    log("first run")
    start_new_log("my_model.xlsx")
    assert os.path.exists(previous_log_path())
    with open(previous_log_path(), encoding="utf-8") as old_log:
        assert "first run" in old_log.read()
    text = read_log()
    assert "first run" not in text
    assert "Model: my_model.xlsx" in text
    assert "Python" in text


def test_log_is_in_the_temporary_folder_during_tests(tmp_path):
    assert settings.LOG_FILE.startswith(str(tmp_path))
