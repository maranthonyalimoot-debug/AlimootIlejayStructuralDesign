"""
conftest.py - pytest reads this file first, before any test.

1. It puts the project folder (the folder above tests/) on sys.path, so the tests can
   simply write `import nscp2015` like the program itself does.
2. The fixture below sends the log to a temporary folder during every test, so running the
   tests never writes into your real log/wizard_log.txt.
"""

import os
import sys

import pytest

PROJECT_FOLDER = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
TESTS_FOLDER = os.path.dirname(os.path.abspath(__file__))
for folder in (PROJECT_FOLDER, TESTS_FOLDER):
    if folder not in sys.path:
        sys.path.insert(0, folder)

import settings  # noqa: E402  (must come after the sys.path lines above)


@pytest.fixture(autouse=True)
def log_into_temporary_folder(tmp_path, monkeypatch):
    """Every test writes its log into its own temporary folder."""
    monkeypatch.setattr(settings, "LOG_FILE", str(tmp_path / "log" / "wizard_log.txt"))
