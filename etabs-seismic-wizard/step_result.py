"""
step_result.py - the box every step puts its answer in.

Every step's run() function returns one StepResult. The window shows it, and the Excel/PDF
exports print it. A step never draws on the screen or writes files itself.

Status words, from best to worst:
    PASS   check is satisfied
    NOTE   information for the engineer (engineering judgment, nothing wrong)
    WARN   something to look at, you can continue
    FAIL   code check not met (shown red in the report), you can continue
    BLOCK  you must fix the model in ETABS and press Re-check before going on
"""

STATUS_ORDER = ["PASS", "NOTE", "WARN", "FAIL", "BLOCK"]


def worst_status(status_a, status_b):
    """Return whichever of the two statuses is worse. Example: worst_status("PASS", "WARN") -> "WARN"."""
    if STATUS_ORDER.index(status_a) >= STATUS_ORDER.index(status_b):
        return status_a
    return status_b


class StepResult:
    """Everything one step found. Fill it with the add_... methods."""

    def __init__(self, title):
        self.title = title            # e.g. "2 - Modal Results"
        self.status = "PASS"          # becomes worse automatically when you add a worse line/message
        self.lines = []               # key results: dicts with label, value, unit, limit, status
        self.messages = []            # dicts with status and text
        self.tables = []              # detail tables: dicts with title, headers, rows
        self.tables_used = []         # ETABS table names this step read (for "export raw tables")

    def add_line(self, label, value, unit="", limit="", status="PASS"):
        """One result line, e.g. add_line("Sum UX", 0.981, "", ">= 0.90", "PASS")."""
        self.lines.append({
            "label": label,
            "value": value,
            "unit": unit,
            "limit": limit,
            "status": status,
        })
        self.status = worst_status(self.status, status)

    def add_message(self, status, text):
        """A sentence for the engineer, e.g. add_message("WARN", "Mode 1 is torsional.")."""
        self.messages.append({"status": status, "text": text})
        self.status = worst_status(self.status, status)

    def add_table(self, title, headers, rows):
        """A detail table. headers = list of column names, rows = list of lists (same length)."""
        self.tables.append({"title": title, "headers": headers, "rows": rows})

    def used_table(self, table_name):
        """Remember that this step read an ETABS table."""
        if table_name not in self.tables_used:
            self.tables_used.append(table_name)

    def can_continue(self):
        """False only for BLOCK. FAIL still lets you go on (it is shown red in the report)."""
        return self.status != "BLOCK"

    def __repr__(self):
        return f"<StepResult {self.title!r} {self.status}, {len(self.lines)} lines>"
