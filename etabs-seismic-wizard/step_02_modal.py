"""
step_02_modal.py - STEP 2: modal results.

Used by: step_list.py.

What it does
    1. Sum of mass participation in X and in Y must be at least 90 %
       (NSCP 208.6.5.2 (verify) / UBC 1631.5.2). Below 90 % = BLOCK: add modes in ETABS.
    2. Fundamental period in each direction = period of the mode with the largest UX (or UY).
       This is the Method B period (NSCP 208.5.2.2 (verify) / UBC 1630.2.2 Method B).
    3. WARN if mode 1 is mainly torsional (RZ larger than UX and UY).

ETABS tables read
    "Modal Participating Mass Ratios"

`shared` keys read     none
`shared` keys written  period_T_x, period_T_y, modal_sum_ux, modal_sum_uy
"""

import settings
from etabs_tables import find_name, read_table, rows_where, to_number, to_text
from log_file import log
from step_result import StepResult

TITLE = "2 - Modal Results"
NEEDS = []
WRITES = ["period_T_x", "period_T_y", "modal_sum_ux", "modal_sum_uy"]

MODAL_TABLE = "Modal Participating Mass Ratios"
MODES_TO_SHOW = 12


def run(model, shared):
    """Check the modal mass participation and find the periods. Returns a StepResult."""
    result = StepResult(TITLE)
    rows = read_table(model, MODAL_TABLE, result)
    modes = _rows_of_modal_case(rows, result)
    if not modes:
        return result
    if not _check_mass_participation(modes, shared, result):
        return result
    _find_periods(modes, shared, result)
    _check_first_mode(modes, result)
    _add_mode_table(modes, result)
    return result


# ----------------------------------------------------------------------------- reading
def _mode_number(row):
    """Mode number of a row (0 if blank, so such a row sorts first)."""
    return to_number(row.get("Mode"), default=0.0)


def _case_names(rows):
    """The different modal case names in the table."""
    case_names = []
    for row in rows:
        name = to_text(row.get("Case"))
        if name and find_name(case_names, name) is None:
            case_names.append(name)
    return case_names


def _rows_of_modal_case(rows, result):
    """Rows of the modal case named in settings.MODAL_CASE (or the only modal case), sorted by mode."""
    modes = rows_where(rows, "Case", settings.MODAL_CASE)       # not case sensitive
    if not modes:
        case_names = _case_names(rows)
        if len(case_names) != 1:
            result.add_message("BLOCK", f"Modal case '{settings.MODAL_CASE}' was not found (cases in the "
                                        f"table: {', '.join(case_names) or 'none'}). Set MODAL_CASE in "
                                        "settings.py, then Re-check.")
            return []
        modes = rows_where(rows, "Case", case_names[0])
        result.add_message("NOTE", f"Modal case '{settings.MODAL_CASE}' was not found; the only modal case "
                                   f"'{case_names[0]}' was used.")
    modes.sort(key=_mode_number)
    return modes


# ----------------------------------------------------------------------------- checks
def _check_mass_participation(modes, shared, result):
    """Sum UX and Sum UY of the LAST mode must be >= 0.90. Returns False if they cannot be read."""
    last_mode = modes[-1]
    modal_sum_ux = to_number(last_mode.get("SumUX"))
    modal_sum_uy = to_number(last_mode.get("SumUY"))
    if modal_sum_ux is None or modal_sum_uy is None:
        result.add_message("BLOCK", f"Mode {int(_mode_number(last_mode))}: 'SumUX' or 'SumUY' in "
                                    f"'{MODAL_TABLE}' is blank or not a number. Re-run the analysis, "
                                    "then Re-check.")
        return False
    shared["modal_sum_ux"] = modal_sum_ux
    shared["modal_sum_uy"] = modal_sum_uy

    limit_text = f">= {settings.MODAL_MASS_MINIMUM:.2f}"
    status_x = "PASS" if modal_sum_ux >= settings.MODAL_MASS_MINIMUM else "BLOCK"
    status_y = "PASS" if modal_sum_uy >= settings.MODAL_MASS_MINIMUM else "BLOCK"
    result.add_line("Number of modes", len(modes))
    result.add_line("Sum of mass participation UX", round(modal_sum_ux, 4), "", limit_text, status_x)
    result.add_line("Sum of mass participation UY", round(modal_sum_uy, 4), "", limit_text, status_y)
    if status_x == "BLOCK" or status_y == "BLOCK":
        result.add_message("BLOCK", "Mass participation is below 90% (NSCP 208.6.5.2 (verify)). Add modes "
                                    "to the modal case in ETABS (or use Ritz vectors), run, then Re-check.")
    log(f"Modal sums: UX = {modal_sum_ux}, UY = {modal_sum_uy}")
    return True


def _mode_with_largest(modes, column):
    """The mode row with the largest value in `column` (e.g. "UX"). Blank cells count as 0."""
    best_row = modes[0]
    for row in modes:
        if to_number(row.get(column), 0.0) > to_number(best_row.get(column), 0.0):
            best_row = row
    return best_row


def _find_periods(modes, shared, result):
    """Fundamental period per direction = period of the mode with the largest participation."""
    for direction in ("x", "y"):
        column = "U" + direction.upper()
        mode_row = _mode_with_largest(modes, column)
        period_T = to_number(mode_row.get("Period"))
        mode_number = int(_mode_number(mode_row))
        if period_T is None:
            result.add_message("BLOCK", f"Mode {mode_number}: 'Period' in '{MODAL_TABLE}' is blank or not a "
                                        "number. Re-run the analysis, then Re-check.")
            continue
        shared["period_T_" + direction] = period_T
        result.add_line(f"Period T in {direction.upper()} (mode {mode_number}, {column} = "
                        f"{to_number(mode_row.get(column), 0.0):.3f})", round(period_T, 3), "s")
        log(f"Period T_{direction} = {period_T} s (mode {mode_number})")


def _main_direction(row):
    """'X', 'Y' or 'Torsion (RZ)': which of UX, UY, RZ is largest for this mode."""
    ux = to_number(row.get("UX"), 0.0)
    uy = to_number(row.get("UY"), 0.0)
    rz = to_number(row.get("RZ"), 0.0)
    if rz > ux and rz > uy:
        return "Torsion (RZ)"
    if ux >= uy:
        return "X"
    return "Y"


def _check_first_mode(modes, result):
    """WARN if mode 1 is torsional. NOTE which of modes 2 and 3 are torsional."""
    if _main_direction(modes[0]) == "Torsion (RZ)":
        result.add_message("WARN", "Mode 1 is mainly torsional (RZ is larger than UX and UY). This "
                                   "usually means the lateral system is torsionally flexible. Review the "
                                   "layout of walls/frames.")
    for row in modes[1:3]:
        if _main_direction(row) == "Torsion (RZ)":
            result.add_message("NOTE", f"Mode {int(_mode_number(row))} is mainly torsional.")


def _add_mode_table(modes, result):
    """The first MODES_TO_SHOW modes, as ETABS gives them."""
    table_rows = []
    for row in modes[:MODES_TO_SHOW]:
        table_rows.append([
            int(_mode_number(row)),
            to_number(row.get("Period")),
            to_number(row.get("UX")),
            to_number(row.get("UY")),
            to_number(row.get("RZ")),
            to_number(row.get("SumUX")),
            to_number(row.get("SumUY")),
            _main_direction(row),
        ])
    result.add_table(f"First {len(table_rows)} modes",
                     ["Mode", "Period (s)", "UX", "UY", "RZ", "Sum UX", "Sum UY", "Main direction"],
                     table_rows)
