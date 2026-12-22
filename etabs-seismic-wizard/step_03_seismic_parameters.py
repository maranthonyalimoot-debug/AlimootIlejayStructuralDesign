"""
step_03_seismic_parameters.py - STEP 3: seismic parameters of the auto-seismic patterns.

Used by: step_list.py.

What it does
    1. Reads Z, soil type, Na, Nv, Ca, Cv, I, R, Ct, eccentricity, near-source type and distance,
       period type and story range from the design X "(1/3)" row (that row holds the real Na and
       Nv; the parent row only has placeholders). A blank number = BLOCK naming the column.
    2. Recomputes Na, Nv (NSCP Tables 208-4, 208-5) and Ca, Cv (Tables 208-7, 208-8) and compares
       them with ETABS. A difference of more than settings.SEISMIC_PARAMETER_MATCH_TOLERANCE = FAIL.
    3. Checks that the design Y pattern uses the same parameters as design X (WARN if not).
    4. If a response spectrum function table was exported, compares its Ca / Cv.
    5. If "Load Case Definitions - Response Spectrum" was exported: checks that the RS cases use
       scale factor g I / R and the CQC modal combination (NOTE / WARN only).
    6. Converts Ct to SI units if the user says it is in ft units.
    ETABS also has a "Seismic Zone factor" column; its meaning is unclear, so it is ignored.

ETABS tables read
    "Load Pattern Definitions - Auto Seismic - UBC 97" (already read in step 0, kept in shared),
    a "Functions - Response Spectrum ..." table (optional),
    "Load Case Definitions - Response Spectrum" (optional)

`shared` keys read     patterns, auto_seismic, rs_cases (optional), user_inputs
`shared` keys written  seismic_params
"""

import nscp2015
import settings
from etabs_tables import find_name, get_value, read_table, same_name, to_number, to_text
from log_file import log
from step_result import StepResult

TITLE = "3 - Seismic Parameters"
NEEDS = ["patterns", "auto_seismic"]
WRITES = ["seismic_params"]

AUTO_SEISMIC_TABLE = "Load Pattern Definitions - Auto Seismic - UBC 97"
RS_CASE_TABLE = "Load Case Definitions - Response Spectrum"

# Numbers that must be in the auto-seismic row: key in seismic_params -> ETABS column names
# (the first one that exists is used; ETABS versions spell some columns differently).
REQUIRED_NUMBERS = {"Z": ["Z"], "Na": ["Na"], "Nv": ["Nv"], "Ca": ["Ca"], "Cv": ["Cv"], "I": ["I"],
                    "R": ["R"], "Ct": ["Ct"], "eccentricity_ratio": ["Ecc Ratio", "Eccentricity Ratio"]}

# The values that must be the same in the X and Y patterns: label -> ETABS column.
PARAMETERS_TO_COMPARE = {
    "Z": "Z", "Soil type": "Soil Type", "Ca": "Ca", "Cv": "Cv", "Na": "Na", "Nv": "Nv",
    "I": "I", "R": "R", "Ct": "Ct", "Eccentricity ratio": "Ecc Ratio",
}


def run(model, shared):
    """Read and check the seismic parameters. Returns a StepResult."""
    result = StepResult(TITLE)
    user_inputs = shared["user_inputs"]
    design_x = shared["patterns"]["design_x"]
    design_y = shared["patterns"]["design_y"]
    row_x = _row_with_real_values(shared, design_x, result)
    row_y = _row_with_real_values(shared, design_y, result)

    params = _read_parameters(row_x, design_x, user_inputs, result)
    if params is None:
        return result
    shared["seismic_params"] = params
    _report_parameters(row_x, params, user_inputs, design_x, result)
    _check_zone_factor(params, result)
    _check_near_source_factors(params, result)
    _check_ca_cv(params, result)
    _compare_x_and_y(row_x, row_y, design_x, design_y, result)
    _compare_rs_function(model, params, result)
    _check_rs_case_definitions(model, shared, params, result)
    return result


# ----------------------------------------------------------------------------- reading
def _row_with_real_values(shared, pattern_name, result):
    """The "(1/3)" variant row (it holds the real Na, Nv). Falls back to the parent row."""
    group = shared["auto_seismic"][pattern_name]
    if group["variants"]:
        return group["variants"][0]
    result.add_message("WARN", f"Pattern '{pattern_name}' has no '(1/3)' row, so the parent row was used. "
                               "Its Na/Nv may be placeholders. Re-run the analysis, then Re-check.")
    return group["parent"]


def _read_required_numbers(row, pattern_name, result):
    """{key: number} for REQUIRED_NUMBERS. None (and a BLOCK) if any cell is blank or text."""
    numbers = {}
    missing_columns = []
    for key, columns in REQUIRED_NUMBERS.items():
        numbers[key] = to_number(get_value(row, *columns))      # *columns = try each name in the list
        if numbers[key] is None:
            missing_columns.append(columns[0])
    if missing_columns:
        result.add_message("BLOCK", f"Pattern '{pattern_name}' in '{AUTO_SEISMIC_TABLE}': "
                                    f"{', '.join(missing_columns)} blank or not a number. Fill them in the "
                                    "auto-seismic load pattern in ETABS, run, then Re-check.")
        return None
    return numbers


def _read_parameters(row, pattern_name, user_inputs, result):
    """The seismic_params dict (keys as listed in step_list.py), or None if numbers are missing."""
    numbers = _read_required_numbers(row, pattern_name, result)
    if numbers is None:
        return None
    if user_inputs.get("ct_is_in_ft_units", True):
        Ct_SI = nscp2015.ct_ft_to_si(numbers["Ct"])        # Ct_SI = Ct_ft / 0.3048^0.75
    else:
        Ct_SI = numbers["Ct"]
    params = {
        "Z": numbers["Z"], "soil_type": to_text(row.get("Soil Type")).upper(),
        "Na": numbers["Na"], "Nv": numbers["Nv"], "Ca": numbers["Ca"], "Cv": numbers["Cv"],
        "I": numbers["I"], "R": numbers["R"], "Ct_SI": Ct_SI,
        "eccentricity_ratio": numbers["eccentricity_ratio"],
        "source_type": to_text(row.get("Source Type")).upper(),
        "source_distance_km": to_number(row.get("Source Distance")),      # None = not given
        "zone": int(user_inputs.get("seismic_zone", 4)),
    }
    log(f"Seismic parameters: {params}")
    return params


# ----------------------------------------------------------------------------- report
def _report_parameters(row, params, user_inputs, pattern_name, result):
    """The parameter table and the key result lines."""
    result.add_table(f"Seismic parameters of '{pattern_name}' (as set in ETABS)",
                     ["Parameter", "Value", "Unit"], _parameter_table_rows(row, params, user_inputs))
    result.add_line("Importance factor I", params["I"])
    result.add_line("R", params["R"])
    result.add_line("Ct (SI)", round(params["Ct_SI"], 6))
    result.add_line("Eccentricity ratio in ETABS", params["eccentricity_ratio"])


def _parameter_table_rows(row, params, user_inputs):
    """Rows [parameter, value, unit] of the parameter table."""
    if user_inputs.get("ct_is_in_ft_units", True):
        ct_unit_text = "ft units, converted below"
    else:
        ct_unit_text = "already SI units"
    return [
        ["Seismic zone (your input)", params["zone"], ""],
        ["Zone factor Z", params["Z"], ""],
        ["Soil profile type", params["soil_type"], ""],
        ["Near-source type", params["source_type"], ""],
        ["Distance to source", params["source_distance_km"], "km"],
        ["Na", params["Na"], ""],
        ["Nv", params["Nv"], ""],
        ["Ca", params["Ca"], ""],
        ["Cv", params["Cv"], ""],
        ["Importance factor I", params["I"], ""],
        ["R", params["R"], ""],
        [f"Ct as typed in ETABS ({ct_unit_text})", to_number(row.get("Ct")), ""],
        ["Ct in SI units (hn in m)", round(params["Ct_SI"], 6), ""],
        ["Eccentricity ratio", params["eccentricity_ratio"], ""],
        ["Period type", to_text(row.get("Period Type")), ""],
        ["Coefficient option", to_text(row.get("Coefficient Option")), ""],
        ["Top Story", to_text(row.get("Top Story")), ""],
        ["Bottom Story", to_text(row.get("Bottom Story")), ""],
    ]


# ----------------------------------------------------------------------------- checks
def _relative_difference(value_a, value_b):
    """|a - b| / |b|  (just |a| when b is 0)."""
    if value_b == 0:
        return abs(value_a)
    return abs(value_a - value_b) / abs(value_b)


def _compare_line(label, etabs_value, code_value, result, status_if_different="FAIL"):
    """One PASS / FAIL (or WARN) line comparing an ETABS value with the code value."""
    tolerance = settings.SEISMIC_PARAMETER_MATCH_TOLERANCE
    if _relative_difference(etabs_value, code_value) <= tolerance:
        status = "PASS"
    else:
        status = status_if_different
    result.add_line(f"{label}: ETABS {etabs_value:.4f} vs code", round(code_value, 4), "",
                    f"within {tolerance:.1%}", status)
    if status != "PASS":
        result.add_message(status, f"{label} in ETABS ({etabs_value:.4f}) does not match the code "
                                   f"({code_value:.4f}). Correct it in ETABS, run, then Re-check.")


def _check_zone_factor(params, result):
    """Zone 4 uses Z = 0.4, Zone 2 uses Z = 0.2 (NSCP Table 208-3)."""
    expected_Z = None
    if params["zone"] == 4:
        expected_Z = 0.4
    if params["zone"] == 2:
        expected_Z = 0.2
    if expected_Z is not None and abs(params["Z"] - expected_Z) > 1e-6:
        result.add_message("WARN", f"Z = {params['Z']} in ETABS but Zone {params['zone']} uses Z = "
                                   f"{expected_Z} (NSCP Table 208-3). Check the zone you entered and the "
                                   "ETABS pattern.")


def _check_near_source_factors(params, result):
    """Na, Nv from the source type and distance (NSCP Tables 208-4 and 208-5)."""
    if params["source_type"] == "" or params["source_distance_km"] is None:
        result.add_message("NOTE", "No near-source type/distance in ETABS, so Na and Nv were not "
                                   "recomputed. Check them by hand.")
        return
    try:
        Na_code = nscp2015.na_near_source(params["source_type"], params["source_distance_km"])
        Nv_code = nscp2015.nv_near_source(params["source_type"], params["source_distance_km"])
    except ValueError as error:
        result.add_message("FAIL", f"Na/Nv could not be computed: {error}")
        return
    _compare_line("Na", params["Na"], Na_code, result)
    _compare_line("Nv", params["Nv"], Nv_code, result)


def _check_ca_cv(params, result):
    """Ca, Cv from soil type, Z and Na/Nv (NSCP Tables 208-7 and 208-8)."""
    try:
        Ca_code = nscp2015.ca_coefficient(params["soil_type"], params["Z"], params["Na"])
        Cv_code = nscp2015.cv_coefficient(params["soil_type"], params["Z"], params["Nv"])
    except ValueError as error:
        result.add_message("FAIL", f"Ca/Cv could not be computed: {error}")
        return
    _compare_line("Ca", params["Ca"], Ca_code, result)
    _compare_line("Cv", params["Cv"], Cv_code, result)


def _same_value(value_a, value_b):
    """True if two table cells hold the same number (or the same text)."""
    number_a = to_number(value_a)
    number_b = to_number(value_b)
    if number_a is not None and number_b is not None:
        return abs(number_a - number_b) <= 1e-9 + 1e-6 * abs(number_b)
    return same_name(value_a, value_b)


def _compare_x_and_y(row_x, row_y, design_x, design_y, result):
    """The design Y pattern should use the same seismic parameters as design X."""
    different = []
    for label, column in PARAMETERS_TO_COMPARE.items():
        if not _same_value(row_x.get(column), row_y.get(column)):
            different.append(f"{label} ({to_text(row_x.get(column))} vs {to_text(row_y.get(column))})")
    if different:
        result.add_message("WARN", f"'{design_y}' does not use the same parameters as '{design_x}': "
                                   f"{', '.join(different)}. Make them the same in ETABS unless intended.")
    else:
        result.add_line(f"'{design_y}' uses the same parameters as '{design_x}'", "Yes")


# ----------------------------------------------------------------------------- RS function (optional)
def _find_rs_function_table(model):
    """Name of an exported response spectrum FUNCTION table, or ''."""
    for name in model.available_table_names():
        lower_name = name.lower()
        if "response spectrum" in lower_name and "function" in lower_name:
            return name
    return ""


def _compare_rs_function(model, params, result):
    """If the RS function table was exported, its Ca and Cv should match the pattern's."""
    table_name = _find_rs_function_table(model)
    if table_name == "":
        result.add_message("NOTE", "No response spectrum function table was exported, so the spectrum's "
                                   "Ca/Cv were not checked. Export 'Functions - Response Spectrum - UBC 97' "
                                   "to check them.")
        return
    rows = read_table(model, table_name, result, required=False)
    for row in rows:
        Ca_function = to_number(get_value(row, "Ca", "Seismic Coefficient Ca"))
        Cv_function = to_number(get_value(row, "Cv", "Seismic Coefficient Cv"))
        function_name = to_text(get_value(row, "Name", "Function", default=""))
        if Ca_function is None or Cv_function is None:
            continue
        _compare_line(f"RS function '{function_name}' Ca", Ca_function, params["Ca"], result)
        _compare_line(f"RS function '{function_name}' Cv", Cv_function, params["Cv"], result)
        return
    result.add_message("NOTE", f"Table '{table_name}' has no Ca/Cv columns. Check the spectrum by hand.")


# ----------------------------------------------------------------------------- RS case definitions (optional)
def _rows_per_rs_case(rows):
    """{case name: [rows]}. The Name is often only on the first row of a case: carry it forward."""
    cases = {}
    current_name = ""
    for row in rows:
        name = to_text(row.get("Name"))
        if name:
            current_name = name
        if current_name:
            cases.setdefault(current_name, []).append(row)
    return cases


def _check_rs_case_definitions(model, shared, params, result):
    """Scale factor = g I / R and CQC for SpecX / SpecY, if the table was exported."""
    rows = read_table(model, RS_CASE_TABLE, result, required=False)
    if not rows:
        result.add_message("NOTE", f"Export table '{RS_CASE_TABLE}' to check the RS cases' scale factor "
                                   "(g I / R) and modal combination (CQC).")
        return
    cases = _rows_per_rs_case(rows)
    for direction in ("x", "y"):
        rs_case = shared.get("rs_cases", {}).get(direction, "")
        real_name = find_name(list(cases.keys()), rs_case)      # None if not defined / not found
        if real_name is None:
            continue
        _check_rs_scale_factor(real_name, cases[real_name], params, result)
        _check_rs_modal_combination(real_name, cases[real_name], result)


def _check_rs_scale_factor(case_name, case_rows, params, result):
    """Spectrum in g: scale factor = g I / R (m/s²). Different = WARN (it may be intended)."""
    expected_factor = settings.GRAVITY_G * params["I"] / params["R"]    # SF = g I / R  (NSCP 208.6 (verify))
    for row in case_rows:
        factor = to_number(get_value(row, "Scale Factor", "SF", "Load SF"))
        if factor is None:
            continue
        load_name = to_text(get_value(row, "Load Name", "Direction", default=""))
        _compare_line(f"RS case '{case_name}' {load_name} scale factor (g I / R)", factor,
                      expected_factor, result, status_if_different="WARN")
        return
    result.add_message("NOTE", f"RS case '{case_name}': no 'Scale Factor' column found in "
                               f"'{RS_CASE_TABLE}'. Check that it is g I / R = {expected_factor:.4f}.")


def _check_rs_modal_combination(case_name, case_rows, result):
    """The modal combination should be CQC (NSCP 208.6.5.6 (verify) / UBC 1631.5.6)."""
    method = to_text(get_value(case_rows[0], "Modal Combo", "Modal Combination", "Modal Combo Method",
                               default=""))
    if method == "":
        result.add_message("NOTE", f"RS case '{case_name}': no 'Modal Combo' column found. Check that the "
                                   "modal combination is CQC.")
        return
    is_cqc = same_name(method, "CQC")
    result.add_line(f"RS case '{case_name}' modal combination", method, "", "CQC",
                    "PASS" if is_cqc else "WARN")
    if not is_cqc:
        result.add_message("WARN", f"RS case '{case_name}' uses '{method}'. Use CQC where modes are closely "
                                   "spaced (NSCP 208.6.5.6 (verify) / UBC 1631.5.6), unless intended.")
