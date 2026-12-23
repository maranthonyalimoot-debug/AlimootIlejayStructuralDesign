"""
tests/test_step_contract.py - every step keeps the `shared` contract of step_list.py.

For each step file it reads the Python code (without running it) and finds every
    shared["key"]            (read or write)
    shared["key"] = ...      (write)
    shared.get("key")        (read of an optional key)
and checks:
    1. a step WRITES only keys in its WRITES list,
    2. a step READS only keys in NEEDS, its own WRITES, or its documented optional keys
       (OPTIONAL_READS below; each must also be named in the step's docstring),
    3. every NEEDS key is written by an EARLIER step (so the runner's "Run step N first" works).
"user_inputs" is always there (made by the window), so every step may read it.

The full-chain test (tests/test_full_chain.py) also checks the writes while the steps run.

Run:  python3 -m pytest -q tests
"""

import ast
import inspect

import pytest

import step_list

# Keys a step may read with shared.get(...) although they are not in its NEEDS
# (written only sometimes, or by a later-added step). Must also appear in the step docstring.
OPTIONAL_READS = {
    "step_01_mass_source": ["pattern_story_range"],
    "step_03_seismic_parameters": ["rs_cases"],
    "step_04_base_shear": ["eccentricity_steps", "pattern_story_range", "seismic_weight_by_pattern"],
    "step_05_irregularity": ["eccentricity_steps", "rs_cases"],
    "step_06_rs_scaling": ["dynamic_required"],
    "step_07_drift": ["etabs_base_shear_kN", "eccentricity_steps", "dynamic_required", "pattern_story_range"],
    "step_08_pdelta": ["story_mass_ton", "eccentricity_steps"],
    "step_11_load_combinations": ["redundancy_rho_x", "redundancy_rho_y", "dynamic_required"],
}

ALWAYS_THERE = ["user_inputs"]


def short_name(step):
    return step.__name__.split(".")[-1]


def shared_keys_used(step):
    """(keys read, keys written) found in the step's source code."""
    tree = ast.parse(inspect.getsource(step))
    read_keys = set()
    written_keys = set()
    for node in ast.walk(tree):
        if isinstance(node, ast.Subscript) and _is_shared(node.value):
            key = _constant_text(node.slice)
            if key is None:
                continue
            if isinstance(node.ctx, ast.Store) or isinstance(node.ctx, ast.Del):
                written_keys.add(key)
            else:
                read_keys.add(key)
        if _is_shared_get(node):
            key = _constant_text(node.args[0])
            if key is not None:
                read_keys.add(key)
    return read_keys, written_keys


def _is_shared(node):
    return isinstance(node, ast.Name) and node.id == "shared"


def _is_shared_get(node):
    if not isinstance(node, ast.Call) or not isinstance(node.func, ast.Attribute):
        return False
    return node.func.attr == "get" and _is_shared(node.func.value) and len(node.args) > 0


def _constant_text(node):
    """'key' for shared["key"]; f-strings like f"period_T_{direction}" become 'period_T_*'."""
    if isinstance(node, ast.Constant) and isinstance(node.value, str):
        return node.value
    if isinstance(node, ast.JoinedStr):
        text = ""
        for part in node.values:
            if isinstance(part, ast.Constant):
                text += part.value
            else:
                text += "*"
        return text
    return None


def matches(key, allowed):
    """True if key (maybe with * from an f-string) matches one of the allowed names."""
    for name in allowed:
        if key == name:
            return True
        if "*" in key and _wildcard_match(key, name):
            return True
    return False


def _wildcard_match(pattern, name):
    start, end = pattern.split("*", 1)
    if "*" in end:
        return name.startswith(start)
    return name.startswith(start) and name.endswith(end) and len(name) >= len(start + end)


@pytest.mark.parametrize("step", step_list.STEPS, ids=short_name)
def test_step_writes_only_its_writes_keys(step):
    _, written_keys = shared_keys_used(step)
    writes = list(getattr(step, "WRITES", []))
    for key in written_keys:
        assert matches(key, writes), f"{short_name(step)} writes shared['{key}'] but WRITES = {writes}"


@pytest.mark.parametrize("step", step_list.STEPS, ids=short_name)
def test_step_reads_only_needs_and_documented_optional_keys(step):
    read_keys, _ = shared_keys_used(step)
    optional = OPTIONAL_READS.get(short_name(step), [])
    allowed = (list(getattr(step, "NEEDS", [])) + list(getattr(step, "WRITES", []))
               + optional + ALWAYS_THERE)
    for key in read_keys:
        assert matches(key, allowed), f"{short_name(step)} reads shared['{key}'] (not in NEEDS)"
    for key in optional:
        assert key in step.__doc__, f"{short_name(step)}: optional key '{key}' not in docstring"


def test_every_needs_key_is_written_by_an_earlier_step():
    written_so_far = []
    for step in step_list.STEPS:
        for key in getattr(step, "NEEDS", []):
            assert key in written_so_far, f"{short_name(step)} needs '{key}', no earlier step writes it"
        written_so_far.extend(getattr(step, "WRITES", []))


def test_optional_keys_are_not_in_needs():
    for step in step_list.STEPS:
        for key in OPTIONAL_READS.get(short_name(step), []):
            assert key not in getattr(step, "NEEDS", []), f"{short_name(step)}: '{key}' is optional"
