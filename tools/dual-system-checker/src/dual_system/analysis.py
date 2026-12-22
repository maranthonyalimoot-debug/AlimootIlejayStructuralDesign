"""Read an ETABS model and run both steps for each direction."""

from __future__ import annotations

from dataclasses import dataclass

from dual_system.codes import nscp2015 as code
from dual_system.engine.dual import check_full_model
from dual_system.engine.scaling import scale_rsa
from dual_system.etabs.client import EtabsClient, EtabsError, Storey
from dual_system.etabs.columns import TOLERANCE, crosses, shear_at_cut
from dual_system.models import (
    DirectionResult,
    InputError,
    SeismicParameters,
    StaticBaseShear,
    StoreyInput,
)
from dual_system.project import Project

GRAVITY = 9.80665
STATIC_SHEAR_TOLERANCE = 0.05
SPECTRUM_FACTOR_TOLERANCE = 0.01


@dataclass(frozen=True)
class DirectionAnalysis:
    result: DirectionResult
    rsa_case: str
    static_case: str
    method_b_period: float
    force_shear: StaticBaseShear
    drift_shear: StaticBaseShear
    etabs_static_shear: float
    warnings: tuple[str, ...]


@dataclass(frozen=True)
class ProjectAnalysis:
    model_path: str
    height: float
    weight: float
    method_a_period: float
    excluded_storeys: tuple[str, ...]
    directions: tuple[DirectionAnalysis, ...]


def analyse_project(client: EtabsClient, project: Project) -> ProjectAnalysis:
    all_storeys = client.storeys()
    storeys, excluded = _select_storeys(all_storeys, project)
    base = storeys[0]
    height = project.height or max(s.top for s in all_storeys) - base.bottom
    method_a = code.approximate_period(project.ct, height)

    cases = [project.modal_case]
    for direction in project.directions.values():
        cases += [direction.rsa_case, direction.static_case]

    with client.session(cases):
        shears = client.storey_shears()
        _check_table_units(client, shears, all_storeys[0], project)
        weight = project.weight or client.mass_above(base.bottom + TOLERANCE) * GRAVITY
        parameters = SeismicParameters(
            project.zone_factor, project.ca, project.cv, project.nv,
            project.importance, project.r, weight,
        )
        frame_shears = _frame_shears(client, project, storeys)
        modes = client.modes()
        if not modes:
            raise EtabsError(f"No modes found in case {project.modal_case}.")
        directions = tuple(
            _analyse_direction(
                client, project, name, storeys, shears, frame_shears, parameters,
                method_a, max(modes, key=lambda m: m.ux if name == "X" else m.uy).period,
            )
            for name in project.directions
        )
    return ProjectAnalysis(
        client.model_path(), height, weight, method_a, excluded, directions
    )


def _select_storeys(
    storeys: list[Storey], project: Project
) -> tuple[list[Storey], tuple[str, ...]]:
    names = [storey.name for storey in storeys]
    if not names:
        raise EtabsError("The model has no storeys.")
    wanted = [*project.exclude_storeys, *([project.base_storey] if project.base_storey else [])]
    if unknown := [name for name in wanted if name not in names]:
        raise InputError(f"Storeys not found in the model: {', '.join(unknown)}.")

    first = names.index(project.base_storey) if project.base_storey else 0
    if names[first] in project.exclude_storeys:
        raise InputError("The base storey cannot be excluded.")
    kept = [s for s in storeys[first:] if s.name not in project.exclude_storeys]
    kept_names = {storey.name for storey in kept}
    return kept, tuple(name for name in names if name not in kept_names)


def _check_table_units(client, shears, lowest: Storey, project: Project) -> None:
    """Compare the table with base reactions, which are known to be in kN."""
    reactions = client.base_reactions()
    for name, cases in project.directions.items():
        axis = 0 if name == "X" else 1
        table = abs(_shear(shears, cases.static_case, lowest)[axis])
        reaction = abs(reactions.get(cases.static_case, (0, 0))[axis])
        if not reaction or not 0.5 < table / reaction < 2:
            raise EtabsError(
                f"{cases.static_case}: lowest storey shear ({table:,.0f}) and base "
                f"reaction ({reaction:,.0f} kN) disagree in {name}. Check the case "
                "direction and the table units."
            )


def _frame_shears(client, project: Project, storeys: list[Storey]):
    """{(static case, storey): (X, Y)} summed over the moment frame columns."""
    static_cases = {cases.static_case for cases in project.directions.values()}
    totals = {(case, s.name): (0.0, 0.0) for case in static_cases for s in storeys}
    for member in client.group_members(project.frame_column_group):
        crossed = [s for s in storeys if crosses(member, s.bottom)]
        if not crossed:
            continue
        forces = client.member_forces(member.name)
        for case in static_cases:
            for storey in crossed:
                x, y = shear_at_cut(member, forces, case, storey.bottom)
                total = totals[case, storey.name]
                totals[case, storey.name] = (total[0] + x, total[1] + y)
    return totals


def _analyse_direction(
    client, project: Project, name: str, storeys: list[Storey], shears, frame_shears,
    parameters: SeismicParameters, method_a: float, method_b: float,
) -> DirectionAnalysis:
    cases = project.directions[name]
    axis = 0 if name == "X" else 1
    base = storeys[0]

    period = code.design_period(method_a, method_b, project.zone_factor)
    force_shear = code.static_base_shear(parameters, period)
    drift_shear = code.static_base_shear(parameters, method_b, for_drift=True)
    scaling = scale_rsa(
        abs(_shear(shears, cases.rsa_case, base)[axis]),
        force_shear.value,
        drift_shear.value,
        code.rsa_minimum_ratio(project.is_regular, project.spectrum),
    )

    inputs = []
    base_sign = None
    for storey in storeys:
        total = _shear(shears, cases.static_case, storey)[axis]
        frame = frame_shears[cases.static_case, storey.name][axis]
        if frame * total == 0:
            raise EtabsError(
                f"{storey.name}: no {name} shear in the frame columns or storey. Check "
                f"group '{project.frame_column_group}', or list it in exclude_storeys."
            )
        # ETABS storey and member signs may differ, so compare with the base storey.
        sign = frame * total > 0
        base_sign = sign if base_sign is None else base_sign
        if sign != base_sign:
            raise EtabsError(
                f"{storey.name}: frame shear in {name} acts against the storey shear. "
                "Review this storey by hand, then list it in exclude_storeys."
            )
        inputs.append(
            StoreyInput.from_static_case(
                storey.name, abs(_shear(shears, cases.rsa_case, storey)[axis]),
                abs(total), abs(frame),
            )
        )
    result = check_full_model(name, scaling, inputs[::-1], project.basis)

    etabs_static = abs(_shear(shears, cases.static_case, base)[axis])
    warnings = list(result.warnings)
    if abs(etabs_static / force_shear.value - 1) > STATIC_SHEAR_TOLERANCE:
        warnings.append(
            f"Static base shear differs: {force_shear.value:,.0f} kN here, "
            f"{etabs_static:,.0f} kN in ETABS case {cases.static_case}. Check W, T, "
            "the seismic coefficients and the base storey."
        )
    expected = GRAVITY * project.importance / project.r
    for factor in client.spectrum_scale_factors(cases.rsa_case):
        if abs(factor / expected - 1) > SPECTRUM_FACTOR_TOLERANCE:
            warnings.append(
                f"{cases.rsa_case} has scale factor {factor:.4f}, not g I/R = "
                f"{expected:.4f} m/s2. The factors below are extra to what is in ETABS."
            )
    return DirectionAnalysis(
        result, cases.rsa_case, cases.static_case, method_b, force_shear, drift_shear,
        etabs_static, tuple(warnings),
    )


def _shear(shears, case: str, storey: Storey) -> tuple[float, float]:
    try:
        return shears[case, storey.name]
    except KeyError:
        raise EtabsError(f"No storey shear for case {case} at {storey.name}.") from None
