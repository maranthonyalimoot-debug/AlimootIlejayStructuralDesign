"""Step 2: check that the moment frames resist 25% of the design shear.

k applies to seismic forces in the moment frames only: not to walls, gravity
loads or drift.
"""

from __future__ import annotations

from collections import Counter
from collections.abc import Sequence

from dual_system.codes.nscp2015 import DUAL_FRAME_MIN_SHARE
from dual_system.models import (
    DirectionResult,
    FrameOnlyResult,
    FrameOnlyStorey,
    FrameShearSource,
    GlobalScaling,
    InputError,
    ShearBasis,
    StoreyInput,
    StoreyResult,
)

BASE_SHEAR_TOLERANCE = 0.02


def check_full_model(
    direction: str,
    scaling: GlobalScaling,
    storeys: Sequence[StoreyInput],
    basis: ShearBasis = ShearBasis.STOREY,
) -> DirectionResult:
    """Method A: amplify the frame forces found in the full building model."""
    warnings = _check_storey_list(storeys, scaling)
    results = []
    for storey in storeys:
        design_shear = scaling.force_factor * storey.rsa_shear
        frame_shear = design_shear * storey.frame_fraction
        results.append(
            _check_storey(storey.name, design_shear, frame_shear, scaling, basis)
        )
        if storey.source is FrameShearSource.SUMMED_RSA_COLUMNS:
            warnings.append(
                f"{storey.name}: summed RSA column shears can overstate the frame "
                "share (unconservative). Use a section cut or a static case."
            )
        if storey.frame_fraction > 1:
            warnings.append(
                f"{storey.name}: frame shear exceeds the storey shear. This can "
                "happen near the top of a wall-frame building; check the input."
            )
    return DirectionResult(direction, scaling, basis, tuple(results), tuple(warnings))


def check_frame_only_model(
    direction: str,
    scaling: GlobalScaling,
    storeys: Sequence[FrameOnlyStorey],
    basis: ShearBasis = ShearBasis.STOREY,
) -> FrameOnlyResult:
    """Method B: check the shear applied to a frame-only model.

    Here k is the extra factor needed on the load in the frame-only model. The
    frame members must still pass their strength design under that load.
    """
    warnings = _check_storey_list(storeys, scaling)
    results = tuple(
        _check_storey(
            storey.name,
            scaling.force_factor * storey.rsa_shear,
            storey.applied_shear,
            scaling,
            basis,
        )
        for storey in storeys
    )
    return FrameOnlyResult(direction, scaling, basis, results, tuple(warnings))


def _check_storey(
    name: str,
    design_shear: float,
    frame_shear: float,
    scaling: GlobalScaling,
    basis: ShearBasis,
) -> StoreyResult:
    reference = (
        design_shear if basis is ShearBasis.STOREY else scaling.design_base_shear
    )
    required = DUAL_FRAME_MIN_SHARE * reference
    return StoreyResult(
        name, design_shear, frame_shear, required, max(1.0, required / frame_shear)
    )


def _check_storey_list(
    storeys: Sequence[StoreyInput] | Sequence[FrameOnlyStorey], scaling: GlobalScaling
) -> list[str]:
    if not storeys:
        raise InputError("Enter at least one storey.")
    repeated = [n for n, count in Counter(s.name for s in storeys).items() if count > 1]
    if repeated:
        raise InputError(f"Storey names must be unique. Repeated: {', '.join(repeated)}.")

    largest = max(s.rsa_shear for s in storeys)
    difference = abs(largest - scaling.rsa_base_shear) / scaling.rsa_base_shear
    if difference > BASE_SHEAR_TOLERANCE:
        return [
            f"Largest storey shear ({largest:,.0f} kN) does not match the RSA base "
            f"shear ({scaling.rsa_base_shear:,.0f} kN). Check load case and storeys."
        ]
    return []
