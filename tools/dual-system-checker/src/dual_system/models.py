"""Typed inputs and results.

Units: forces in kN, heights in m, periods in s. Shears are magnitudes.
RSA shears are entered as analysed with the spectrum already at I/R.
"""

from __future__ import annotations

import math
from dataclasses import dataclass
from enum import Enum


class InputError(ValueError):
    """An input is missing, impossible or inconsistent."""


def require_positive(name: str, value: float) -> None:
    if not math.isfinite(value) or value <= 0:
        raise InputError(f"{name} must be a number greater than zero (got {value}).")


class Spectrum(Enum):
    CODE = "code design spectrum"
    SITE_SPECIFIC = "site-specific spectrum"


class ShearBasis(Enum):
    """What the 25% is measured against at each storey."""

    STOREY = "25% of each storey's design shear"
    BASE = "25% of the design base shear at every storey"


class FrameShearSource(Enum):
    SECTION_CUT = "RSA section cut through the frame columns"
    STATIC_CASE = "static load case"
    SUMMED_RSA_COLUMNS = "sum of individual RSA column shears"


@dataclass(frozen=True)
class SeismicParameters:
    zone_factor: float  # Z: 0.2 (Zone 2) or 0.4 (Zone 4)
    ca: float
    cv: float
    nv: float
    importance: float
    r: float
    weight: float  # W, kN

    def __post_init__(self) -> None:
        for name, value in vars(self).items():
            require_positive(name, value)
        if self.zone_factor not in (0.2, 0.4):
            raise InputError("zone_factor must be 0.2 (Zone 2) or 0.4 (Zone 4).")


@dataclass(frozen=True)
class StaticBaseShear:
    period: float
    basic: float
    maximum: float
    minimum: float
    zone4_minimum: float
    value: float
    governing: str


@dataclass(frozen=True)
class StoreyInput:
    """Total RSA shear at a storey and the fraction carried by the frames.

    Create with ``from_rsa`` or ``from_static_case``.
    """

    name: str
    rsa_shear: float
    frame_fraction: float
    source: FrameShearSource

    def __post_init__(self) -> None:
        require_positive(f"{self.name}: RSA storey shear", self.rsa_shear)
        require_positive(f"{self.name}: frame fraction", self.frame_fraction)

    @classmethod
    def from_rsa(
        cls,
        name: str,
        rsa_shear: float,
        frame_shear: float,
        source: FrameShearSource = FrameShearSource.SECTION_CUT,
    ) -> StoreyInput:
        require_positive(f"{name}: RSA storey shear", rsa_shear)
        require_positive(f"{name}: frame shear", frame_shear)
        return cls(name, rsa_shear, frame_shear / rsa_shear, source)

    @classmethod
    def from_static_case(
        cls, name: str, rsa_shear: float, static_shear: float, static_frame_shear: float
    ) -> StoreyInput:
        """Take the frame fraction from a static case and apply it to the RSA shear."""
        require_positive(f"{name}: static storey shear", static_shear)
        require_positive(f"{name}: static frame shear", static_frame_shear)
        return cls(
            name, rsa_shear, static_frame_shear / static_shear, FrameShearSource.STATIC_CASE
        )


@dataclass(frozen=True)
class FrameOnlyStorey:
    """Storey shear applied to a separate model without wall lateral stiffness."""

    name: str
    rsa_shear: float  # from the full building model
    applied_shear: float  # in the frame-only model

    def __post_init__(self) -> None:
        require_positive(f"{self.name}: RSA storey shear", self.rsa_shear)
        require_positive(f"{self.name}: applied shear", self.applied_shear)


@dataclass(frozen=True)
class GlobalScaling:
    rsa_base_shear: float
    required_ratio: float
    required_force_shear: float
    required_drift_shear: float
    force_factor: float  # SF: whole building, design forces
    drift_factor: float  # whole building, drift; never includes k
    design_base_shear: float


@dataclass(frozen=True)
class StoreyResult:
    name: str
    design_shear: float
    frame_shear: float  # after SF, before k
    required_frame_shear: float
    k: float

    @property
    def frame_percent(self) -> float:
        return 100 * self.frame_shear / self.design_shear

    @property
    def needs_amplification(self) -> bool:
        return self.k > 1


@dataclass(frozen=True)
class DirectionResult:
    direction: str
    scaling: GlobalScaling
    basis: ShearBasis
    storeys: tuple[StoreyResult, ...]
    warnings: tuple[str, ...]

    @property
    def max_k(self) -> float:
        return max(storey.k for storey in self.storeys)

    @property
    def wall_force_factor(self) -> float:
        """Multiply wall RSA design forces by this."""
        return self.scaling.force_factor

    @property
    def frame_force_factor(self) -> float:
        """Multiply frame RSA design forces by this (one factor for all storeys)."""
        return self.scaling.force_factor * self.max_k

    @property
    def drift_factor(self) -> float:
        """Multiply RSA drifts by this. The 25% rule does not affect drift."""
        return self.scaling.drift_factor


@dataclass(frozen=True)
class FrameOnlyResult:
    """k here multiplies the load applied to the frame-only model."""

    direction: str
    scaling: GlobalScaling
    basis: ShearBasis
    storeys: tuple[StoreyResult, ...]
    warnings: tuple[str, ...]

    @property
    def max_k(self) -> float:
        return max(storey.k for storey in self.storeys)
