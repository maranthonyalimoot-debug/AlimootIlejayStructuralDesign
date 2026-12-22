"""Project settings that need engineering judgement, read from a JSON file."""

from __future__ import annotations

import json
from dataclasses import MISSING, dataclass, fields
from pathlib import Path
from typing import Any

from dual_system.models import InputError, ShearBasis, Spectrum, require_positive


@dataclass(frozen=True)
class DirectionCases:
    rsa_case: str
    static_case: str


@dataclass(frozen=True)
class Project:
    zone_factor: float
    ca: float
    cv: float
    nv: float
    importance: float
    r: float
    ct: float
    is_regular: bool
    frame_column_group: str
    directions: dict[str, DirectionCases]
    spectrum: Spectrum = Spectrum.CODE
    basis: ShearBasis = ShearBasis.STOREY
    modal_case: str = "Modal"
    base_storey: str | None = None  # first storey above the seismic base
    exclude_storeys: tuple[str, ...] = ()
    height: float | None = None  # m; read from ETABS when null
    weight: float | None = None  # kN; read from ETABS when null

    def __post_init__(self) -> None:
        for name in ("zone_factor", "ca", "cv", "nv", "importance", "r", "ct"):
            _require_number(name, getattr(self, name))
        for name in ("height", "weight"):
            if getattr(self, name) is not None:
                _require_number(name, getattr(self, name))
        if not isinstance(self.is_regular, bool):
            raise InputError("is_regular must be true or false.")
        if not self.directions or not set(self.directions) <= {"X", "Y"}:
            raise InputError("directions must contain X, Y or both.")


def load_project(path: Path) -> Project:
    try:
        data = json.loads(path.read_text(encoding="utf-8-sig"))
    except OSError as error:
        raise InputError(f"Cannot open {path}: {error.strerror}.") from error
    except ValueError as error:
        raise InputError(f"{path} is not valid JSON: {error}.") from error
    return parse_project(data)


def parse_project(data: Any) -> Project:
    values = _checked_keys(Project, data, "project file")
    if not isinstance(values["directions"], dict):
        raise InputError("directions must contain X, Y or both.")
    values["directions"] = {
        name: DirectionCases(**_checked_keys(DirectionCases, cases, f"direction {name}"))
        for name, cases in values["directions"].items()
    }
    if "spectrum" in values:
        values["spectrum"] = _choice(Spectrum, "spectrum", values["spectrum"])
    if "basis" in values:
        values["basis"] = _choice(ShearBasis, "basis", values["basis"])
    if "exclude_storeys" in values:
        if not isinstance(values["exclude_storeys"], list):
            raise InputError('exclude_storeys must be a list, such as ["Roof Deck"].')
        values["exclude_storeys"] = tuple(values["exclude_storeys"])
    return Project(**values)


def _checked_keys(cls: type, data: Any, where: str) -> dict[str, Any]:
    if not isinstance(data, dict):
        raise InputError(f"The {where} must be a JSON object.")
    known = {field.name for field in fields(cls)}
    required = {field.name for field in fields(cls) if field.default is MISSING}
    if unknown := sorted(set(data) - known):
        raise InputError(f"Unknown setting in {where}: {', '.join(unknown)}.")
    if missing := sorted(required - set(data)):
        raise InputError(f"Missing setting in {where}: {', '.join(missing)}.")
    return dict(data)


def _choice(enum: type, name: str, value: Any) -> Any:
    options = {member.name.lower(): member for member in enum}
    if value not in options:
        raise InputError(f"{name} must be one of: {', '.join(options)}.")
    return options[value]


def _require_number(name: str, value: Any) -> None:
    if isinstance(value, bool) or not isinstance(value, (int, float)):
        raise InputError(f"{name} must be a number.")
    require_positive(name, value)
