"""Thin wrapper around the ETABS API (CSI OAPI, ``ETABSv1``).

This is the only module that talks to ETABS. It never runs the analysis,
unlocks the model or saves. It changes display units and output selections
while reading, and ``session`` puts them back.

comtypes returns each call's output arguments followed by a status code, where
0 means success. ``_call`` checks the code and returns only the outputs.
"""

from __future__ import annotations

from collections.abc import Iterable, Iterator
from contextlib import contextmanager
from dataclasses import dataclass
from typing import Any

try:
    from _ctypes import COMError  # Windows only; not a subclass of OSError
except ImportError:

    class COMError(Exception):
        """Stand-in so the module also loads where COM does not exist."""


KN_M_C = 6  # eUnits
CASE_FINISHED = 4  # Analyze.GetCaseStatus
FRAME_OBJECT = 2  # GroupDef.GetAssignments object type
BY_OBJECT = 0  # eItemTypeElm.ObjectElm
BY_GROUP = 2  # eItemTypeElm.GroupElm
STORY_FORCES = "Story Forces"


class EtabsError(RuntimeError):
    """ETABS is unavailable or did not return usable results."""


@dataclass(frozen=True)
class Storey:
    name: str
    bottom: float
    top: float


@dataclass(frozen=True)
class Member:
    """Frame object geometry. ``axes`` is the 3x3 local-to-global matrix by rows."""

    name: str
    start: tuple[float, float, float]
    end: tuple[float, float, float]
    axes: tuple[float, ...]


@dataclass(frozen=True)
class MemberForce:
    case: str
    step: float
    station: float
    p: float
    v2: float
    v3: float


@dataclass(frozen=True)
class Mode:
    period: float
    ux: float
    uy: float


def connect() -> EtabsClient:
    """Attach to the ETABS model that is open on this computer."""
    try:
        import comtypes.client
    except ImportError as error:
        raise EtabsError(
            "The ETABS connection needs Windows with ETABS and comtypes installed."
        ) from error

    try:
        helper = comtypes.client.CreateObject("ETABSv1.Helper")
        from comtypes.gen import ETABSv1

        helper = helper.QueryInterface(ETABSv1.cHelper)
        etabs = helper.GetObject("CSI.ETABS.API.ETABSObject")
        if not etabs:
            raise OSError("no running instance")
        return EtabsClient(etabs.SapModel)
    except (COMError, OSError, ImportError, AttributeError) as error:
        raise EtabsError(
            "Could not attach to ETABS. Open the model first, and run ETABS and this "
            f"tool with the same Windows permissions. Details: {error}"
        ) from error


def _call(action: str, result: Any) -> list[Any]:
    outputs = list(result) if isinstance(result, (list, tuple)) else [result]
    if not outputs or outputs.pop() != 0:
        raise EtabsError(f"ETABS could not {action}.")
    return outputs


class EtabsClient:
    def __init__(self, sap_model: Any) -> None:
        self._model = sap_model

    # --- Session -----------------------------------------------------------

    @contextmanager
    def session(self, cases: Iterable[str]) -> Iterator[None]:
        """Read in kN and m with only ``cases`` selected, then restore settings."""
        cases = list(dict.fromkeys(cases))
        self._require_finished(cases)
        setup = self._model.Results.Setup
        tables = self._model.DatabaseTables

        units = self._model.GetPresentUnits()
        chosen_cases = [
            n for n in self.case_names()
            if _call(f"read selection of {n}", setup.GetCaseSelectedForOutput(n))[0]
        ]
        chosen_combos = [
            n for n in self._combo_names()
            if _call(f"read selection of {n}", setup.GetComboSelectedForOutput(n))[0]
        ]
        table_cases = _call(
            "read table selections", tables.GetLoadCasesSelectedForDisplay()
        )[1]
        try:
            _call("set units", self._model.SetPresentUnits(KN_M_C))
            _call("clear selections", setup.DeselectAllCasesAndCombosForOutput())
            for case in cases:
                _call(f"select {case}", setup.SetCaseSelectedForOutput(case))
            _call("select table cases", tables.SetLoadCasesSelectedForDisplay(cases))
            yield
        finally:
            # Best effort: a failed restore must not hide the original error.
            setup.DeselectAllCasesAndCombosForOutput()
            for name in chosen_cases:
                setup.SetCaseSelectedForOutput(name)
            for name in chosen_combos:
                setup.SetComboSelectedForOutput(name)
            tables.SetLoadCasesSelectedForDisplay(list(table_cases or []))
            self._model.SetPresentUnits(units)

    def _require_finished(self, cases: list[str]) -> None:
        _, names, statuses = _call(
            "read analysis status", self._model.Analyze.GetCaseStatus()
        )
        status = dict(zip(names or [], statuses or []))
        missing = [case for case in cases if case not in status]
        if missing:
            raise EtabsError(f"Load cases not found in the model: {', '.join(missing)}.")
        unfinished = [case for case in cases if status[case] != CASE_FINISHED]
        if unfinished:
            raise EtabsError(
                f"Run the analysis in ETABS first. No results for: {', '.join(unfinished)}."
            )

    # --- Model -------------------------------------------------------------

    def model_path(self) -> str:
        return str(self._model.GetModelFilename())

    def case_names(self) -> list[str]:
        return list(_call("list load cases", self._model.LoadCases.GetNameList())[1] or [])

    def _combo_names(self) -> list[str]:
        return list(_call("list combinations", self._model.RespCombo.GetNameList())[1] or [])

    def group_names(self) -> list[str]:
        return list(_call("list groups", self._model.GroupDef.GetNameList())[1] or [])

    def storeys(self) -> list[Storey]:
        """Storeys from bottom to top, without the ETABS "Base" entry."""
        data = _call("read storeys", self._model.Story.GetStories())
        storeys = [
            Storey(name, elevation - height, elevation)
            for name, elevation, height in zip(data[1], data[2], data[3])
            if height > 0
        ]
        return sorted(storeys, key=lambda storey: storey.top)

    def group_members(self, group: str) -> list[Member]:
        if group not in self.group_names():
            raise EtabsError(f"Group '{group}' was not found in the model.")
        _, types, names = _call(
            f"read group {group}", self._model.GroupDef.GetAssignments(group)
        )
        return [
            self._member(name)
            for kind, name in zip(types or [], names or [])
            if kind == FRAME_OBJECT
        ]

    def _member(self, name: str) -> Member:
        frames = self._model.FrameObj
        start, end = _call(f"read joints of frame {name}", frames.GetPoints(name))
        axes = _call(f"read axes of frame {name}", frames.GetTransformationMatrix(name))
        return Member(name, self._joint(start), self._joint(end), tuple(axes[0]))

    def _joint(self, name: str) -> tuple[float, float, float]:
        x, y, z = _call(f"read joint {name}", self._model.PointObj.GetCoordCartesian(name))
        return x, y, z

    # --- Results: call inside ``session`` ------------------------------------

    def storey_shears(self) -> dict[tuple[str, str], tuple[float, float]]:
        """{(case, storey): (VX, VY)} at the bottom of each storey."""
        _, fields, _, data = _call(
            f"read the '{STORY_FORCES}' table",
            self._model.DatabaseTables.GetTableForDisplayArray(
                STORY_FORCES, [], "All", 0, [], 0, []
            ),
        )
        fields = list(fields or [])
        needed = ("OutputCase", "Story", "Location", "VX", "VY")
        missing = [name for name in needed if name not in fields]
        if missing:
            raise EtabsError(
                f"The '{STORY_FORCES}' table has no column: {', '.join(missing)}. "
                f"Columns found: {', '.join(map(str, fields))}."
            )
        shears: dict[tuple[str, str], tuple[float, float]] = {}
        for i in range(0, len(data), len(fields)):
            row = dict(zip(fields, data[i : i + len(fields)]))
            if row["Location"] != "Bottom":
                continue
            key = (row["OutputCase"], row["Story"])
            if key in shears:
                raise EtabsError(
                    f"Case {key[0]} has several results at {key[1]}. Use a case with "
                    "one step (for static cases, one eccentricity per case)."
                )
            shears[key] = (float(row["VX"]), float(row["VY"]))
        return shears

    def base_reactions(self) -> dict[str, tuple[float, float]]:
        data = _call("read base reactions", self._model.Results.BaseReact())
        return {case: (fx, fy) for case, fx, fy in zip(data[1], data[4], data[5])}

    def member_forces(self, name: str) -> list[MemberForce]:
        data = _call(
            f"read forces in frame {name}",
            self._model.Results.FrameForce(name, BY_OBJECT),
        )
        # Outputs: count, Obj, ObjSta, Elm, ElmSta, LoadCase, StepType, StepNum, P, V2, V3
        rows = zip(data[5], data[7], data[2], data[8], data[9], data[10])
        return [MemberForce(*row) for row in rows]

    def modes(self) -> list[Mode]:
        data = _call(
            "read modal mass ratios", self._model.Results.ModalParticipatingMassRatios()
        )
        return [Mode(*row) for row in zip(data[4], data[5], data[6])]

    def mass_above(self, elevation: float) -> float:
        """Total lateral mass (tonnes) assembled above an elevation."""
        data = _call(
            "read assembled joint masses",
            self._model.Results.AssembledJointMass("All", BY_GROUP),
        )
        total = 0.0
        for joint, mass in zip(data[1] or [], data[2] or []):
            if mass <= 0:
                continue
            z = _call(
                f"read joint {joint}", self._model.PointElm.GetCoordCartesian(joint)
            )[2]
            if z > elevation:
                total += mass
        return total

    def spectrum_scale_factors(self, case: str) -> list[float]:
        data = _call(
            f"read response spectrum case {case}",
            self._model.LoadCases.ResponseSpectrum.GetLoads(case),
        )
        return list(data[3])
