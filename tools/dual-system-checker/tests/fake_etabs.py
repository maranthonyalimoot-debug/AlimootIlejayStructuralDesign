"""A two-storey stand-in for the ETABS SapModel.

It returns data in the shape comtypes gives: outputs, then a status code.
Argument and output order follow the CSI API. It cannot prove that a real ETABS
version behaves the same way.

Each storey is 4 m high. Columns C1 and C2 each run the full height; C2 is drawn
from the top down and rotated 90 degrees, so its raw local shears differ.
"""

from types import SimpleNamespace as NS

CASES = ["Dead", "Modal", "RSX", "RSY", "EQX", "EQY"]
UP = (0, 1, 0, 0, 0, 1, 1, 0, 0)  # local 1 = +Z, 2 = +X, 3 = +Y
DOWN = (0, 0, -1, 0, 1, 0, -1, 0, 0)  # local 1 = -Z, 2 = +Y, 3 = -X


class FakeSapModel:
    def __init__(self):
        self.units = 5
        self.selected = {"Dead"}
        self.selected_combos = {"COMB1"}
        self.table_cases = ["Dead"]
        self.status = dict.fromkeys(CASES, 4)
        self.spectrum_factor = 9.80665 / 8.5
        self.table_scale = 1.0
        self.extra_rows = []
        self.storey_shear = {
            ("EQX", "L1"): (-10_000, 0), ("EQX", "L2"): (-5_000, 0),
            ("EQY", "L1"): (0, -10_000), ("EQY", "L2"): (0, -5_000),
            ("RSX", "L1"): (8_000, 100), ("RSX", "L2"): (4_000, 50),
            ("RSY", "L1"): (100, 8_000), ("RSY", "L2"): (50, 4_000),
        }
        # Force per column in the load direction.
        self.column_shear = {"L1": 750, "L2": 1_000}

        self.GetPresentUnits = lambda: self.units
        self.SetPresentUnits = self._set_units
        self.GetModelFilename = lambda: "C:\\Models\\Tower.EDB"
        self.Analyze = NS(
            GetCaseStatus=lambda: [len(CASES), tuple(self.status), tuple(self.status.values()), 0]
        )
        self.LoadCases = NS(
            GetNameList=lambda: [len(CASES), tuple(CASES), 0],
            ResponseSpectrum=NS(
                GetLoads=lambda n: [1, ("U1",), ("UBC97",), (self.spectrum_factor,), ("Global",), (0,), 0]
            ),
        )
        self.RespCombo = NS(GetNameList=lambda: [1, ("COMB1",), 0])
        self.GroupDef = NS(
            GetNameList=lambda: [2, ("All", "MOMENT FRAMES"), 0],
            GetAssignments=lambda g: [4, (2, 2, 2, 5), ("C1", "C2", "B1", "W1"), 0],
        )
        self.Story = NS(
            GetStories=lambda: [
                2, ("Base", "L1", "L2"), (0, 4, 8), (0, 4, 4),
                (), (), (), (), 0,
            ]
        )
        joints = {"1b": (0, 0, 0), "1t": (0, 0, 8), "2b": (6, 0, 0), "2t": (6, 0, 8), "bi": (0, 0, 4), "bj": (6, 0, 4)}
        ends = {"C1": ("1b", "1t"), "C2": ("2t", "2b"), "B1": ("bi", "bj")}
        axes = {"C1": UP, "C2": DOWN, "B1": (1, 0, 0, 0, 0, -1, 0, 1, 0)}
        self.FrameObj = NS(
            GetPoints=lambda n: [*ends[n], 0],
            GetTransformationMatrix=lambda n: [axes[n], 0],
        )
        self.PointObj = NS(GetCoordCartesian=lambda n: [*joints[n], 0])
        masses = {"m0": (0, 500.0), "m1": (4, 6_000.0), "m2": (8, 4_000.0), "m3": (8, 0.0)}
        self.PointElm = NS(GetCoordCartesian=lambda n: [0, 0, masses[n][0], 0])
        self.Results = NS(
            Setup=NS(
                GetCaseSelectedForOutput=lambda n: [n in self.selected, 0],
                GetComboSelectedForOutput=lambda n: [n in self.selected_combos, 0],
                DeselectAllCasesAndCombosForOutput=self._deselect,
                SetCaseSelectedForOutput=lambda n: self.selected.add(n) or 0,
                SetComboSelectedForOutput=lambda n: self.selected_combos.add(n) or 0,
            ),
            BaseReact=self._base_react,
            FrameForce=self._frame_force,
            ModalParticipatingMassRatios=lambda: [
                2, ("Modal",) * 2, ("Mode",) * 2, (1, 2), (0.5, 0.4), (0.7, 0.1), (0.1, 0.7),
                *[(0, 0)] * 10, 0,
            ],
            AssembledJointMass=lambda name, kind: [
                4, tuple(masses), tuple(m for _, m in masses.values()), *[(0,) * 4] * 5, 0,
            ],
        )
        self.DatabaseTables = NS(
            GetLoadCasesSelectedForDisplay=lambda: [len(self.table_cases), tuple(self.table_cases), 0],
            SetLoadCasesSelectedForDisplay=self._set_table_cases,
            GetTableForDisplayArray=self._table,
        )

    def _set_units(self, units):
        self.units = units
        return 0

    def _deselect(self):
        self.selected.clear()
        self.selected_combos.clear()
        return 0

    def _set_table_cases(self, cases):
        self.table_cases = list(cases)
        return [tuple(cases), 0]

    def _base_react(self):
        cases = [c for c in ("EQX", "EQY") if c in self.selected]
        fx = tuple(-self.storey_shear[c, "L1"][0] for c in cases)
        fy = tuple(-self.storey_shear[c, "L1"][1] for c in cases)
        return [len(cases), tuple(cases), (), (), fx, fy, *[()] * 7, 0]

    def _frame_force(self, name, kind):
        rows = []
        for case in ("EQX", "EQY"):
            # (station, storey) ordered along local axis 1, two elements per column
            order = [(0, "L1"), (4, "L1"), (4, "L2"), (8, "L2")]
            if name == "C2":
                order = [(0, "L2"), (4, "L2"), (4, "L1"), (8, "L1")]
            for station, storey in order:
                shear = self.column_shear[storey]
                gx, gy = (shear, 0) if case == "EQX" else (0, shear)
                if name == "C1":
                    v2, v3 = gx, gy
                else:  # force on the +1 face of a downward member is reversed
                    v2, v3 = -gy, gx
                rows.append((case, station, 1, v2, v3))
        n = len(rows)
        case, station, step, v2, v3 = zip(*rows)
        return [n, (name,) * n, station, ("e",) * n, station, case, ("",) * n, step,
                (-3_000,) * n, v2, v3, *[(0,) * n] * 3, 0]

    def _table(self, key, *_):
        fields = ("Story", "OutputCase", "CaseType", "StepType", "Location", "P", "VX", "VY")
        data = []
        for (case, storey), (vx, vy) in [*self.storey_shear.items(), *self.extra_rows]:
            for location in ("Top", "Bottom"):
                data += [storey, case, "", None, location, "0",
                         str(vx * self.table_scale), str(vy * self.table_scale)]
        return [1, fields, len(data) // len(fields), tuple(data), 0]
