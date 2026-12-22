import json
from pathlib import Path

import pytest
from fake_etabs import FakeSapModel

from dual_system import cli
from dual_system.analysis import analyse_project
from dual_system.etabs.client import COMError, EtabsClient, EtabsError
from dual_system.models import InputError
from dual_system.project import load_project, parse_project
from dual_system.report import format_report

EXAMPLE = Path(__file__).parents[1] / "examples" / "project.json"


@pytest.fixture
def model():
    return FakeSapModel()


def settings(**changes):
    return parse_project(json.loads(EXAMPLE.read_text()) | changes)


def run(model, **changes):
    return analyse_project(EtabsClient(model), settings(**changes))


def test_full_run_matches_hand_calculation(model):
    analysis = run(model)
    # Masses above the base: 10,000 t x 9.80665
    assert analysis.weight == pytest.approx(98_066.5)
    assert analysis.height == 8
    # TA = 0.0488 x 8^0.75 = 0.2321; T = min(0.5, 1.3 TA) = 0.3018
    # Cv I W/(R T) exceeds the maximum: 2.5 x 0.44 x 98066.5 / 8.5 = 12,691
    x = analysis.directions[0]
    assert x.force_shear.value == pytest.approx(12_690.96, abs=0.1)
    factor = 12_690.96 / 8_000
    assert x.result.wall_force_factor == pytest.approx(factor, rel=1e-5)
    # Frames carry 2 x 750 of 10,000 at L1 and 2 x 1,000 of 5,000 at L2
    top, bottom = x.result.storeys
    assert (top.name, bottom.name) == ("L2", "L1")
    assert top.frame_percent == pytest.approx(40)
    assert bottom.frame_percent == pytest.approx(15)
    assert bottom.k == pytest.approx(25 / 15)
    assert x.result.frame_force_factor == pytest.approx(factor * 25 / 15, rel=1e-5)


def test_directions_use_their_own_shears_and_periods(model):
    x, y = run(model).directions
    assert (x.method_b_period, y.method_b_period) == (0.5, 0.4)
    assert y.result.storeys[-1].frame_percent == pytest.approx(15)


def test_etabs_settings_are_restored(model):
    run(model)
    assert model.units == 5
    assert model.selected == {"Dead"}
    assert model.selected_combos == {"COMB1"}
    assert model.table_cases == ["Dead"]


def test_etabs_settings_are_restored_after_an_error(model):
    model.table_scale = 1_000
    with pytest.raises(EtabsError, match="units"):
        run(model)
    assert model.units == 5
    assert model.selected == {"Dead"}


def test_unfinished_analysis_is_rejected(model):
    model.status["RSX"] = 1
    with pytest.raises(EtabsError, match="Run the analysis.*RSX"):
        run(model)


def test_unknown_names_are_rejected(model):
    with pytest.raises(EtabsError, match="not found.*Mode9"):
        run(model, modal_case="Mode9")
    with pytest.raises(EtabsError, match="Group 'X'"):
        run(model, frame_column_group="X")
    with pytest.raises(InputError, match="Roof"):
        run(model, exclude_storeys=["Roof"])


def test_multi_step_case_is_rejected(model):
    model.extra_rows = [(("EQX", "L1"), (-9_000, 0))]
    with pytest.raises(EtabsError, match="several results"):
        run(model)


def test_reversed_frame_shear_needs_review(model):
    model.column_shear["L2"] = -100
    with pytest.raises(EtabsError, match="L2.*acts against"):
        run(model)
    analysis = run(model, exclude_storeys=["L2"])
    assert analysis.excluded_storeys == ("L2",)
    assert "NOT CHECKED: L2" in format_report(analysis)


def test_storeys_below_the_base_are_left_out(model):
    analysis = run(model, base_storey="L2")
    assert analysis.height == 4
    assert analysis.weight == pytest.approx(4_000 * 9.80665)
    assert analysis.directions[0].result.scaling.rsa_base_shear == 4_000


def test_mismatch_warnings(model):
    model.spectrum_factor *= 1.25
    warnings = run(model).directions[0].warnings
    assert any("Static base shear differs" in w for w in warnings)
    assert any("scale factor" in w for w in warnings)
    model.spectrum_factor /= 1.25
    assert not run(model, weight=77_272).directions[0].warnings  # gives V = 10,000 kN


@pytest.mark.parametrize(
    ("change", "message"),
    [
        ({"typo": 1}, "Unknown setting"),
        ({"ca": "0.44"}, "ca must be a number"),
        ({"basis": "roof"}, "basis must be one of: storey, base"),
        ({"directions": {}}, "directions"),
        ({"directions": {"X": {"rsa_case": "RSX"}}}, "Missing setting in direction X"),
    ],
)
def test_bad_settings_are_rejected(change, message):
    with pytest.raises(InputError, match=message):
        settings(**change)


def test_command_line(model, monkeypatch, capsys, tmp_path):
    monkeypatch.setattr(cli, "connect", lambda: EtabsClient(model))
    report = tmp_path / "report.txt"
    assert cli.main([str(EXAMPLE), "--output", str(report)]) == 0
    assert "Moment frames" in report.read_text()
    assert cli.main(["--list"]) == 0
    assert "MOMENT FRAMES" in capsys.readouterr().out
    assert cli.main([str(tmp_path / "none.json")]) == 1
    assert "Cannot open" in capsys.readouterr().err


def test_com_errors_are_reported(monkeypatch, capsys):
    def fail():
        raise COMError(-1, "call failed", None)

    monkeypatch.setattr(cli, "connect", fail)
    assert cli.main(["--list"]) == 1
    assert "refused a call" in capsys.readouterr().err


def test_example_project_loads():
    assert load_project(EXAMPLE).frame_column_group == "MOMENT FRAMES"
