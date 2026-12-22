import pytest

from dual_system.engine.dual import check_frame_only_model, check_full_model
from dual_system.engine.scaling import scale_rsa
from dual_system.models import (
    FrameOnlyStorey,
    FrameShearSource,
    InputError,
    ShearBasis,
    StoreyInput,
)


@pytest.fixture
def scaling():
    return scale_rsa(8_000, 10_000, 9_000, required_ratio=1.0)


def test_planning_example(scaling):
    result = check_full_model("X", scaling, [StoreyInput.from_rsa("L1", 8_000, 1_200)])
    storey = result.storeys[0]
    assert scaling.force_factor == pytest.approx(1.25)
    assert storey.frame_shear == pytest.approx(1_500)
    assert storey.frame_percent == pytest.approx(15)
    assert storey.required_frame_shear == pytest.approx(2_500)
    assert storey.k == pytest.approx(5 / 3)
    assert result.wall_force_factor == pytest.approx(1.25)
    assert result.frame_force_factor == pytest.approx(1.25 * 5 / 3)
    assert result.warnings == ()


def test_k_never_changes_drift(scaling):
    weak = check_full_model("X", scaling, [StoreyInput.from_rsa("L1", 8_000, 400)])
    strong = check_full_model("X", scaling, [StoreyInput.from_rsa("L1", 8_000, 4_000)])
    assert weak.max_k > strong.max_k
    assert weak.drift_factor == strong.drift_factor == pytest.approx(9_000 / 8_000)


def test_rsa_is_not_scaled_down():
    result = scale_rsa(12_000, 10_000, 9_000, required_ratio=0.9)
    assert result.force_factor == result.drift_factor == 1
    assert result.design_base_shear == 12_000


def test_exactly_25_percent_passes(scaling):
    result = check_full_model("X", scaling, [StoreyInput.from_rsa("L1", 8_000, 2_000)])
    assert not result.storeys[0].needs_amplification


def test_basis_only_matters_above_the_base(scaling):
    storeys = [
        StoreyInput.from_rsa("L2", 4_000, 1_600),
        StoreyInput.from_rsa("L1", 8_000, 1_200),
    ]
    by_storey = check_full_model("X", scaling, storeys, ShearBasis.STOREY)
    by_base = check_full_model("X", scaling, storeys, ShearBasis.BASE)
    assert by_storey.storeys[0].k == 1  # 2000 kN provided, 1250 required
    assert by_base.storeys[0].k == pytest.approx(1.25)  # 2500 required
    assert by_storey.storeys[1].k == by_base.storeys[1].k


def test_static_case_share_is_applied_to_rsa_shear(scaling):
    storey = StoreyInput.from_static_case("L1", 8_000, 10_000, 1_500)
    result = check_full_model("X", scaling, [storey])
    assert result.storeys[0].frame_shear == pytest.approx(1_500)


def test_frame_only_model(scaling):
    result = check_frame_only_model("X", scaling, [FrameOnlyStorey("L1", 8_000, 2_000)])
    assert result.storeys[0].required_frame_shear == pytest.approx(2_500)
    assert result.max_k == pytest.approx(1.25)


@pytest.mark.parametrize(
    ("storey", "message"),
    [
        (
            StoreyInput.from_rsa("L1", 8_000, 2_500, FrameShearSource.SUMMED_RSA_COLUMNS),
            "unconservative",
        ),
        (StoreyInput.from_rsa("L1", 8_000, 9_000), "exceeds"),
        (StoreyInput.from_rsa("L1", 5_000, 2_500), "does not match"),
    ],
)
def test_warnings(scaling, storey, message):
    result = check_full_model("X", scaling, [storey])
    assert len(result.warnings) == 1
    assert message in result.warnings[0]


def test_bad_storeys_are_rejected(scaling):
    with pytest.raises(InputError):
        check_full_model("X", scaling, [])
    with pytest.raises(InputError, match="Repeated: L1"):
        check_full_model("X", scaling, [StoreyInput.from_rsa("L1", 8_000, 2_000)] * 2)
    with pytest.raises(InputError):
        StoreyInput.from_rsa("L1", 8_000, float("nan"))
