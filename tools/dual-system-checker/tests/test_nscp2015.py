"""Expected values are hand calculations, written out beside each case."""

import pytest

from dual_system.codes import nscp2015 as code
from dual_system.models import InputError, SeismicParameters, Spectrum


def params(**changes):
    values = dict(
        zone_factor=0.4, ca=0.44, cv=0.64, nv=1.0, importance=1.0, r=8.5, weight=100_000
    )
    return SeismicParameters(**(values | changes))


@pytest.mark.parametrize(
    ("period", "expected", "governing"),
    [
        (1.0, 7529.41, "Cv I W"),  # 0.64 * 100000 / 8.5
        (0.3, 12941.18, "maximum"),  # 2.5 * 0.44 * 100000 / 8.5
        (3.0, 4840.00, "minimum: 0.11"),  # 0.11 * 0.44 * 100000
    ],
)
def test_static_base_shear(period, expected, governing):
    result = code.static_base_shear(params(), period)
    assert result.value == pytest.approx(expected, abs=0.01)
    assert result.governing.startswith(governing)


def test_zone_4_minimum_governs_near_source():
    # 0.8 * 0.4 * 1.6 * 100000 / 8.5 = 6023.53
    result = code.static_base_shear(params(nv=1.6), 3.0)
    assert result.value == pytest.approx(6023.53, abs=0.01)
    assert result.governing.startswith("Zone 4")


def test_zone_2_has_no_zone_4_minimum():
    assert code.static_base_shear(params(zone_factor=0.2), 3.0).zone4_minimum == 0


def test_drift_waives_011_minimum_but_keeps_zone_4_minimum():
    # 0.8 * 0.4 * 1.0 * 100000 / 8.5 = 3764.71
    result = code.static_base_shear(params(), 3.0, for_drift=True)
    assert result.value == pytest.approx(3764.71, abs=0.01)


def test_period_and_caps():
    assert code.approximate_period(0.0731, 81) == pytest.approx(0.0731 * 27)
    assert code.design_period(1.0, 2.0, 0.4) == pytest.approx(1.3)
    assert code.design_period(1.0, 2.0, 0.2) == pytest.approx(1.4)
    assert code.design_period(1.0, 0.9, 0.4) == pytest.approx(0.9)


def test_rsa_ratios():
    assert code.rsa_minimum_ratio(True, Spectrum.CODE) == 0.90
    assert code.rsa_minimum_ratio(True, Spectrum.SITE_SPECIFIC) == 0.80
    assert code.rsa_minimum_ratio(False, Spectrum.SITE_SPECIFIC) == 1.00


@pytest.mark.parametrize("bad", [{"weight": 0}, {"r": -1}, {"zone_factor": 0.3}])
def test_bad_parameters_are_rejected(bad):
    with pytest.raises(InputError):
        params(**bad)
