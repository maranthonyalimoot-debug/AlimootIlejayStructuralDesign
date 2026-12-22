"""NSCP 2015 Section 208 rules (based on UBC 1997).

Every code number used by the program lives in this file. The rules were
written from memory of the code: check each against the printed NSCP before
using results on a project. UBC 1997 clause numbers are given for reference.
"""

from __future__ import annotations

from dual_system.models import (
    SeismicParameters,
    Spectrum,
    StaticBaseShear,
    require_positive,
)

# Dual system: frames independently resist 25% of design base shear (UBC 1629.6.5).
DUAL_FRAME_MIN_SHARE = 0.25

# Minimum RSA base shear / static base shear (UBC 1631.5.4).
RSA_RATIO_REGULAR_CODE_SPECTRUM = 0.90
RSA_RATIO_REGULAR_SITE_SPECIFIC = 0.80
RSA_RATIO_IRREGULAR = 1.00

ZONE_4_FACTOR = 0.4
PERIOD_CAP_ZONE_4 = 1.3
PERIOD_CAP_OTHER = 1.4


def approximate_period(ct: float, height: float) -> float:
    """Method A period: TA = Ct * hn^(3/4), hn in metres (UBC 1630.2.2)."""
    require_positive("Ct", ct)
    require_positive("Building height", height)
    return ct * height**0.75


def design_period(method_a: float, method_b: float, zone_factor: float) -> float:
    """Period for design forces: the Method B period, capped at 1.3 or 1.4 TA."""
    require_positive("Method A period", method_a)
    require_positive("Method B period", method_b)
    cap = PERIOD_CAP_ZONE_4 if zone_factor == ZONE_4_FACTOR else PERIOD_CAP_OTHER
    return min(method_b, cap * method_a)


def static_base_shear(
    p: SeismicParameters, period: float, *, for_drift: bool = False
) -> StaticBaseShear:
    """Static base shear with its upper and lower limits (UBC 1630.2.1).

    For drift, the 0.11 Ca I W minimum is waived and the caller may pass the
    uncapped Method B period (UBC 1630.10.3). The Zone 4 minimum still applies.
    """
    require_positive("Period", period)
    basic = p.cv * p.importance * p.weight / (p.r * period)
    maximum = 2.5 * p.ca * p.importance * p.weight / p.r
    minimum = 0.0 if for_drift else 0.11 * p.ca * p.importance * p.weight
    zone4_minimum = (
        0.8 * p.zone_factor * p.nv * p.importance * p.weight / p.r
        if p.zone_factor == ZONE_4_FACTOR
        else 0.0
    )

    value, governing = basic, "Cv I W / (R T)"
    if value > maximum:
        value, governing = maximum, "maximum: 2.5 Ca I W / R"
    if value < minimum:
        value, governing = minimum, "minimum: 0.11 Ca I W"
    if value < zone4_minimum:
        value, governing = zone4_minimum, "Zone 4 minimum: 0.8 Z Nv I W / R"
    return StaticBaseShear(
        period, basic, maximum, minimum, zone4_minimum, value, governing
    )


def rsa_minimum_ratio(is_regular: bool, spectrum: Spectrum) -> float:
    """Fraction of the static base shear that the RSA must reach."""
    if not is_regular:
        return RSA_RATIO_IRREGULAR
    if spectrum is Spectrum.SITE_SPECIFIC:
        return RSA_RATIO_REGULAR_SITE_SPECIFIC
    return RSA_RATIO_REGULAR_CODE_SPECTRUM
