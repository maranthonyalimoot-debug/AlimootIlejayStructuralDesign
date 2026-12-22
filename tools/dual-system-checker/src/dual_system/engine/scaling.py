"""Step 1: scale the RSA of the whole building to the required base shear."""

from __future__ import annotations

from dual_system.models import GlobalScaling, require_positive


def scale_rsa(
    rsa_base_shear: float,
    static_force_shear: float,
    static_drift_shear: float,
    required_ratio: float,
) -> GlobalScaling:
    """Return separate factors for forces and drift.

    Neither factor drops below 1, because the design shear may not be less
    than the elastic response divided by R.
    """
    require_positive("RSA base shear", rsa_base_shear)
    require_positive("Static base shear for forces", static_force_shear)
    require_positive("Static base shear for drift", static_drift_shear)
    require_positive("Required ratio", required_ratio)

    required_force = required_ratio * static_force_shear
    required_drift = required_ratio * static_drift_shear
    force_factor = max(1.0, required_force / rsa_base_shear)
    return GlobalScaling(
        rsa_base_shear=rsa_base_shear,
        required_ratio=required_ratio,
        required_force_shear=required_force,
        required_drift_shear=required_drift,
        force_factor=force_factor,
        drift_factor=max(1.0, required_drift / rsa_base_shear),
        design_base_shear=force_factor * rsa_base_shear,
    )
