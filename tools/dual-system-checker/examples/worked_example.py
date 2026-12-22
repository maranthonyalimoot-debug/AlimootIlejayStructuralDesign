"""Irregular building from the planning discussion, plus one upper storey.

Run from the tool folder after ``pip install -e .``:
    python examples/worked_example.py
"""

from dual_system.codes.nscp2015 import rsa_minimum_ratio
from dual_system.engine.dual import check_full_model
from dual_system.engine.scaling import scale_rsa
from dual_system.models import Spectrum, StoreyInput

scaling = scale_rsa(
    rsa_base_shear=8_000,
    static_force_shear=10_000,
    static_drift_shear=9_000,
    required_ratio=rsa_minimum_ratio(is_regular=False, spectrum=Spectrum.CODE),
)
result = check_full_model(
    "X",
    scaling,
    [
        StoreyInput.from_rsa("Level 2", rsa_shear=4_000, frame_shear=1_600),
        StoreyInput.from_rsa("Level 1", rsa_shear=8_000, frame_shear=1_200),
    ],
)

print(f"Direction {result.direction}, {result.basis.value}")
print(f"Design base shear: {scaling.design_base_shear:,.0f} kN\n")
print(f"{'Storey':<10}{'V design':>10}{'V frame':>10}{'Share %':>10}{'Required':>10}{'k':>8}")
for s in result.storeys:
    print(
        f"{s.name:<10}{s.design_shear:>10,.0f}{s.frame_shear:>10,.0f}"
        f"{s.frame_percent:>10.1f}{s.required_frame_shear:>10,.0f}{s.k:>8.3f}"
    )
print(f"\nWall force factor  (SF):         {result.wall_force_factor:.3f}")
print(f"Frame force factor (SF x max k): {result.frame_force_factor:.3f}")
print(f"Drift factor       (no k):       {result.drift_factor:.3f}")
for warning in result.warnings:
    print(f"WARNING: {warning}")
