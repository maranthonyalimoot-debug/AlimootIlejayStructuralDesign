"""Sum column shears at a horizontal cut, in global X and Y.

Only valid for static cases: RSA column shears have lost their signs.
"""

from __future__ import annotations

from collections.abc import Iterable

from dual_system.etabs.client import EtabsError, Member, MemberForce

TOLERANCE = 0.01  # m


def crosses(member: Member, elevation: float) -> bool:
    """True if the member passes through a cut just above ``elevation``."""
    low, high = sorted((member.start[2], member.end[2]))
    return low <= elevation + TOLERANCE < high


def shear_at_cut(
    member: Member, forces: Iterable[MemberForce], case: str, elevation: float
) -> tuple[float, float]:
    """Global (X, Y) force at the cut, using one sign convention for all members.

    Local axis 1 may point up or down. Forces are taken on the face pointing up,
    so members drawn in opposite directions still add correctly.
    """
    rows = [force for force in forces if force.case == case]
    if not rows:
        raise EtabsError(f"No {case} forces for frame {member.name}.")
    if len({row.step for row in rows}) > 1:
        raise EtabsError(f"Case {case} has several steps. Use a single-step static case.")

    axes = member.axes
    up = 1 if axes[6] > 0 else -1
    distance_above_low_end = (elevation - min(member.start[2], member.end[2])) / abs(axes[6])
    length = sum((b - a) ** 2 for a, b in zip(member.start, member.end)) ** 0.5
    station = distance_above_low_end if up == 1 else length - distance_above_low_end

    # Two rows can share a station where elements meet: use the one above the cut.
    nearest = min(abs(row.station - station) for row in rows)
    matches = [r for r in rows if abs(r.station - station) <= nearest + 1e-6]
    row = matches[-1] if up == 1 else matches[0]

    x = axes[0] * row.p + axes[1] * row.v2 + axes[2] * row.v3
    y = axes[3] * row.p + axes[4] * row.v2 + axes[5] * row.v3
    return up * x, up * y
