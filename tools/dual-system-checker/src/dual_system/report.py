"""Plain text report."""

from __future__ import annotations

from dual_system.analysis import DirectionAnalysis, ProjectAnalysis


def format_report(analysis: ProjectAnalysis) -> str:
    lines = [
        "DUAL SYSTEM CHECK - NSCP 2015",
        f"Model: {analysis.model_path}",
        f"Height hn = {analysis.height:.2f} m, W = {analysis.weight:,.0f} kN, "
        f"Method A period = {analysis.method_a_period:.3f} s",
    ]
    if analysis.excluded_storeys:
        lines.append(f"NOT CHECKED: {', '.join(analysis.excluded_storeys)}")
    for direction in analysis.directions:
        lines += ["", *_direction_lines(direction)]
    return "\n".join(lines) + "\n"


def _direction_lines(d: DirectionAnalysis) -> list[str]:
    result, scaling = d.result, d.result.scaling
    lines = [
        f"DIRECTION {result.direction}  (RSA: {d.rsa_case}, static: {d.static_case})",
        f"  Period: Method B {d.method_b_period:.3f} s, used for forces "
        f"{d.force_shear.period:.3f} s",
        f"  Static V, forces: {d.force_shear.value:,.0f} kN ({d.force_shear.governing})",
        f"  Static V, drift:  {d.drift_shear.value:,.0f} kN ({d.drift_shear.governing})",
        f"  Static V, ETABS:  {d.etabs_static_shear:,.0f} kN",
        f"  RSA V: {scaling.rsa_base_shear:,.0f} kN, required "
        f"{scaling.required_ratio:.0%} of static = {scaling.required_force_shear:,.0f} kN",
        f"  Check: {result.basis.value}",
        "",
        f"  {'Storey':<14}{'V design':>10}{'V frame':>10}{'Share %':>9}{'Required':>10}{'k':>8}",
    ]
    lines += [
        f"  {s.name:<14}{s.design_shear:>10,.0f}{s.frame_shear:>10,.0f}"
        f"{s.frame_percent:>9.1f}{s.required_frame_shear:>10,.0f}{s.k:>8.3f}"
        f"{'  amplify' if s.needs_amplification else ''}"
        for s in result.storeys
    ]
    lines += [
        "",
        "  Multiply RSA results by:",
        f"    Walls              {result.wall_force_factor:.3f}",
        f"    Moment frames      {result.frame_force_factor:.3f}  (SF x max k)",
        f"    Drift              {result.drift_factor:.3f}  (no k)",
    ]
    return lines + [f"  WARNING: {warning}" for warning in d.warnings]
