"""Command line: ``dual-system project.json`` or ``dual-system --list``."""

from __future__ import annotations

import argparse
import sys
from collections.abc import Sequence
from pathlib import Path

from dual_system.analysis import analyse_project
from dual_system.etabs.client import COMError, EtabsClient, EtabsError, connect
from dual_system.models import InputError
from dual_system.project import load_project
from dual_system.report import format_report


def main(argv: Sequence[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        prog="dual-system",
        description="Check a dual system using the model open in ETABS.",
    )
    parser.add_argument("project", nargs="?", type=Path, help="project settings (JSON)")
    parser.add_argument("--list", action="store_true", help="show names used in the model")
    parser.add_argument("--output", type=Path, help="also save the report to this file")
    args = parser.parse_args(argv)
    if not args.list and args.project is None:
        parser.error("give a project file, or use --list")

    try:
        if args.list:
            print(_model_names(connect()))
            return 0
        project = load_project(args.project)
        report = format_report(analyse_project(connect(), project))
        print(report)
        if args.output:
            args.output.write_text(report, encoding="utf-8")
        return 0
    except COMError as error:
        print(f"ERROR: ETABS stopped responding or refused a call: {error}", file=sys.stderr)
        return 1
    except (InputError, EtabsError, OSError) as error:
        print(f"ERROR: {error}", file=sys.stderr)
        return 1


def _model_names(client: EtabsClient) -> str:
    return "\n".join(
        [
            f"Model: {client.model_path()}",
            f"Load cases: {', '.join(client.case_names())}",
            f"Groups: {', '.join(client.group_names())}",
            f"Storeys, bottom to top: {', '.join(s.name for s in client.storeys())}",
        ]
    )


if __name__ == "__main__":
    sys.exit(main())
