"""Command-line entry point for SheetDrill (`python -m sheetdrill`)."""

from __future__ import annotations

import argparse
import logging
import sys
from pathlib import Path

from sheetdrill import APP_NAME, __version__
from sheetdrill.generator import generate_all
from sheetdrill.server import run_app


def _configure_logging(debug: bool, project_root: Path) -> None:
    log_dir = project_root / "logs"
    log_dir.mkdir(parents=True, exist_ok=True)
    level = logging.DEBUG if debug else logging.INFO
    handlers: list[logging.Handler] = [
        logging.FileHandler(log_dir / "sheetdrill.log", encoding="utf-8")
    ]
    if debug:
        handlers.append(logging.StreamHandler(sys.stderr))
    logging.basicConfig(
        level=level,
        format="%(asctime)s [%(levelname)s] %(name)s: %(message)s",
        handlers=handlers,
    )


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="sheetdrill",
        description=(
            "SheetDrill — Interactive spreadsheet practice simulator and automated grader "
            "aligned with Excel 365 Associate (MO-210) public exam objectives."
        ),
    )
    parser.add_argument(
        "--version",
        action="version",
        version=f"{APP_NAME} {__version__}",
    )
    parser.add_argument(
        "--port",
        type=int,
        default=0,
        help="Localhost port for the embedded API server (default: auto-select free port).",
    )
    parser.add_argument(
        "--no-browser",
        action="store_true",
        help="Start the local server without launching Microsoft Edge/Chrome automatically.",
    )
    parser.add_argument(
        "--generate-templates",
        action="store_true",
        help="Regenerate all starter workbooks and CSV/TXT source files, then exit.",
    )
    parser.add_argument(
        "--debug",
        action="store_true",
        help="Enable verbose debug logging to stderr and logs/sheetdrill.log.",
    )
    return parser


def main(argv: list[str] | None = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)
    project_root = Path(__file__).resolve().parents[2]
    _configure_logging(args.debug, project_root)

    if args.generate_templates:
        out_dir = generate_all(project_root / "assets" / "templates")
        print(f"Generated clean-room starter templates in: {out_dir}")
        return 0

    run_app(
        project_root=project_root,
        port=args.port,
        launch_browser=not args.no_browser,
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
