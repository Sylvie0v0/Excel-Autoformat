#!/usr/bin/env python3

from __future__ import annotations

import argparse
import sys
from pathlib import Path


def convert_file(source: Path, output: Path | None = None) -> Path:
    if not source.is_file():
        raise FileNotFoundError(f"Source file not found: {source}")

    destination = output if output is not None else source.with_suffix(".txt")
    destination.parent.mkdir(parents=True, exist_ok=True)
    destination.write_text(source.read_text(encoding="utf-8"), encoding="utf-8")
    return destination


def main() -> int:
    root = Path(__file__).resolve().parent.parent
    default_source = root / "excel-autoformat.ts"

    parser = argparse.ArgumentParser(
        description="Convert a TypeScript file to a text file."
    )
    parser.add_argument(
        "source",
        nargs="?",
        type=Path,
        default=default_source,
        help="TypeScript source file",
    )
    parser.add_argument(
        "-o",
        "--output",
        type=Path,
        help="Destination text file",
    )
    args = parser.parse_args()

    source = args.source.resolve()
    output = args.output.resolve() if args.output is not None else None

    if source.suffix.lower() != ".ts":
        print(f"Source must be a .ts file: {source}", file=sys.stderr)
        return 1

    try:
        destination = convert_file(source, output)
    except (OSError, UnicodeDecodeError) as error:
        print(str(error), file=sys.stderr)
        return 1

    print(f"{source} -> {destination}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
