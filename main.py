"""
Main entry point for Excel table extraction via Azure AI Content Understanding.

Usage:
    python main.py
    python main.py --sample medium
    python main.py --file sample_large.xlsx
    python main.py --generate-samples
"""

import argparse
import zipfile
from pathlib import Path

from extract_tables import EXCEL_SUFFIXES, extract_tables
from generate_samples import create_large, create_medium, create_small


SAMPLE_BUILDERS = {
    "small":  ("sample_small.xlsx",  create_small),
    "medium": ("sample_medium.xlsx", create_medium),
    "large":  ("sample_large.xlsx",  create_large),
}

SAMPLE_FILES = {
    filename: sample_name for sample_name, (filename, _) in SAMPLE_BUILDERS.items()
}


def ensure_sample_file(sample_name: str) -> str:
    filename, builder = SAMPLE_BUILDERS[sample_name]
    path = Path(filename)
    if not path.exists() or not zipfile.is_zipfile(path):
        reason = "missing" if not path.exists() else "invalid"
        print(f"Sample file {filename} is {reason}. Generating it now...")
        builder(filename)
    return filename


def generate_all_samples() -> None:
    for filename, builder in SAMPLE_BUILDERS.values():
        builder(filename)


def resolve_target_file(file_arg: str) -> str:
    path = Path(file_arg)
    sample_name = SAMPLE_FILES.get(path.name)
    if sample_name:
        return ensure_sample_file(sample_name)

    if not path.exists():
        raise FileNotFoundError(f"File not found: {file_arg}")

    if path.suffix.lower() not in EXCEL_SUFFIXES:
        raise ValueError(
            f"Only Excel files are supported ({', '.join(sorted(EXCEL_SUFFIXES))}). "
            f"Got: {path.suffix or '(none)'}"
        )

    if not zipfile.is_zipfile(path):
        raise ValueError(f"Invalid Excel file: {file_arg}")

    return file_arg


def main() -> int:
    parser = argparse.ArgumentParser(
        description=(
            "Generate sample Excel files and extract tables from a local .xlsx/.xlsm "
            "file using Azure AI Content Understanding."
        )
    )
    parser.add_argument(
        "--file",
        help="Path to a local Excel file to extract tables from.",
    )
    parser.add_argument(
        "--sample",
        choices=sorted(SAMPLE_BUILDERS.keys()),
        help="Run one of the built-in sample workbooks.",
    )
    parser.add_argument(
        "--generate-samples",
        action="store_true",
        help="Generate or refresh all sample workbooks before running.",
    )
    parser.add_argument(
        "--debug",
        action="store_true",
        help="Print response summary and dump the raw analyzer JSON next to the input.",
    )

    args = parser.parse_args()

    if args.file and args.sample:
        parser.error("Use either --file or --sample, not both.")

    if args.generate_samples:
        print("Generating sample workbooks...")
        generate_all_samples()

    try:
        if args.file:
            target_file = resolve_target_file(args.file)
        else:
            target_sample = args.sample or "small"
            target_file = ensure_sample_file(target_sample)
    except (FileNotFoundError, ValueError) as exc:
        parser.exit(status=1, message=f"ERROR: {exc}\n")

    print(f"Running extraction for: {target_file}")
    extract_tables(target_file, debug=args.debug)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
