#!/usr/bin/env python3
"""Check that a PDF can be read and has at least one page."""
import argparse
import os
import re
import subprocess
import sys
from pathlib import Path


PAGE_COUNT = re.compile(r"^Pages:\s+(\d+)\s*$", re.MULTILINE)


def validate_pdf(path: Path) -> list[str]:
    """Return validation errors for one PDF file."""
    try:
        result = subprocess.run(
            ["pdfinfo", str(path)],
            capture_output=True,
            text=True,
            timeout=60,
            env={**os.environ, "LC_ALL": "C"},
        )
    except FileNotFoundError:
        return ["pdfinfo is not available"]
    except subprocess.TimeoutExpired:
        return ["pdfinfo timed out after 60 seconds"]
    if result.returncode != 0:
        detail = (result.stderr or result.stdout).strip().splitlines()
        return [f"cannot read PDF: {detail[0] if detail else 'pdfinfo failed'}"]
    match = PAGE_COUNT.search(result.stdout)
    if match is None:
        return ["pdfinfo did not report a page count"]
    if int(match.group(1)) < 1:
        return ["PDF has no pages"]
    return []


def main() -> int:
    parser = argparse.ArgumentParser(description="Check PDF readability and page count")
    parser.add_argument("document", type=Path, help="PDF file to check")
    args = parser.parse_args()

    errors = validate_pdf(args.document)
    if errors:
        for error in errors:
            print(f"PDF validation: ERROR: {error}", file=sys.stderr)
        return 1
    print("PDF validation: OK")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
