# /// script
# requires-python = ">=3.10"
# dependencies = ["defusedxml", "lxml"]
# ///

"""
Command line tool to validate Office document XML files against XSD schemas and tracked changes.

Usage:
    python validate.py <path> [--original <original_file>] [--auto-repair] [--author NAME]

The first argument can be either:
- An unpacked directory containing the Office document XML files
- A packed Office file (.docx/.pptx/.xlsx) which will be unpacked to a temp directory

Auto-repair fixes:
- paraId/durableId values that exceed OOXML limits
- Missing xml:space="preserve" on w:t elements with whitespace
"""

import argparse
import sys
import tempfile
import zipfile
from pathlib import Path

from validators import DOCXSchemaValidator, RedliningValidator


def _run_validators(unpacked_dir: Path, original_file: Path | None, args) -> int:
    validators = [
        DOCXSchemaValidator(unpacked_dir, original_file, verbose=args.verbose),
    ]
    if original_file:
        validators.append(
            RedliningValidator(
                unpacked_dir, original_file, verbose=args.verbose, author=args.author
            )
        )

    if args.auto_repair:
        total_repairs = sum(v.repair() for v in validators)
        if total_repairs:
            print(f"Auto-repaired {total_repairs} issue(s)")

    success = all(v.validate() for v in validators)

    if success:
        print("All validations PASSED!")

    return 0 if success else 1


def main():
    parser = argparse.ArgumentParser(description="Validate Office document XML files")
    parser.add_argument(
        "path",
        help="Path to unpacked directory or packed Office file (.docx/.pptx/.xlsx)",
    )
    parser.add_argument(
        "--original",
        required=False,
        default=None,
        help="Path to original file (.docx/.pptx/.xlsx). If omitted, all XSD errors are reported and redlining validation is skipped.",
    )
    parser.add_argument(
        "-v",
        "--verbose",
        action="store_true",
        help="Enable verbose output",
    )
    parser.add_argument(
        "--auto-repair",
        action="store_true",
        help="Automatically repair common issues (hex IDs, whitespace preservation)",
    )
    parser.add_argument(
        "--author",
        default="Claude",
        help="Author name for redlining validation (default: Claude)",
    )
    args = parser.parse_args()

    path = Path(args.path)
    assert path.exists(), f"Error: {path} does not exist"

    original_file = None
    if args.original:
        original_file = Path(args.original)
        assert original_file.is_file(), f"Error: {original_file} is not a file"
        assert original_file.suffix.lower() in [".docx", ".pptx", ".xlsx"], (
            f"Error: {original_file} must be a .docx, .pptx, or .xlsx file"
        )

    file_extension = (original_file or path).suffix.lower()
    if not file_extension and path.is_dir():
        if (path / "word").is_dir():
            file_extension = ".docx"
        elif (path / "ppt").is_dir():
            file_extension = ".pptx"
        elif (path / "xl").is_dir():
            file_extension = ".xlsx"

    if file_extension in {".pptx", ".xlsx"}:
        print(
            f"Error: Validation not supported for file type {file_extension}. Only .docx validation is supported.",
            file=sys.stderr,
        )
        sys.exit(1)

    if file_extension != ".docx":
        print(
            f"Error: Cannot determine .docx file type from {path}. Use --original or provide a .docx file or unpacked directory.",
            file=sys.stderr,
        )
        sys.exit(1)

    if path.is_file():
        if path.suffix.lower() != ".docx":
            print(
                f"Error: Validation not supported for file type {path.suffix.lower()}. Only .docx validation is supported.",
                file=sys.stderr,
            )
            sys.exit(1)
        with tempfile.TemporaryDirectory() as temp_dir:
            with zipfile.ZipFile(path, "r") as zf:
                zf.extractall(temp_dir)
            exit_code = _run_validators(Path(temp_dir), original_file, args)
        sys.exit(exit_code)
    else:
        assert path.is_dir(), f"Error: {path} is not a directory or Office file"
        exit_code = _run_validators(path, original_file, args)
        sys.exit(exit_code)


if __name__ == "__main__":
    main()
