#!/usr/bin/env python3
from __future__ import annotations

import argparse
import re
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path


DEFAULT_SUFFIX = "_descubierto"
DEFAULT_UPPER_BAND_Y = 235.0

# The replacements keep the same byte length so the temporary decompressed PDF
# stays valid before mutool rewrites it.
TEXT_REPLACEMENTS = (
    (b"0.91374 0.91374 0.95294 rg", b"0.15000 0.15000 0.52500 rg"),
    (b"0.91374 0.91374 0.95294 RG", b"0.15000 0.15000 0.52500 RG"),
    (b"0.84 0.84 0.94 rg", b"0.20 0.20 0.70 rg"),
    (b"0.84 0.84 0.94 RG", b"0.20 0.20 0.70 RG"),
    (b"0.68 0.68 0.88 rg", b"0.20 0.20 0.70 rg"),
    (b"0.68 0.68 0.88 RG", b"0.20 0.20 0.70 RG"),
    (b"0.54999 0.54999 0.67499 rg", b"0.09999 0.09999 0.34999 rg"),
    (b"0.54999 0.54999 0.67499 RG", b"0.09999 0.09999 0.34999 RG"),
    (b"0.8 g", b"0.0 g"),
    (b"0.8 G", b"0.0 G"),
)

STREAM_RE = re.compile(rb"(stream\r?\n)(.*?)(\r?\nendstream)", re.DOTALL)
NUMBER_RE = rb"[-+]?(?:\d+(?:\.\d*)?|\.\d+)"
TD_RE = re.compile(rb"(" + NUMBER_RE + rb")\s+(" + NUMBER_RE + rb")\s+T[dD](?:\s|$)")
TM_RE = re.compile(
    rb"(" + NUMBER_RE + rb")\s+(" + NUMBER_RE + rb")\s+(" + NUMBER_RE + rb")\s+("
    + NUMBER_RE
    + rb")\s+("
    + NUMBER_RE
    + rb")\s+("
    + NUMBER_RE
    + rb")\s+Tm(?:\s|$)"
)


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description=(
            "Create uncovered copies of Beamer-style PDFs by restoring covered text "
            "colors while keeping the originals untouched."
        )
    )
    parser.add_argument(
        "--directory",
        type=Path,
        default=Path(__file__).resolve().parent,
        help="Directory that contains the PDFs to process. Defaults to this script directory.",
    )
    parser.add_argument(
        "--suffix",
        default=DEFAULT_SUFFIX,
        help=f"Suffix added before .pdf in generated files. Default: {DEFAULT_SUFFIX}",
    )
    parser.add_argument(
        "--upper-band-y",
        type=float,
        default=DEFAULT_UPPER_BAND_Y,
        help=(
            "Skip color restoration for text above this local Y coordinate so the dark "
            "header navigation stays intact."
        ),
    )
    parser.add_argument(
        "--overwrite",
        action="store_true",
        help="Overwrite generated PDFs if they already exist.",
    )
    return parser.parse_args()


def run_mutool(*args: str | Path) -> None:
    cmd = ["mutool", *map(str, args)]
    subprocess.run(cmd, check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)


def reveal_stream(stream_bytes: bytes, upper_band_y: float) -> tuple[bytes, int]:
    if b"BT" not in stream_bytes:
        return stream_bytes, 0

    in_text = False
    current_x: float | None = None
    current_y: float | None = None
    changed_lines = 0
    result: list[bytes] = []

    for line in stream_bytes.splitlines(keepends=True):
        stripped = line.strip()

        if stripped == b"BT":
            in_text = True
            current_x = 0.0
            current_y = 0.0
            result.append(line)
            continue

        if stripped == b"ET":
            in_text = False
            current_x = None
            current_y = None
            result.append(line)
            continue

        if in_text:
            match = TM_RE.search(line)
            if match:
                current_x = float(match.group(5))
                current_y = float(match.group(6))
            else:
                match = TD_RE.search(line)
                if match:
                    dx = float(match.group(1))
                    dy = float(match.group(2))
                    current_x = (0.0 if current_x is None else current_x) + dx
                    current_y = (0.0 if current_y is None else current_y) + dy

            if current_y is not None and current_y < upper_band_y:
                original_line = line
                for old, new in TEXT_REPLACEMENTS:
                    line = line.replace(old, new)
                if line != original_line:
                    changed_lines += 1

        result.append(line)

    return b"".join(result), changed_lines


def transform_pdf(input_path: Path, output_path: Path, upper_band_y: float) -> int:
    total_changed_lines = 0

    def replace_stream(match: re.Match[bytes]) -> bytes:
        nonlocal total_changed_lines
        updated_stream, changed_lines = reveal_stream(match.group(2), upper_band_y)
        total_changed_lines += changed_lines
        return match.group(1) + updated_stream + match.group(3)

    with tempfile.TemporaryDirectory(prefix="reveal_pdf_") as tmpdir_name:
        tmpdir = Path(tmpdir_name)
        decompressed_pdf = tmpdir / "decompressed.pdf"
        modified_pdf = tmpdir / "modified.pdf"

        run_mutool("clean", "-d", input_path, decompressed_pdf)

        pdf_bytes = decompressed_pdf.read_bytes()
        updated_bytes = STREAM_RE.sub(replace_stream, pdf_bytes)
        modified_pdf.write_bytes(updated_bytes)

        run_mutool("clean", modified_pdf, output_path)

    return total_changed_lines


def iter_input_pdfs(directory: Path, suffix: str) -> list[Path]:
    pdfs = []
    for path in sorted(directory.glob("*.pdf")):
        if path.stem.endswith(suffix):
            continue
        pdfs.append(path)
    return pdfs


def build_output_path(input_path: Path, suffix: str) -> Path:
    return input_path.with_name(f"{input_path.stem}{suffix}{input_path.suffix}")


def main() -> int:
    args = parse_args()

    if shutil.which("mutool") is None:
        print("mutool is required but was not found in PATH.", file=sys.stderr)
        return 1

    directory = args.directory.resolve()
    if not directory.is_dir():
        print(f"Directory not found: {directory}", file=sys.stderr)
        return 1

    input_pdfs = iter_input_pdfs(directory, args.suffix)
    if not input_pdfs:
        print(f"No input PDFs found in {directory}", file=sys.stderr)
        return 1

    failures = 0

    for input_pdf in input_pdfs:
        output_pdf = build_output_path(input_pdf, args.suffix)

        if output_pdf.exists() and not args.overwrite:
            print(f"[skip] {output_pdf.name} already exists")
            continue

        try:
            changed_lines = transform_pdf(input_pdf, output_pdf, args.upper_band_y)
        except subprocess.CalledProcessError as exc:
            failures += 1
            print(f"[error] {input_pdf.name}: mutool failed with exit code {exc.returncode}")
            continue
        except Exception as exc:  # pragma: no cover - defensive CLI guard
            failures += 1
            print(f"[error] {input_pdf.name}: {exc}")
            continue

        print(f"[ok] {input_pdf.name} -> {output_pdf.name} ({changed_lines} updated lines)")

    return 1 if failures else 0


if __name__ == "__main__":
    raise SystemExit(main())
