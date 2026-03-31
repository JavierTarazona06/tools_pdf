from __future__ import annotations

import argparse
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path


DEFAULT_DISCOVERY_DIR = Path(__file__).resolve().parent


def _load_pypdf2():
    try:
        from PyPDF2 import PdfReader, PdfWriter
    except ModuleNotFoundError as exc:
        raise RuntimeError(
            "PyPDF2 is not installed. Run: python3 -m pip install -r requirements.txt"
        ) from exc

    return PdfReader, PdfWriter


def _load_pikepdf():
    try:
        import pikepdf
    except ModuleNotFoundError as exc:
        raise RuntimeError(
            "pikepdf is not installed. Run: python -m pip install -r requirements.txt"
        ) from exc

    return pikepdf


def format_exception(exc: Exception) -> str:
    message = str(exc).strip()
    if message:
        return f"{type(exc).__name__}: {message}"
    return type(exc).__name__


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description=(
            "Split one or more PDFs into contiguous sub-PDFs. If no input PDFs are "
            "provided, PDFs are discovered in the split_pdf directory."
        )
    )
    parser.add_argument(
        "pdfs",
        nargs="*",
        type=Path,
        help="Input PDF files. If omitted, PDFs in split_pdf/ are processed.",
    )

    group = parser.add_mutually_exclusive_group(required=True)
    group.add_argument(
        "--divs",
        type=int,
        help="Split each PDF into N contiguous parts. Any leftover pages stay in the last part.",
    )
    group.add_argument(
        "--interv",
        "--intervals",
        nargs="+",
        metavar="N",
        help="Inclusive 1-based cut pages. Accepts values separated by spaces, commas, or both.",
    )
    parser.add_argument(
        "--doublelimit",
        action="store_true",
        help=(
            "When used with --interv/--intervals, each cut page is included in both "
            "adjacent output PDFs."
        ),
    )
    return parser.parse_args()


def parse_interval_tokens(raw_values: list[str]) -> list[int]:
    cuts: list[int] = []

    for raw_value in raw_values:
        for part in raw_value.split(","):
            value = part.strip()
            if not value:
                raise ValueError("Empty values are not allowed in --interv.")

            try:
                cuts.append(int(value))
            except ValueError as exc:
                raise ValueError(f"Invalid interval value: {value}") from exc

    if not cuts:
        raise ValueError("--interv requires at least one cut page.")

    return cuts


def iter_default_pdfs(directory: Path) -> list[Path]:
    return sorted(
        path.resolve()
        for path in directory.iterdir()
        if path.is_file() and path.suffix.lower() == ".pdf"
    )


def resolve_input_pdfs(pdf_paths: list[Path]) -> list[Path]:
    if pdf_paths:
        return [path.resolve() for path in pdf_paths]
    return iter_default_pdfs(DEFAULT_DISCOVERY_DIR)


def build_output_dir(input_path: Path) -> Path:
    return input_path.with_name(f"{input_path.stem}_split")


def build_output_path(input_path: Path, output_dir: Path, part_index: int) -> Path:
    return output_dir / f"{input_path.stem}_{part_index}s{input_path.suffix}"


def build_ranges_for_divisions(total_pages: int, divs: int) -> list[tuple[int, int]]:
    if divs < 1:
        raise ValueError("--divs must be greater than or equal to 1.")
    if divs > total_pages:
        raise ValueError(
            f"--divs cannot be greater than the number of pages ({total_pages})."
        )

    base_size, remainder = divmod(total_pages, divs)
    sizes = [base_size] * max(divs - 1, 0) + [base_size + remainder]

    ranges: list[tuple[int, int]] = []
    start = 0
    for size in sizes:
        end = start + size
        ranges.append((start, end))
        start = end

    return ranges


def build_ranges_for_intervals(
    total_pages: int,
    cuts: list[int],
    doublelimit: bool = False,
) -> list[tuple[int, int]]:
    previous_cut = 0
    for cut in cuts:
        if cut <= 0:
            raise ValueError("Interval values must be greater than or equal to 1.")
        if cut >= total_pages:
            raise ValueError(
                f"Interval values must be smaller than the number of pages ({total_pages})."
            )
        if cut <= previous_cut:
            raise ValueError("Interval values must be strictly increasing without duplicates.")
        previous_cut = cut

    if not doublelimit:
        bounds = [0, *cuts, total_pages]
        return list(zip(bounds, bounds[1:]))

    ranges: list[tuple[int, int]] = []
    start = 0

    for cut in cuts:
        ranges.append((start, cut))
        start = cut - 1

    ranges.append((start, total_pages))
    return ranges


def build_ranges(
    total_pages: int,
    divs: int | None,
    raw_intervals: list[str] | None,
    doublelimit: bool = False,
) -> list[tuple[int, int]]:
    if total_pages < 1:
        raise ValueError("Input PDF has no pages.")

    if doublelimit and divs is not None:
        raise ValueError("--doublelimit can only be used with --interv/--intervals.")

    if divs is not None:
        return build_ranges_for_divisions(total_pages, divs)

    return build_ranges_for_intervals(
        total_pages,
        parse_interval_tokens(raw_intervals or []),
        doublelimit=doublelimit,
    )


def should_try_pdf_repair(exc: Exception) -> bool:
    if isinstance(exc, RuntimeError):
        return False

    if not isinstance(exc, ValueError):
        return True

    validation_prefixes = (
        "--divs ",
        "--interv ",
        "--doublelimit",
        "Empty values are not allowed",
        "Encrypted PDFs are not supported",
        "Input PDF has no pages",
        "Interval values ",
        "Invalid interval value",
        "pikepdf is not installed",
    )
    message = str(exc)
    return not message.startswith(validation_prefixes)


def repair_pdf_with_pikepdf(input_path: Path, repaired_path: Path) -> Path:
    pikepdf = _load_pikepdf()

    with pikepdf.open(str(input_path)) as pdf:
        pdf.save(str(repaired_path))

    if not repaired_path.exists():
        raise RuntimeError("pikepdf did not produce a repaired PDF.")

    return repaired_path


def repair_pdf_with_qpdf_cli(input_path: Path, repaired_path: Path) -> Path:
    qpdf_path = shutil.which("qpdf")
    if qpdf_path is None:
        raise RuntimeError(
            "qpdf CLI is not available for automatic repair."
        )

    cmd = [qpdf_path, "--warning-exit-0", str(input_path), str(repaired_path)]
    result = subprocess.run(cmd, capture_output=True, text=True)

    if result.returncode != 0:
        details = result.stderr.strip() or result.stdout.strip()
        if details:
            raise RuntimeError(f"qpdf failed to repair the PDF: {details}")
        raise RuntimeError(
            f"qpdf failed to repair the PDF with exit code {result.returncode}."
        )

    if not repaired_path.exists():
        raise RuntimeError("qpdf CLI did not produce a repaired PDF.")

    return repaired_path


def repair_pdf(input_path: Path, repaired_path: Path) -> Path:
    repair_errors: list[str] = []

    try:
        return repair_pdf_with_pikepdf(input_path, repaired_path)
    except Exception as exc:
        repair_errors.append(f"pikepdf: {format_exception(exc)}")

    try:
        return repair_pdf_with_qpdf_cli(input_path, repaired_path)
    except Exception as exc:
        repair_errors.append(f"qpdf: {format_exception(exc)}")

    joined_errors = " | ".join(repair_errors)
    raise RuntimeError(f"Automatic PDF repair is unavailable. {joined_errors}")


def split_pdf_once(
    input_path: Path,
    source_path: Path,
    temp_output_dir: Path,
    divs: int | None,
    raw_intervals: list[str] | None,
    doublelimit: bool = False,
) -> int:
    PdfReader, PdfWriter = _load_pypdf2()
    reader = PdfReader(str(source_path))

    if reader.is_encrypted:
        raise ValueError("Encrypted PDFs are not supported. Unlock the PDF first.")

    ranges = build_ranges(len(reader.pages), divs, raw_intervals, doublelimit=doublelimit)

    for index, (start, end) in enumerate(ranges, start=1):
        writer = PdfWriter()
        for page_index in range(start, end):
            writer.add_page(reader.pages[page_index])

        output_path = build_output_path(input_path, temp_output_dir, index)
        with output_path.open("wb") as output_file:
            writer.write(output_file)

    return len(ranges)


def split_pdf_file(
    input_path: Path,
    divs: int | None,
    raw_intervals: list[str] | None,
    doublelimit: bool = False,
) -> int:
    output_dir = build_output_dir(input_path)

    with tempfile.TemporaryDirectory(
        dir=input_path.parent,
        prefix=f"{input_path.stem}_split_tmp_",
    ) as tmp_dir_name:
        temp_root = Path(tmp_dir_name)
        temp_output_dir = temp_root / output_dir.name
        temp_output_dir.mkdir()

        try:
            parts_created = split_pdf_once(
                input_path,
                input_path,
                temp_output_dir,
                divs,
                raw_intervals,
                doublelimit,
            )
        except Exception as original_exc:
            if not should_try_pdf_repair(original_exc):
                raise

            shutil.rmtree(temp_output_dir)
            temp_output_dir.mkdir()
            repaired_path = temp_root / f"{input_path.stem}_repaired{input_path.suffix}"

            try:
                repair_pdf(input_path, repaired_path)
                parts_created = split_pdf_once(
                    input_path,
                    repaired_path,
                    temp_output_dir,
                    divs,
                    raw_intervals,
                    doublelimit,
                )
            except Exception as repaired_exc:
                raise RuntimeError(
                    "Failed to split the PDF after automatic repair. "
                    f"Original error: {format_exception(original_exc)}. "
                    f"After repair: {format_exception(repaired_exc)}"
                ) from repaired_exc

        temp_output_dir.rename(output_dir)

    return parts_created


def main() -> int:
    args = parse_args()
    input_pdfs = resolve_input_pdfs(args.pdfs)

    if not input_pdfs:
        print(f"No input PDFs found in {DEFAULT_DISCOVERY_DIR}", file=sys.stderr)
        return 1

    failures = 0

    for input_pdf in input_pdfs:
        output_dir = build_output_dir(input_pdf)

        if not input_pdf.exists() or not input_pdf.is_file():
            failures += 1
            print(f"[error] {input_pdf}: file not found", file=sys.stderr)
            continue

        if output_dir.exists():
            print(f"[skip] {input_pdf.name}: {output_dir.name} already exists")
            continue

        try:
            parts_created = split_pdf_file(
                input_pdf,
                args.divs,
                args.interv,
                args.doublelimit,
            )
        except Exception as exc:  # pragma: no cover - defensive CLI guard
            failures += 1
            print(f"[error] {input_pdf.name}: {format_exception(exc)}", file=sys.stderr)
            continue

        print(f"[ok] {input_pdf.name} -> {output_dir.name} ({parts_created} files)")

    return 1 if failures else 0


if __name__ == "__main__":
    raise SystemExit(main())
