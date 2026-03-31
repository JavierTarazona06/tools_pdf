from __future__ import annotations

import argparse
import io
import posixpath
import re
import shutil
import subprocess
import sys
import tempfile
import xml.etree.ElementTree as ET
from copy import copy
from dataclasses import dataclass
from pathlib import Path
from zipfile import BadZipFile, ZipFile


DEFAULT_DISCOVERY_DIR = Path(__file__).resolve().parent
PPTX_EXTENSIONS = {".pptx", ".pptm"}
DEFAULT_NOTES_MODE = "ignore"
NOTES_MODE_SUFFIXES = {
    "ignore": "",
    "append": "_notes",
    "pages": "_notes_pages",
}
NOTES_MODES = tuple(NOTES_MODE_SUFFIXES)
BACKENDS = ("auto", "libreoffice", "powerpoint")
POWERPOINT_EXPORT_KINDS = ("slides", "notes_pages")
OOXML_NS = {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
}
PACKAGE_REL_NS = {
    "pr": "http://schemas.openxmlformats.org/package/2006/relationships",
}
OFFICE_REL_NS = {
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
}
SLIDE_REL_TYPE = (
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide"
)
NOTES_SLIDE_REL_TYPE = (
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide"
)
SKIP_NOTES_PLACEHOLDER_TYPES = {"dt", "ftr", "hdr", "sldImg", "sldNum"}
SLIDE_PATH_RE = re.compile(r"^ppt/slides/slide(\d+)\.xml$")


@dataclass(frozen=True)
class SlideNotesEntry:
    slide_path: str
    notes_text: str
    is_hidden: bool


def _load_pypdf2():
    try:
        from PyPDF2 import PdfReader, PdfWriter, Transformation
        from PyPDF2._page import PageObject
    except ModuleNotFoundError as exc:
        raise RuntimeError(
            "PyPDF2 is not installed. Run: python3 -m pip install -r requirements.txt"
        ) from exc

    return PdfReader, PdfWriter, Transformation, PageObject


def _load_reportlab():
    try:
        from reportlab.lib.utils import simpleSplit
        from reportlab.pdfgen import canvas
    except ModuleNotFoundError as exc:
        raise RuntimeError(
            "reportlab is not installed. Run: python3 -m pip install -r requirements.txt"
        ) from exc

    return simpleSplit, canvas


def format_exception(exc: Exception) -> str:
    message = str(exc).strip()
    if message:
        return f"{type(exc).__name__}: {message}"
    return type(exc).__name__


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description=(
            "Convert one or more PPTX/PPTM files to PDF. Optionally append speaker "
            "notes underneath each slide or export native notes pages when the "
            "PowerPoint backend is available."
        )
    )
    parser.add_argument(
        "pptxs",
        nargs="*",
        type=Path,
        help="Input PPTX/PPTM files. If omitted, files in pptx_pdf/ are processed.",
    )
    parser.add_argument(
        "--output",
        type=Path,
        help="Output PDF path for a single input file.",
    )
    parser.add_argument(
        "--backend",
        choices=BACKENDS,
        default="auto",
        help=(
            "Conversion backend. 'libreoffice' uses soffice, 'powerpoint' uses "
            "Windows PowerPoint through PowerShell, and 'auto' chooses the first "
            "available backend."
        ),
    )
    parser.add_argument(
        "--notes",
        choices=NOTES_MODES,
        default=DEFAULT_NOTES_MODE,
        help=(
            "'ignore' exports slide pages only, 'append' adds extracted notes below "
            "each slide, and 'pages' exports native notes pages through PowerPoint."
        ),
    )
    parser.add_argument(
        "--overwrite",
        action="store_true",
        help="Overwrite the output PDF if it already exists.",
    )
    return parser.parse_args()


def iter_default_pptxs(directory: Path) -> list[Path]:
    return sorted(
        path.resolve()
        for path in directory.iterdir()
        if path.is_file() and path.suffix.lower() in PPTX_EXTENSIONS
    )


def resolve_input_pptxs(pptx_paths: list[Path]) -> list[Path]:
    if pptx_paths:
        return [path.resolve() for path in pptx_paths]
    return iter_default_pptxs(DEFAULT_DISCOVERY_DIR)


def build_output_path(input_path: Path, notes_mode: str) -> Path:
    suffix = NOTES_MODE_SUFFIXES[notes_mode]
    return input_path.with_name(f"{input_path.stem}{suffix}.pdf")


def normalize_notes_text(text: str) -> str:
    normalized_lines = [line.strip() for line in text.replace("\r\n", "\n").split("\n")]
    result: list[str] = []
    previous_blank = False

    for line in normalized_lines:
        if not line:
            if result and not previous_blank:
                result.append("")
            previous_blank = True
            continue

        result.append(line)
        previous_blank = False

    while result and result[-1] == "":
        result.pop()

    return "\n".join(result)


def resolve_ooxml_target(source_path: str, target: str) -> str:
    if target.startswith("/"):
        return target.lstrip("/")
    return posixpath.normpath(posixpath.join(posixpath.dirname(source_path), target))


def iter_slide_paths_in_archive_order(archive: ZipFile) -> list[str]:
    slide_paths: list[tuple[int, str]] = []

    for name in archive.namelist():
        match = SLIDE_PATH_RE.match(name)
        if match:
            slide_paths.append((int(match.group(1)), name))

    slide_paths.sort(key=lambda item: item[0])
    return [path for _, path in slide_paths]


def resolve_slide_paths_in_presentation_order(archive: ZipFile) -> list[str]:
    presentation_path = "ppt/presentation.xml"
    rels_path = "ppt/_rels/presentation.xml.rels"
    if presentation_path not in archive.namelist() or rels_path not in archive.namelist():
        return iter_slide_paths_in_archive_order(archive)

    presentation_root = ET.fromstring(archive.read(presentation_path))
    rels_root = ET.fromstring(archive.read(rels_path))
    rel_targets = {
        rel.get("Id"): resolve_ooxml_target(presentation_path, rel.get("Target", ""))
        for rel in rels_root.findall("pr:Relationship", PACKAGE_REL_NS)
        if rel.get("Type") == SLIDE_REL_TYPE and rel.get("Id")
    }

    sld_id_list = presentation_root.find("p:sldIdLst", OOXML_NS)
    if sld_id_list is None:
        return iter_slide_paths_in_archive_order(archive)

    slide_paths: list[str] = []
    for sld_id in sld_id_list.findall("p:sldId", OOXML_NS):
        rel_id = sld_id.get(f"{{{OFFICE_REL_NS['r']}}}id")
        if rel_id is None:
            continue

        slide_path = rel_targets.get(rel_id)
        if slide_path and slide_path in archive.namelist():
            slide_paths.append(slide_path)

    return slide_paths or iter_slide_paths_in_archive_order(archive)


def find_notes_slide_path(archive: ZipFile, slide_path: str) -> str | None:
    rels_path = posixpath.join(
        posixpath.dirname(slide_path),
        "_rels",
        f"{posixpath.basename(slide_path)}.rels",
    )
    if rels_path not in archive.namelist():
        return None

    rels_root = ET.fromstring(archive.read(rels_path))

    for rel in rels_root.findall("pr:Relationship", PACKAGE_REL_NS):
        if rel.get("Type") != NOTES_SLIDE_REL_TYPE:
            continue

        target = rel.get("Target")
        if not target:
            return None

        notes_path = resolve_ooxml_target(slide_path, target)
        if notes_path in archive.namelist():
            return notes_path
        return None

    return None


def extract_text_from_shape(shape: ET.Element) -> str:
    paragraphs: list[str] = []

    for paragraph in shape.findall(".//a:p", OOXML_NS):
        fragments: list[str] = []

        for node in paragraph.iter():
            if node.tag == f"{{{OOXML_NS['a']}}}t" and node.text:
                fragments.append(node.text)
            elif node.tag == f"{{{OOXML_NS['a']}}}br":
                fragments.append("\n")

        paragraph_text = normalize_notes_text("".join(fragments))
        if paragraph_text:
            paragraphs.append(paragraph_text)

    return "\n".join(paragraphs)


def extract_notes_from_notes_slide(notes_xml: bytes) -> str:
    root = ET.fromstring(notes_xml)
    blocks: list[str] = []

    for shape in root.findall(".//p:sp", OOXML_NS):
        placeholder = shape.find("p:nvSpPr/p:nvPr/p:ph", OOXML_NS)
        placeholder_type = placeholder.get("type") if placeholder is not None else None
        if placeholder_type in SKIP_NOTES_PLACEHOLDER_TYPES:
            continue

        shape_text = extract_text_from_shape(shape)
        if not shape_text:
            continue

        if not blocks or blocks[-1] != shape_text:
            blocks.append(shape_text)

    return normalize_notes_text("\n\n".join(blocks))


def build_slide_notes_entries(pptx_path: Path) -> list[SlideNotesEntry]:
    try:
        archive = ZipFile(pptx_path)
    except BadZipFile as exc:
        raise ValueError(f"Input file is not a valid PPTX/PPTM archive: {pptx_path}") from exc

    with archive:
        slide_paths = resolve_slide_paths_in_presentation_order(archive)
        if not slide_paths:
            raise ValueError(f"No slides were found inside {pptx_path}.")

        entries: list[SlideNotesEntry] = []
        for slide_path in slide_paths:
            slide_root = ET.fromstring(archive.read(slide_path))
            is_hidden = slide_root.get("show") == "0"
            notes_path = find_notes_slide_path(archive, slide_path)
            if notes_path is None:
                entries.append(
                    SlideNotesEntry(
                        slide_path=slide_path,
                        notes_text="",
                        is_hidden=is_hidden,
                    )
                )
                continue

            entries.append(
                SlideNotesEntry(
                    slide_path=slide_path,
                    notes_text=extract_notes_from_notes_slide(archive.read(notes_path)),
                    is_hidden=is_hidden,
                )
            )

        return entries


def extract_notes_by_slide(pptx_path: Path) -> list[str]:
    return [entry.notes_text for entry in build_slide_notes_entries(pptx_path)]


def find_libreoffice_executable() -> str | None:
    for name in ("soffice", "libreoffice"):
        executable = shutil.which(name)
        if executable is not None:
            return executable
    return None


def find_powershell_executable() -> str | None:
    candidates = [
        shutil.which("powershell.exe"),
        shutil.which("powershell"),
        "/mnt/c/Windows/System32/WindowsPowerShell/v1.0/powershell.exe",
    ]
    seen: set[str] = set()

    for candidate in candidates:
        if not candidate:
            continue
        if candidate in seen:
            continue
        seen.add(candidate)
        if Path(candidate).exists() or shutil.which(candidate):
            return candidate

    return None


def select_backend(requested_backend: str, notes_mode: str) -> str:
    if requested_backend == "auto":
        if notes_mode == "pages":
            if find_powershell_executable() is not None:
                return "powerpoint"
            raise RuntimeError(
                "Notes-page export requires the PowerPoint backend, but no PowerShell "
                "entry point was found."
            )

        if find_libreoffice_executable() is not None:
            return "libreoffice"
        if find_powershell_executable() is not None:
            return "powerpoint"
        raise RuntimeError(
            "No supported PPTX backend was found. Install LibreOffice (soffice) or "
            "use Windows PowerPoint with PowerShell access."
        )

    if requested_backend == "libreoffice" and find_libreoffice_executable() is None:
        raise RuntimeError("LibreOffice backend requested, but soffice was not found in PATH.")

    if requested_backend == "powerpoint" and find_powershell_executable() is None:
        raise RuntimeError(
            "PowerPoint backend requested, but PowerShell was not found."
        )

    if requested_backend == "libreoffice" and notes_mode == "pages":
        raise RuntimeError(
            "The LibreOffice backend cannot export native notes pages. Use "
            "--backend powerpoint or --notes append."
        )

    return requested_backend


def export_with_libreoffice(input_path: Path, output_path: Path) -> None:
    executable = find_libreoffice_executable()
    if executable is None:
        raise RuntimeError("LibreOffice backend is not available.")

    with tempfile.TemporaryDirectory(prefix="pptx_pdf_lo_") as tmpdir_name:
        tmpdir = Path(tmpdir_name)
        cmd = [
            executable,
            "--headless",
            "--convert-to",
            "pdf",
            "--outdir",
            str(tmpdir),
            str(input_path),
        ]
        result = subprocess.run(cmd, capture_output=True, text=True)
        generated_pdf = tmpdir / f"{input_path.stem}.pdf"

        if result.returncode != 0:
            details = result.stderr.strip() or result.stdout.strip()
            if details:
                raise RuntimeError(f"LibreOffice conversion failed: {details}")
            raise RuntimeError(
                f"LibreOffice conversion failed with exit code {result.returncode}."
            )

        if not generated_pdf.exists():
            details = result.stderr.strip() or result.stdout.strip()
            if details:
                raise RuntimeError(
                    "LibreOffice did not produce the expected PDF output. "
                    f"Output: {details}"
                )
            raise RuntimeError("LibreOffice did not produce the expected PDF output.")

        shutil.copyfile(generated_pdf, output_path)


def build_powerpoint_export_script(script_path: Path) -> None:
    script_path.write_text(
        """
param(
    [Parameter(Mandatory = $true)][string]$InputPath,
    [Parameter(Mandatory = $true)][string]$OutputPath,
    [Parameter(Mandatory = $true)][string]$ExportKind
)

$ErrorActionPreference = "Stop"

$ppSaveAsPDF = 32
$ppFixedFormatTypePDF = 2
$ppFixedFormatIntentPrint = 2
$ppPrintHandoutVerticalFirst = 1
$ppPrintOutputNotesPages = 5
$ppPrintAll = 1
$msoFalse = 0
$msoTrue = -1
$presentation = $null
$application = $null

try {
    $application = New-Object -ComObject PowerPoint.Application
    if ($application -eq $null) {
        throw "PowerPoint.Application could not be created."
    }

    $presentation = $application.Presentations.Open($InputPath, $msoFalse, $msoFalse, $msoFalse)
    if ($presentation -eq $null) {
        throw "PowerPoint opened, but no Presentation object was returned for '$InputPath'."
    }

    switch ($ExportKind) {
        "slides" {
            $presentation.SaveAs($OutputPath, $ppSaveAsPDF, $msoFalse)
        }
        "notes_pages" {
            $presentation.ExportAsFixedFormat(
                $OutputPath,
                $ppFixedFormatTypePDF,
                $ppFixedFormatIntentPrint,
                $msoFalse,
                $ppPrintHandoutVerticalFirst,
                $ppPrintOutputNotesPages,
                $msoFalse,
                $null,
                $ppPrintAll,
                "",
                $true,
                $true,
                $true,
                $true,
                $false,
                $null
            )
        }
        default {
            throw "Unsupported PowerPoint export kind: $ExportKind"
        }
    }
}
catch {
    $message = $_.Exception.Message
    if ([string]::IsNullOrWhiteSpace($message)) {
        $message = $_.ToString()
    }
    throw "PowerPoint $ExportKind export failed for '$InputPath': $message"
}
finally {
    if ($presentation -ne $null) {
        $presentation.Close()
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($presentation)
    }
    if ($application -ne $null) {
        $application.Quit()
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($application)
    }
}
""".strip()
        + "\n",
        encoding="utf-8",
    )


def export_with_powerpoint(
    input_path: Path,
    output_path: Path,
    export_kind: str,
) -> None:
    executable = find_powershell_executable()
    if executable is None:
        raise RuntimeError("PowerPoint backend is not available.")
    if export_kind not in POWERPOINT_EXPORT_KINDS:
        raise ValueError(f"Unsupported PowerPoint export kind: {export_kind}")

    with tempfile.TemporaryDirectory(prefix="pptx_pdf_pp_") as tmpdir_name:
        tmpdir = Path(tmpdir_name)
        script_path = tmpdir / "export_pptx_pdf.ps1"
        build_powerpoint_export_script(script_path)

        cmd = [
            executable,
            "-NoProfile",
            "-ExecutionPolicy",
            "Bypass",
            "-File",
            str(script_path),
            str(input_path),
            str(output_path),
            export_kind,
        ]
        result = subprocess.run(cmd, capture_output=True, text=True)

        if result.returncode != 0:
            details = result.stderr.strip() or result.stdout.strip()
            if details:
                raise RuntimeError(f"PowerPoint {export_kind} export failed: {details}")
            raise RuntimeError(
                f"PowerPoint {export_kind} export failed with exit code {result.returncode}."
            )

        if not output_path.exists():
            details = result.stderr.strip() or result.stdout.strip()
            if details:
                raise RuntimeError(
                    "PowerPoint finished the "
                    f"{export_kind} export without creating the expected PDF at "
                    f"{output_path}. Output: {details}"
                )
            raise RuntimeError(
                "PowerPoint finished the "
                f"{export_kind} export without creating the expected PDF at {output_path}."
            )


def export_pptx_to_pdf(
    input_path: Path,
    output_path: Path,
    backend: str,
    notes_mode: str,
) -> None:
    if backend == "libreoffice":
        if notes_mode == "pages":
            raise RuntimeError(
                "LibreOffice cannot export native notes pages. Use --notes append instead."
            )
        export_with_libreoffice(input_path, output_path)
        return

    export_kind = "notes_pages" if notes_mode == "pages" else "slides"
    export_with_powerpoint(input_path, output_path, export_kind=export_kind)


def create_blank_page(page_object_class, width: float, height: float):
    try:
        return page_object_class.create_blank_page(width=width, height=height)
    except TypeError:
        return page_object_class.create_blank_page(None, width, height)


def merge_page_with_translation(dest_page, src_page, translation, transformation_class) -> None:
    tx, ty = translation
    transformation = transformation_class().translate(tx=tx, ty=ty)

    if hasattr(dest_page, "merge_transformed_page"):
        dest_page.merge_transformed_page(
            src_page,
            transformation,
        )
        return

    translated_page = copy(src_page)
    if hasattr(translated_page, "add_transformation"):
        translated_page.add_transformation(transformation)
        dest_page.merge_page(translated_page)
        return

    if hasattr(dest_page, "mergeTranslatedPage"):
        dest_page.mergeTranslatedPage(src_page, tx, ty, expand=False)
        return

    raise RuntimeError("The installed PyPDF2 version cannot translate pages.")


def wrap_notes_lines(notes_text: str, max_width: float, simple_split) -> list[str]:
    font_name = "Helvetica"
    font_size = 10
    lines: list[str] = []
    previous_blank = False

    for raw_line in normalize_notes_text(notes_text).split("\n"):
        if not raw_line:
            if lines and not previous_blank:
                lines.append("")
            previous_blank = True
            continue

        wrapped = simple_split(raw_line, font_name, font_size, max_width)
        lines.extend(wrapped or [""])
        previous_blank = False

    while lines and lines[-1] == "":
        lines.pop()

    return lines


def calculate_notes_height(wrapped_lines: list[str]) -> float:
    title_height = 18.0
    top_padding = 18.0
    bottom_padding = 18.0
    line_height = 13.0
    line_count = max(len(wrapped_lines), 1)
    return top_padding + title_height + (line_count * line_height) + bottom_padding


def build_notes_overlay_pdf(
    page_width: float,
    page_height: float,
    notes_height: float,
    wrapped_lines: list[str],
    canvas_module,
) -> io.BytesIO:
    buffer = io.BytesIO()
    pdf_canvas = canvas_module.Canvas(buffer, pagesize=(page_width, page_height + notes_height))
    horizontal_margin = 28.0
    title_y = max(notes_height - 22.0, 10.0)
    text_y = max(notes_height - 38.0, 10.0)

    pdf_canvas.setLineWidth(0.8)
    pdf_canvas.setStrokeGray(0.65)
    pdf_canvas.line(horizontal_margin, notes_height, page_width - horizontal_margin, notes_height)

    pdf_canvas.setFillGray(0.15)
    pdf_canvas.setFont("Helvetica-Bold", 11)
    pdf_canvas.drawString(horizontal_margin, title_y, "Notes")

    text_object = pdf_canvas.beginText()
    text_object.setTextOrigin(horizontal_margin, text_y)
    text_object.setFont("Helvetica", 10)
    text_object.setLeading(13)

    for line in wrapped_lines:
        text_object.textLine(line)

    pdf_canvas.drawText(text_object)
    pdf_canvas.save()
    buffer.seek(0)
    return buffer


def append_notes_to_pdf(
    slides_pdf_path: Path,
    output_path: Path,
    notes_per_slide: list[str],
) -> None:
    PdfReader, PdfWriter, Transformation, PageObject = _load_pypdf2()
    simple_split, canvas_module = _load_reportlab()

    reader = PdfReader(str(slides_pdf_path))
    writer = PdfWriter()

    if len(reader.pages) != len(notes_per_slide):
        raise RuntimeError(
            "The exported PDF page count does not match the notes sequence used for "
            f"composition ({len(reader.pages)} PDF pages vs {len(notes_per_slide)} notes "
            "entries). Hidden slides or backend-specific filtering may have changed "
            "which slides were exported."
        )

    for page, notes_text in zip(reader.pages, notes_per_slide):
        normalized_notes = normalize_notes_text(notes_text)
        if not normalized_notes:
            writer.add_page(page)
            continue

        page_width = float(page.mediabox.width)
        page_height = float(page.mediabox.height)
        max_text_width = max(page_width - 56.0, 120.0)
        wrapped_lines = wrap_notes_lines(normalized_notes, max_text_width, simple_split)
        notes_height = calculate_notes_height(wrapped_lines)

        combined_page = create_blank_page(PageObject, page_width, page_height + notes_height)
        merge_page_with_translation(
            combined_page,
            page,
            (0.0, notes_height),
            Transformation,
        )

        overlay_buffer = build_notes_overlay_pdf(
            page_width,
            page_height,
            notes_height,
            wrapped_lines,
            canvas_module,
        )
        overlay_page = PdfReader(overlay_buffer).pages[0]
        combined_page.merge_page(overlay_page)
        writer.add_page(combined_page)

    with output_path.open("wb") as output_file:
        writer.write(output_file)


def convert_pptx_to_pdf(
    input_path: str | Path,
    output_path: str | Path | None = None,
    *,
    backend: str = "auto",
    notes_mode: str = DEFAULT_NOTES_MODE,
    overwrite: bool = False,
) -> Path:
    input_file = Path(input_path).resolve()
    if not input_file.is_file():
        raise FileNotFoundError(f"Input file not found: {input_file}")
    if input_file.suffix.lower() not in PPTX_EXTENSIONS:
        raise ValueError("Only .pptx and .pptm files are supported.")
    if notes_mode not in NOTES_MODES:
        raise ValueError(f"Unsupported notes mode: {notes_mode}")

    destination = (
        Path(output_path).resolve()
        if output_path is not None
        else build_output_path(input_file, notes_mode)
    )
    if destination.exists() and not overwrite:
        raise FileExistsError(
            f"Output already exists: {destination}. Use --overwrite to replace it."
        )

    selected_backend = select_backend(backend, notes_mode)

    if notes_mode in {"ignore", "pages"}:
        export_pptx_to_pdf(input_file, destination, selected_backend, notes_mode)
        return destination

    slide_entries = build_slide_notes_entries(input_file)
    if selected_backend == "powerpoint":
        slide_entries = [entry for entry in slide_entries if not entry.is_hidden]

    notes_per_slide = [entry.notes_text for entry in slide_entries]
    if not any(note.strip() for note in notes_per_slide):
        export_pptx_to_pdf(input_file, destination, selected_backend, "ignore")
        return destination

    with tempfile.TemporaryDirectory(prefix="pptx_pdf_work_") as tmpdir_name:
        tmpdir = Path(tmpdir_name)
        slides_pdf_path = tmpdir / f"{input_file.stem}_slides.pdf"
        export_pptx_to_pdf(input_file, slides_pdf_path, selected_backend, "ignore")
        append_notes_to_pdf(slides_pdf_path, destination, notes_per_slide)

    return destination


def main() -> int:
    args = parse_args()
    input_pptxs = resolve_input_pptxs(args.pptxs)

    if not input_pptxs:
        print(f"No input PPTX/PPTM files found in {DEFAULT_DISCOVERY_DIR}", file=sys.stderr)
        return 1

    if args.output is not None and len(input_pptxs) != 1:
        print("--output can only be used with a single input file.", file=sys.stderr)
        return 1

    failures = 0

    for input_pptx in input_pptxs:
        output_pdf = args.output.resolve() if args.output else build_output_path(
            input_pptx, args.notes
        )

        try:
            convert_pptx_to_pdf(
                input_pptx,
                output_pdf,
                backend=args.backend,
                notes_mode=args.notes,
                overwrite=args.overwrite,
            )
        except Exception as exc:
            failures += 1
            print(f"[error] {input_pptx.name}: {format_exception(exc)}", file=sys.stderr)
            continue

        print(f"[ok] {input_pptx.name} -> {output_pdf.name}")

    return 1 if failures else 0


if __name__ == "__main__":
    raise SystemExit(main())
