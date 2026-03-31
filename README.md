# PDF Tools

Utilities for:

- Unlocking password-protected PDF files
- Splitting PDF files into multiple sub-PDFs
- Creating uncovered copies of Beamer-style PDFs
- Converting PPTX/PPTM decks to PDF, with optional speaker notes appended

## Installation

Install Python dependencies:

```bash
python3 -m pip install -r requirements.txt
```

`split_pdf` installs `pikepdf` from `requirements.txt` and uses it for malformed PDF auto-repair.

Optional external fallback for malformed PDF auto-repair in `split_pdf`:

- `qpdf` installed and available in `PATH`

External requirement for `reveal_pdf/reveal_covered_pdfs.py`:

- `mutool` from MuPDF must be installed and available in `PATH`

External requirement for `pptx_pdf/`:

- `soffice` from LibreOffice for the LibreOffice backend, or
- Microsoft PowerPoint plus PowerShell access for the PowerPoint backend

`pptx_pdf` also uses `reportlab` from `requirements.txt` when notes are appended below slides.

## `unlock_pdf/`

Package for unlocking one or more password-protected PDF files.

### Structure

- `unlock_pdf/unlock_pdf.py`: main implementation and CLI entry point
- `unlock_pdf/__main__.py`: allows running the package with `python3 -m unlock_pdf`
- `unlock_pdf/__init__.py`: re-exports the public functions for imports

### Functions

- `desbloquear_pdf(ruta_entrada, clave, ruta_salida)`: unlocks one PDF and saves an unprotected copy
- `group_unlock(pdf_paths, clave)`: unlocks multiple PDFs and saves each one as `*_unlockedM.pdf`

### Usage

Unlock one PDF and auto-generate the output name:

```bash
python3 -m unlock_pdf myfile.pdf mypassword
```

Unlock one PDF and choose the output path:

```bash
python3 -m unlock_pdf myfile.pdf mypassword --output myfile_unlocked.pdf
```

Unlock multiple PDFs:

```bash
python3 -m unlock_pdf first.pdf second.pdf third.pdf mypassword
```

For batch mode, output files are created next to the originals with the suffix `_unlockedM.pdf`.

You can also run the module file directly:

```bash
python3 unlock_pdf/unlock_pdf.py myfile.pdf mypassword
```

Import example:

```python
from unlock_pdf import desbloquear_pdf
```

## `split_pdf/`

Package for splitting one or more PDFs into contiguous sub-PDFs.

### Structure

- `split_pdf/src.py`: main implementation and CLI entry point
- `split_pdf/__main__.py`: allows running the package with `python3 -m split_pdf`
- `split_pdf/__init__.py`: re-exports public helpers for imports

### Modes

- `--divs N`: splits each input PDF into `N` contiguous parts; leftover pages stay in the last part
- `--interv ...` or `--intervals ...`: splits using inclusive 1-based cut pages; for example `--interv 3 7` creates page ranges `1-3`, `4-7`, and `8-end`
- `--doublelimit`: only for interval mode; each cut page is included in both adjacent output PDFs

If no input PDFs are provided, the program scans `split_pdf/*.pdf` and processes every PDF found there.

### Output

For an input file named `report.pdf`, the generated files are written next to the source PDF in:

```text
report_split/
```

with file names:

```text
report_1s.pdf
report_2s.pdf
report_3s.pdf
```

If `report_split/` already exists, that PDF is skipped.

If a PDF is malformed, `split_pdf` first tries a temporary repair with `pikepdf`. If that is unavailable or fails and `qpdf` is available in `PATH`, it falls back to the `qpdf` CLI before failing.

### Usage

Split one PDF into three parts:

```bash
python3 -m split_pdf report.pdf --divs 3
```

Split one PDF using explicit cut pages:

```bash
python3 -m split_pdf report.pdf --interv 3 7
```

Split one PDF using comma-separated cuts:

```bash
python3 -m split_pdf report.pdf --interv 3,7
```

Split one PDF with overlapping cut pages:

```bash
python3 -m split_pdf report.pdf --intervals 3 7 --doublelimit
```

Split multiple PDFs in one command:

```bash
python3 -m split_pdf first.pdf second.pdf --interv 5 10
```

Process all PDFs found in the `split_pdf` directory:

```bash
python3 -m split_pdf --divs 4
```

You can also run the module file directly:

```bash
python3 split_pdf/src.py report.pdf --divs 3
```

## reveal_pdf/reveal_covered_pdfs.py

Creates uncovered copies of PDFs by restoring covered text colors while leaving the original files unchanged.

### Functions

- `parse_args()`: defines the command-line arguments
- `run_mutool(*args)`: runs the `mutool` command
- `reveal_stream(stream_bytes, upper_band_y)`: restores covered text colors inside PDF text streams
- `transform_pdf(input_path, output_path, upper_band_y)`: decompresses, updates, and rewrites a PDF
- `iter_input_pdfs(directory, suffix)`: finds input PDFs to process
- `build_output_path(input_path, suffix)`: builds the output filename
- `main()`: validates inputs and processes each PDF

### Usage

Process all PDFs in the `reveal_pdf` directory:

```bash
python3 reveal_pdf/reveal_covered_pdfs.py
```

Process PDFs from another directory:

```bash
python3 reveal_pdf/reveal_covered_pdfs.py --directory /path/to/pdfs
```

Overwrite generated files:

```bash
python3 reveal_pdf/reveal_covered_pdfs.py --overwrite
```

Use a custom suffix and header cutoff:

```bash
python3 reveal_pdf/reveal_covered_pdfs.py --suffix _visible --upper-band-y 220
```

### Options

- `--directory`: directory containing PDFs to process
- `--suffix`: suffix added before `.pdf` in generated files; default is `_descubierto`
- `--upper-band-y`: keeps the header/navigation area unchanged above this Y coordinate; default is `235.0`
- `--overwrite`: replaces generated PDFs if they already exist

## `pptx_pdf/`

Package for converting PowerPoint decks (`.pptx` / `.pptm`) to PDF.

### Structure

- `pptx_pdf/src.py`: main implementation and CLI entry point
- `pptx_pdf/__main__.py`: allows running the package with `python3 -m pptx_pdf`
- `pptx_pdf/__init__.py`: re-exports the main helpers for imports

### Notes handling

- `--notes ignore`: exports the normal slide PDF
- `--notes append`: extracts speaker notes from the PPTX OOXML and appends them underneath each slide in the generated PDF
- `--notes pages`: exports native notes pages through Windows PowerPoint

The `append` mode does not try to re-render slides itself. Instead it:

1. converts the deck to a slide-only PDF through LibreOffice or PowerPoint
2. reads the notes XML from the PPTX archive
3. rebuilds each PDF page with the original slide on top and the notes block underneath

This avoids losing notes while keeping the slide visuals generated by a real presentation engine.

### Functions

- `convert_pptx_to_pdf(input_path, output_path=None, backend="auto", notes_mode="ignore", overwrite=False)`: converts one deck and returns the output PDF path
- `extract_notes_by_slide(pptx_path)`: extracts notes text for each slide directly from the PPTX archive
- `main()`: validates inputs and processes one or more decks

### Usage

Convert one deck to a normal slide PDF:

```bash
python3 -m pptx_pdf talk.pptx
```

Convert one deck and append notes under each slide:

```bash
python3 -m pptx_pdf talk.pptx --notes append
```

Export native notes pages using PowerPoint:

```bash
python3 -m pptx_pdf talk.pptx --backend powerpoint --notes pages
```

Force LibreOffice as the renderer:

```bash
python3 -m pptx_pdf talk.pptx --backend libreoffice
```

Choose the output path explicitly:

```bash
python3 -m pptx_pdf talk.pptx --notes append --output talk_with_notes.pdf
```

Process all PPTX/PPTM files found in the `pptx_pdf` directory:

```bash
python3 -m pptx_pdf --notes append
```

### Options

- `--backend`: selects `auto`, `libreoffice`, or `powerpoint`
- `--notes`: selects `ignore`, `append`, or `pages`
- `--output`: output path for a single input deck
- `--overwrite`: replaces generated PDFs if they already exist
