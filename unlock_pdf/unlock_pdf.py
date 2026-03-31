import argparse
from pathlib import Path


DEFAULT_SUFFIX = "_unlockedM.pdf"


def _load_pypdf2():
    try:
        from PyPDF2 import PdfReader, PdfWriter
    except ModuleNotFoundError as exc:
        raise RuntimeError(
            "PyPDF2 no esta instalado. Ejecuta: python3 -m pip install -r requirements.txt"
        ) from exc

    return PdfReader, PdfWriter


def desbloquear_pdf(ruta_entrada: str, clave: str, ruta_salida: str) -> bool:
    """
    Desbloquea un archivo PDF protegido por contrasena y lo guarda sin proteccion.

    Parametros:
        ruta_entrada (str): Ruta del archivo PDF protegido.
        clave (str): Contrasena del archivo PDF.
        ruta_salida (str): Ruta donde se guardara el PDF sin contrasena.

    Returns:
        bool: True si el PDF se pudo desbloquear y escribir; False en caso contrario.
    """
    try:
        PdfReader, PdfWriter = _load_pypdf2()
        lector = PdfReader(ruta_entrada)

        if lector.is_encrypted:
            if not lector.decrypt(clave):
                raise ValueError("La contrasena proporcionada es incorrecta.")

        escritor = PdfWriter()

        for pagina in lector.pages:
            escritor.add_page(pagina)

        with open(ruta_salida, "wb") as salida:
            escritor.write(salida)

        print(f"PDF desbloqueado guardado en: {ruta_salida}")
        return True

    except Exception as e:
        print(f"Error al desbloquear el PDF: {e}")
        return False


def build_output_path(pdf_path: str) -> str:
    input_path = Path(pdf_path)
    return str(input_path.with_name(f"{input_path.stem}{DEFAULT_SUFFIX}"))


def group_unlock(pdf_paths: list[str], clave: str) -> int:
    failures = 0

    for pdf_path in pdf_paths:
        pdf_path_salida = build_output_path(pdf_path)
        if not desbloquear_pdf(pdf_path, clave, pdf_path_salida):
            failures += 1

    return failures


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Unlock one or more password-protected PDF files."
    )
    parser.add_argument(
        "pdfs",
        nargs="+",
        help="One or more input PDF files.",
    )
    parser.add_argument(
        "password",
        help="Password used to unlock the PDF files.",
    )
    parser.add_argument(
        "--output",
        help="Output path for a single input PDF. Cannot be used with multiple input PDFs.",
    )
    return parser.parse_args()


def main() -> int:
    args = parse_args()

    if len(args.pdfs) > 1:
        if args.output:
            print("--output can only be used when unlocking a single PDF.")
            return 1
        failures = group_unlock(args.pdfs, args.password)
        return 1 if failures else 0

    input_pdf = args.pdfs[0]
    output_pdf = args.output or build_output_path(input_pdf)
    return 0 if desbloquear_pdf(input_pdf, args.password, output_pdf) else 1


if __name__ == "__main__":
    raise SystemExit(main())
