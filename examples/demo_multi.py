"""Ejemplo MULTI-OBJETO: embebe varios anexos de muestra (.xlsx + .zip +
.pdf) en un mismo `.docx`, cada uno con su icono real, SIN Word.

Autocontenido: genera SUS PROPIOS archivos de entrada (no depende de nada
fuera de esta carpeta, ni del proyecto padre) -- el `.zip` con `zipfile` de
la stdlib, el `.pdf` con `crear_pdf_muestra.py` (sin librerías de PDF), y el
`.xlsx` mínimo con `openpyxl` (dependencia de ejemplo/dev, no de runtime).

Requiere el paquete `oleembed` instalado (`pip install -e .` desde
`poc_ole/`) y, para este ejemplo en particular, `python-docx` y `openpyxl`
(incluidos en el extra `dev`, ver `pyproject.toml`).

Uso:  python examples/demo_multi.py
"""
from __future__ import annotations

import zipfile
from pathlib import Path

from docx import Document
from openpyxl import Workbook

from oleembed import PLACEHOLDER_DEFAULT, embeber_anexos

from crear_pdf_muestra import crear_pdf_muestra

AQUI = Path(__file__).parent
SALIDA_DIR = AQUI / "_salida"


def _crear_docx_base(ruta: Path) -> None:
    """Crea un `.docx` base "desechable" (sin Word, vía `python-docx`) con un
    párrafo placeholder para los objetos OLE. NO es parte de la API de
    `oleembed`: es solo un helper de este ejemplo, para no depender de una
    plantilla externa al paquete."""
    doc = Document()
    doc.add_heading("Ejemplo: anexos embebidos como OLE sin Word", level=1)
    doc.add_paragraph("Debajo deberían aparecer los anexos embebidos como icono:")
    doc.add_paragraph(PLACEHOLDER_DEFAULT)
    doc.add_paragraph("(doble clic en un icono debería abrir el archivo)")
    doc.save(str(ruta))


def _crear_zip_muestra(ruta: Path) -> None:
    """Un `.zip` de muestra con dos archivos de texto (`zipfile` de la
    stdlib). Al no ser un archivo de Office, `embeber_anexos` lo embebe por
    la vía OLE genérica "Package"."""
    with zipfile.ZipFile(ruta, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("hola.txt", "Contenido de muestra para el ejemplo de oleembed.\n")
        z.writestr("datos/nota.txt", "Segundo archivo, dentro de una subcarpeta.\n")


def _crear_xlsx_muestra(ruta: Path) -> None:
    """Un `.xlsx` mínimo (una hoja con un par de celdas), con `openpyxl`.
    Al ser un archivo de Office, `embeber_anexos` lo embebe como OLE nativo
    (el archivo se guarda tal cual, sin necesitar abrirlo con Excel)."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Muestra"
    ws["A1"] = "Columna"
    ws["A2"] = "Valor de muestra"
    ws["B1"] = "Cantidad"
    ws["B2"] = 42
    wb.save(str(ruta))


def main() -> None:
    SALIDA_DIR.mkdir(exist_ok=True)

    zip_muestra = SALIDA_DIR / "muestra.zip"
    xlsx_muestra = SALIDA_DIR / "muestra.xlsx"
    pdf_muestra = SALIDA_DIR / "muestra.pdf"
    base = SALIDA_DIR / "_base.docx"
    salida = SALIDA_DIR / "salida_multi_demo.docx"

    _crear_zip_muestra(zip_muestra)
    _crear_xlsx_muestra(xlsx_muestra)
    crear_pdf_muestra(pdf_muestra)
    _crear_docx_base(base)

    archivos = [xlsx_muestra, zip_muestra, pdf_muestra]
    embeber_anexos(base, archivos, salida)

    print(f"Generado (sin Word): {salida}  ({salida.stat().st_size:,} bytes)")
    print(f"  {len(archivos)} anexos embebidos:")
    for a in archivos:
        print(f"    - {a.name}")


if __name__ == "__main__":
    main()
