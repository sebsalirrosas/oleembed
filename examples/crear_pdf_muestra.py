"""Genera un PDF mínimo pero válido (1 página, texto), para el ejemplo de
embebido de archivos NO-Office (`demo_multi.py`): un `.pdf` va por la misma
vía OLE "Package" que un `.zip`. Construido a mano en stdlib puro (sin
librerías de PDF): objetos + tabla xref con offsets calculados en runtime,
no hardcodeados. No es parte de la librería `oleembed` (solo un helper de
ejemplo).

Uso como script:  python examples/crear_pdf_muestra.py [ruta_salida.pdf]
"""
from __future__ import annotations

import sys
from pathlib import Path

AQUI = Path(__file__).parent
PDF_DEFECTO = AQUI / "_salida" / "muestra.pdf"


def _pdf_minimo() -> bytes:
    contenido_stream = b"BT /F1 18 Tf 20 50 Td (oleembed - muestra.pdf) Tj ET"
    objetos = [
        b"<< /Type /Catalog /Pages 2 0 R >>",
        b"<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
        b"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 200 100] "
        b"/Resources << /Font << /F1 4 0 R >> >> /Contents 5 0 R >>",
        b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>",
        b"<< /Length %d >>\nstream\n%s\nendstream" % (len(contenido_stream), contenido_stream),
    ]

    out = bytearray(b"%PDF-1.4\n%\xe2\xe3\xcf\xd3\n")  # cabecera + comentario binario habitual
    offsets = [0]  # el objeto 0 (libre) no se escribe; offset placeholder
    for i, cuerpo in enumerate(objetos, start=1):
        offsets.append(len(out))
        out += b"%d 0 obj\n%s\nendobj\n" % (i, cuerpo)

    startxref = len(out)
    n = len(objetos) + 1
    out += b"xref\n0 %d\n" % n
    out += b"0000000000 65535 f \n"
    for off in offsets[1:]:
        out += b"%010d 00000 n \n" % off
    out += b"trailer\n<< /Size %d /Root 1 0 R >>\nstartxref\n%d\n%%%%EOF" % (n, startxref)
    return bytes(out)


def crear_pdf_muestra(ruta: str | Path = PDF_DEFECTO) -> Path:
    """Escribe un PDF mínimo de muestra en `ruta` (crea el directorio padre
    si hace falta) y devuelve la ruta como `Path`."""
    ruta = Path(ruta)
    ruta.parent.mkdir(parents=True, exist_ok=True)
    ruta.write_bytes(_pdf_minimo())
    return ruta


def main() -> None:
    ruta = Path(sys.argv[1]) if len(sys.argv) > 1 else PDF_DEFECTO
    ruta = crear_pdf_muestra(ruta)
    print(f"Generado: {ruta} ({ruta.stat().st_size} bytes)")


if __name__ == "__main__":
    main()
