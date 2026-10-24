"""Valida que los EMF de `oleembed.icons.icono_emf` (icono + etiqueta con el
nombre del archivo) REALMENTE se ven -- sin necesitar Word ni una captura de
pantalla -- usando el oráculo GDI de `_oraculo_emf.py` (SetEnhMetaFileBits +
PlayEnhMetaFile sobre un DIB centinela).

Autocontenido: valida los EMF que genera esta misma librería para varios
nombres de archivo representativos (.zip, .xlsx, .pdf, y uno largo para
ejercitar el truncado con elipsis) -- NO depende de ningún EMF de referencia
externo al repo.

Para cada uno:
  1) genera el EMF con `oleembed.icons.icono_emf`,
  2) lo reproduce con el oráculo y confirma que hay píxeles del ICONO y de
     la ETIQUETA de texto por separado (no solo "algo no en blanco"),
  3) opcionalmente vuelca el PNG del render a un directorio temporal (vía
     el fixture `tmp_path` de pytest) para inspección manual.
"""
from __future__ import annotations

import sys

import pytest

pytestmark = pytest.mark.skipif(sys.platform != "win32", reason="requiere GDI de Windows")

from oleembed.icons import icono_emf, bgra_a_png, dimensiones_lienzo, _SIZE

from _oraculo_emf import render_y_analizar, EMFInvalido

# Escala del render respecto al lienzo real, para que el detalle (sobre todo
# el texto) sea holgado y fácil de clasificar pixel a pixel.
_ESCALA_RENDER = 4

# Nombres de archivo de muestra: cubren los tipos de anexo típicos y un
# nombre largo para ejercitar el truncado con elipsis (ver `_ajustar_texto`
# en `oleembed/icons.py`).
ARCHIVOS_MUESTRA = (
    "Reporte Backups.xlsx",
    "Sincronización de Servidores.zip",
    "muestra.pdf",
    "Un Nombre De Archivo Extremadamente Largo Que No Deberia Caber Nunca Jamas.docx",
)


def _tiene_contenido(bgra: bytes, w: int, y0: int, y1: int) -> bool:
    """¿Hay algún píxel en las filas [y0, y1) que NO sea ni el centinela
    rojo ni un blanco plano? (mismo criterio que `_oraculo_emf.analizar`,
    pero acotado a una franja vertical, para poder verificar POR SEPARADO
    la zona del icono y la zona de la etiqueta de texto)."""
    for y in range(y0, y1):
        fila = bgra[y * w * 4:(y + 1) * w * 4]
        for i in range(0, len(fila), 4):
            px = (fila[i], fila[i + 1], fila[i + 2])
            if px != (0, 0, 255) and px != (255, 255, 255):
                return True
    return False


@pytest.mark.parametrize("nombre", ARCHIVOS_MUESTRA)
def test_icono_emf_se_ve_icono_y_etiqueta(nombre: str, tmp_path) -> None:
    w_px, h_px = dimensiones_lienzo()
    w_render, h_render = w_px * _ESCALA_RENDER, h_px * _ESCALA_RENDER
    alto_icono_render = _SIZE * _ESCALA_RENDER

    data = icono_emf(nombre)

    try:
        r = render_y_analizar(data, w_render, h_render)
    except EMFInvalido as exc:
        pytest.fail(f"{nombre}: EMF rechazado por GDI ({exc})")

    # Vuelca el PNG a un directorio temporal, para poder inspeccionarlo a
    # mano si hiciera falta depurar un fallo (no se conserva tras el test).
    png = bgra_a_png(r["bgra"], r["w"], r["h"])
    (tmp_path / f"{nombre}.png").write_bytes(png)

    assert r["veredicto_ok"], (
        f"{nombre}: el EMF no dejó ningún píxel de contenido real "
        f"(centinela_restante={r['centinela_restante']} blancos={r['blancos']})"
    )

    icono_ok = _tiene_contenido(r["bgra"], r["w"], 0, alto_icono_render)
    etiqueta_ok = _tiene_contenido(r["bgra"], r["w"], alto_icono_render, r["h"])
    assert icono_ok, f"{nombre}: la zona del icono quedó en blanco"
    assert etiqueta_ok, f"{nombre}: la zona de la etiqueta (nombre) quedó en blanco"


def test_dimensiones_lienzo_consistentes() -> None:
    """`dimensiones_lienzo()` es determinística (cacheada) y da una relación
    de aspecto razonable (ancho fijo, alto > alto del icono solo)."""
    w1, h1 = dimensiones_lienzo()
    w2, h2 = dimensiones_lienzo()
    assert (w1, h1) == (w2, h2)
    assert w1 > 0 and h1 > _SIZE
