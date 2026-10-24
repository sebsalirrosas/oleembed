"""
Oráculo de validación: "¿el icono se ve?" SIN necesitar Word ni una captura
de pantalla.

Reproduce un EMF (bytes) exactamente como lo haría cualquier lector de
Windows (Word incluido):

    SetEnhMetaFileBits   -- reconstruye un HENHMETAFILE a partir de los
                            bytes crudos (si el EMF está mal formado, esta
                            llamada YA falla aquí — es la misma validación
                            que usa GDI internamente)
    PlayEnhMetaFile      -- "dibuja" el metarchivo sobre un HDC de destino

El HDC de destino es un DIB en memoria pre-pintado de un color CENTINELA
(rojo puro) antes de reproducir el EMF. Esto permite distinguir, pixel a
pixel, tres posibilidades:
  - el pixel sigue siendo el centinela  -> nada lo tocó (zona no cubierta
    por ningún registro de dibujo del EMF; para un icono bien formado con
    fondo blanco esto debería ser 0 en todo el rectángulo del icono).
  - el pixel es blanco puro             -> lo tocó el relleno de fondo pero
    no hay detalle de icono ahí.
  - el pixel es otro color              -> ahí SÍ se dibujó contenido real
    (el detalle del icono).

Solo se usa para VALIDACIÓN en los tests (no es parte del runtime que
genera el .docx). Stdlib + ctypes puro, igual que el resto de la librería.
"""
from __future__ import annotations

import ctypes
from ctypes import wintypes
from pathlib import Path

_gdi32 = ctypes.windll.gdi32
_user32 = ctypes.windll.user32

_gdi32.SetEnhMetaFileBits.argtypes = [wintypes.UINT, ctypes.c_void_p]
_gdi32.SetEnhMetaFileBits.restype = wintypes.HENHMETAFILE
_gdi32.DeleteEnhMetaFile.argtypes = [wintypes.HENHMETAFILE]
_gdi32.DeleteEnhMetaFile.restype = wintypes.BOOL
_gdi32.CreateCompatibleDC.argtypes = [wintypes.HDC]
_gdi32.CreateCompatibleDC.restype = wintypes.HDC
_gdi32.DeleteDC.argtypes = [wintypes.HDC]
_gdi32.DeleteDC.restype = wintypes.BOOL
_gdi32.SelectObject.argtypes = [wintypes.HDC, wintypes.HGDIOBJ]
_gdi32.SelectObject.restype = wintypes.HGDIOBJ
_gdi32.DeleteObject.argtypes = [wintypes.HGDIOBJ]
_gdi32.DeleteObject.restype = wintypes.BOOL
_gdi32.CreateSolidBrush.argtypes = [wintypes.COLORREF]
_gdi32.CreateSolidBrush.restype = wintypes.HBRUSH
_gdi32.PatBlt.argtypes = [wintypes.HDC, ctypes.c_int, ctypes.c_int, ctypes.c_int, ctypes.c_int, wintypes.DWORD]
_gdi32.PatBlt.restype = wintypes.BOOL
_gdi32.PlayEnhMetaFile.argtypes = [wintypes.HDC, wintypes.HENHMETAFILE, ctypes.POINTER(wintypes.RECT)]
_gdi32.PlayEnhMetaFile.restype = wintypes.BOOL
_gdi32.CreateDIBSection.argtypes = [wintypes.HDC, ctypes.c_void_p, wintypes.UINT,
                                     ctypes.POINTER(ctypes.c_void_p), wintypes.HANDLE, wintypes.DWORD]
_gdi32.CreateDIBSection.restype = wintypes.HBITMAP

_user32.GetDC.argtypes = [wintypes.HWND]
_user32.GetDC.restype = wintypes.HDC
_user32.ReleaseDC.argtypes = [wintypes.HWND, wintypes.HDC]
_user32.ReleaseDC.restype = ctypes.c_int

_PATCOPY = 0x00F00021
_DIB_RGB_COLORS = 0
_CENTINELA_BGR = (0, 0, 255)   # rojo puro (B, G, R)
_BLANCO_BGR = (255, 255, 255)


class _BITMAPINFOHEADER(ctypes.Structure):
    _fields_ = [
        ("biSize", wintypes.DWORD), ("biWidth", wintypes.LONG),
        ("biHeight", wintypes.LONG), ("biPlanes", wintypes.WORD),
        ("biBitCount", wintypes.WORD), ("biCompression", wintypes.DWORD),
        ("biSizeImage", wintypes.DWORD), ("biXPelsPerMeter", wintypes.LONG),
        ("biYPelsPerMeter", wintypes.LONG), ("biClrUsed", wintypes.DWORD),
        ("biClrImportant", wintypes.DWORD),
    ]


class EMFInvalido(RuntimeError):
    """El EMF no pasó `SetEnhMetaFileBits`: GDI lo considera mal formado."""


def render_emf(emf_bytes: bytes, w: int = 64, h: int = 64) -> tuple[bytes, int, int]:
    """Reproduce `emf_bytes` (PlayEnhMetaFile) sobre un DIB `w`x`h` de 32bpp,
    previamente pintado de rojo centinela. Devuelve (bgra, w, h) del
    resultado. Lanza `EMFInvalido` si GDI rechaza los bytes de entrada."""
    hemf = _gdi32.SetEnhMetaFileBits(len(emf_bytes), emf_bytes)
    if not hemf:
        raise EMFInvalido("SetEnhMetaFileBits rechazó el EMF (bytes mal formados)")

    hdc_screen = _user32.GetDC(None)
    hdc = _gdi32.CreateCompatibleDC(hdc_screen)
    bmi = _BITMAPINFOHEADER()
    bmi.biSize = ctypes.sizeof(_BITMAPINFOHEADER)
    bmi.biWidth = w
    bmi.biHeight = -h  # top-down
    bmi.biPlanes = 1
    bmi.biBitCount = 32
    bmi.biCompression = 0
    bits = ctypes.c_void_p()
    hbmp = _gdi32.CreateDIBSection(hdc, ctypes.byref(bmi), _DIB_RGB_COLORS, ctypes.byref(bits), None, 0)
    old = _gdi32.SelectObject(hdc, hbmp)
    try:
        rojo = _gdi32.CreateSolidBrush(0x000000FF)  # COLORREF 0x00bbggrr -> rojo
        old_brush = _gdi32.SelectObject(hdc, rojo)
        _gdi32.PatBlt(hdc, 0, 0, w, h, _PATCOPY)
        _gdi32.SelectObject(hdc, old_brush)
        _gdi32.DeleteObject(rojo)

        rect = wintypes.RECT(0, 0, w, h)
        if not _gdi32.PlayEnhMetaFile(hdc, hemf, ctypes.byref(rect)):
            raise RuntimeError("PlayEnhMetaFile falló al reproducir el EMF")
        bgra = bytes((ctypes.c_char * (w * h * 4)).from_address(bits.value))
    finally:
        _gdi32.SelectObject(hdc, old)
        _gdi32.DeleteObject(hbmp)
        _gdi32.DeleteDC(hdc)
        _user32.ReleaseDC(None, hdc_screen)
        _gdi32.DeleteEnhMetaFile(hemf)
    return bgra, w, h


def analizar(bgra: bytes, w: int, h: int) -> dict:
    """Clasifica cada pixel del render en centinela / blanco / "otro" (detalle
    real de icono) y da un veredicto de "¿se ve algo?"."""
    total = w * h
    centinela = blancos = otros = 0
    for i in range(0, len(bgra), 4):
        px = (bgra[i], bgra[i + 1], bgra[i + 2])
        if px == _CENTINELA_BGR:
            centinela += 1
        elif px == _BLANCO_BGR:
            blancos += 1
        else:
            otros += 1
    return {
        "total": total,
        "centinela_restante": centinela,
        "blancos": blancos,
        "otros_no_blancos": otros,
        # Veredicto "se ve el icono": hay al menos un píxel de detalle real
        # (ni el centinela rojo ni un blanco plano). OJO: no exigimos
        # centinela_restante == 0 como condición de éxito -- un EMF legítimo
        # puede pintar con transparencia (p.ej. los que genera el propio
        # Word para "icono + nombre de archivo" dejan casi todo el fondo sin
        # tocar, confiando en que el lienzo de destino ya es blanco). Que
        # NUESTROS EMF además dejen centinela_restante == 0 es una
        # confirmación extra (rellenan explícitamente el fondo), no un
        # requisito general del oráculo.
        "veredicto_ok": otros > 0,
    }


def render_y_analizar(emf_bytes: bytes, w: int = 64, h: int = 64) -> dict:
    bgra, w, h = render_emf(emf_bytes, w, h)
    resultado = analizar(bgra, w, h)
    resultado["bgra"] = bgra
    resultado["w"] = w
    resultado["h"] = h
    return resultado


if __name__ == "__main__":
    import sys
    for ruta in sys.argv[1:]:
        data = Path(ruta).read_bytes()
        try:
            r = render_y_analizar(data)
        except EMFInvalido as exc:
            print(f"{ruta}: [XX] {exc}")
            continue
        veredicto = "OK (se ve)" if r["veredicto_ok"] else "FALLO (en blanco)"
        print(f"{ruta}: centinela_restante={r['centinela_restante']} "
              f"blancos={r['blancos']} otros={r['otros_no_blancos']} -> {veredicto}")
