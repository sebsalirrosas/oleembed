"""
Iconos reales por tipo de archivo, SIN dependencias externas (ctypes + stdlib).

Obtiene el icono que el sistema asocia a la extensión de un archivo (el mismo
que ves en el Explorador) vía `SHGetFileInfo` y lo entrega como:
  - `icono_emf(archivo)` -> EMF (metarchivo) — formato que usa Word para los
    iconos de objetos OLE (DrawAspect="Icon"); es el que usa esta librería.
  - `icono_png(archivo)` -> PNG (por si se prefiere; codificado con `zlib`).

El EMF se GRABA con la propia API de metarchivos de GDI (CreateEnhMetaFileW /
DrawIconEx / CloseEnhMetaFile / GetEnhMetaFileBits) en vez de ensamblarse a
mano campo a campo: así el resultado es, por construcción, un EMF que el
propio GDI de Windows considera válido. Debajo del icono se dibuja además el
nombre del archivo como etiqueta de texto centrada, igual que hace Word al
insertar un objeto OLE como icono.

Windows-only (como el resto de la librería). Ante cualquier fallo se
devuelve un icono de respaldo (recuadro gris, grabado por la MISMA vía GDI)
para no romper la generación del documento.

Ver `docs/formato-ole-interno.md` para el detalle profundo (diagnóstico del
bug histórico de `nHandles`/DPI, medición de dimensiones del lienzo, etc.).
"""
from __future__ import annotations

import struct
import zlib
from pathlib import Path

try:
    import ctypes
    from ctypes import wintypes
    _WIN = True
except Exception:  # pragma: no cover
    _WIN = False

_SIZE = 32  # icono de 32x32


# ---------------------------------------------------------------------------
# Firmas ctypes explícitas para TODAS las funciones de GDI/User32/Shell32 que
# devuelven o reciben handles/punteros. Importante: sin argtypes/restype
# declarados, ctypes asume "c_int" (32 bits) por defecto para el valor de
# retorno; los handles de GDI (HDC, HENHMETAFILE, HBITMAP, HBRUSH, HICON...)
# son punteros de 64 bits en Python de 64 bits, así que sin esto podrían
# truncarse silenciosamente.
# ---------------------------------------------------------------------------
if _WIN:
    _shell32 = ctypes.windll.shell32
    _gdi32 = ctypes.windll.gdi32
    _user32 = ctypes.windll.user32

    class _SHFILEINFO(ctypes.Structure):
        _fields_ = [
            ("hIcon", wintypes.HICON), ("iIcon", ctypes.c_int),
            ("dwAttributes", wintypes.DWORD),
            ("szDisplayName", wintypes.WCHAR * 260),
            ("szTypeName", wintypes.WCHAR * 80),
        ]

    class _BITMAPINFOHEADER(ctypes.Structure):
        _fields_ = [
            ("biSize", wintypes.DWORD), ("biWidth", wintypes.LONG),
            ("biHeight", wintypes.LONG), ("biPlanes", wintypes.WORD),
            ("biBitCount", wintypes.WORD), ("biCompression", wintypes.DWORD),
            ("biSizeImage", wintypes.DWORD), ("biXPelsPerMeter", wintypes.LONG),
            ("biYPelsPerMeter", wintypes.LONG), ("biClrUsed", wintypes.DWORD),
            ("biClrImportant", wintypes.DWORD),
        ]

    _shell32.SHGetFileInfoW.argtypes = [wintypes.LPCWSTR, wintypes.DWORD,
                                         ctypes.POINTER(_SHFILEINFO), wintypes.UINT, wintypes.UINT]
    _shell32.SHGetFileInfoW.restype = ctypes.c_void_p

    _gdi32.CreateEnhMetaFileW.argtypes = [wintypes.HDC, wintypes.LPCWSTR,
                                           ctypes.c_void_p, wintypes.LPCWSTR]
    _gdi32.CreateEnhMetaFileW.restype = wintypes.HDC
    _gdi32.CloseEnhMetaFile.argtypes = [wintypes.HDC]
    _gdi32.CloseEnhMetaFile.restype = wintypes.HENHMETAFILE
    _gdi32.GetEnhMetaFileBits.argtypes = [wintypes.HENHMETAFILE, wintypes.UINT, ctypes.c_void_p]
    _gdi32.GetEnhMetaFileBits.restype = wintypes.UINT
    _gdi32.DeleteEnhMetaFile.argtypes = [wintypes.HENHMETAFILE]
    _gdi32.DeleteEnhMetaFile.restype = wintypes.BOOL
    _gdi32.GetStockObject.argtypes = [ctypes.c_int]
    _gdi32.GetStockObject.restype = wintypes.HGDIOBJ
    _gdi32.SelectObject.argtypes = [wintypes.HDC, wintypes.HGDIOBJ]
    _gdi32.SelectObject.restype = wintypes.HGDIOBJ
    _gdi32.DeleteObject.argtypes = [wintypes.HGDIOBJ]
    _gdi32.DeleteObject.restype = wintypes.BOOL
    _gdi32.CreateSolidBrush.argtypes = [wintypes.COLORREF]
    _gdi32.CreateSolidBrush.restype = wintypes.HBRUSH
    _gdi32.Rectangle.argtypes = [wintypes.HDC, ctypes.c_int, ctypes.c_int, ctypes.c_int, ctypes.c_int]
    _gdi32.Rectangle.restype = wintypes.BOOL
    _gdi32.CreateCompatibleDC.argtypes = [wintypes.HDC]
    _gdi32.CreateCompatibleDC.restype = wintypes.HDC
    _gdi32.DeleteDC.argtypes = [wintypes.HDC]
    _gdi32.DeleteDC.restype = wintypes.BOOL
    _gdi32.CreateDIBSection.argtypes = [wintypes.HDC, ctypes.c_void_p, wintypes.UINT,
                                         ctypes.POINTER(ctypes.c_void_p), wintypes.HANDLE, wintypes.DWORD]
    _gdi32.CreateDIBSection.restype = wintypes.HBITMAP

    # --- añadidas para la ETIQUETA DE TEXTO (nombre de archivo) bajo el icono ---
    _gdi32.GetDeviceCaps.argtypes = [wintypes.HDC, ctypes.c_int]
    _gdi32.GetDeviceCaps.restype = ctypes.c_int
    _gdi32.CreateFontW.argtypes = [
        ctypes.c_int, ctypes.c_int, ctypes.c_int, ctypes.c_int, ctypes.c_int,  # cHeight..cWeight
        wintypes.DWORD, wintypes.DWORD, wintypes.DWORD, wintypes.DWORD,        # italic/underline/strikeout/charset
        wintypes.DWORD, wintypes.DWORD, wintypes.DWORD, wintypes.DWORD,        # outprec/clipprec/quality/pitchfamily
        wintypes.LPCWSTR,                                                     # faceName
    ]
    _gdi32.CreateFontW.restype = wintypes.HFONT
    _gdi32.SetTextColor.argtypes = [wintypes.HDC, wintypes.COLORREF]
    _gdi32.SetTextColor.restype = wintypes.COLORREF
    _gdi32.SetBkMode.argtypes = [wintypes.HDC, ctypes.c_int]
    _gdi32.SetBkMode.restype = ctypes.c_int

    _user32.GetDC.argtypes = [wintypes.HWND]
    _user32.GetDC.restype = wintypes.HDC
    _user32.ReleaseDC.argtypes = [wintypes.HWND, wintypes.HDC]
    _user32.ReleaseDC.restype = ctypes.c_int
    _user32.FillRect.argtypes = [wintypes.HDC, ctypes.POINTER(wintypes.RECT), wintypes.HBRUSH]
    _user32.FillRect.restype = ctypes.c_int
    _user32.DrawIconEx.argtypes = [wintypes.HDC, ctypes.c_int, ctypes.c_int, wintypes.HICON,
                                    ctypes.c_int, ctypes.c_int, wintypes.UINT, wintypes.HBRUSH, wintypes.UINT]
    _user32.DrawIconEx.restype = wintypes.BOOL
    _user32.DestroyIcon.argtypes = [wintypes.HICON]
    _user32.DestroyIcon.restype = wintypes.BOOL
    _user32.DrawTextW.argtypes = [wintypes.HDC, wintypes.LPCWSTR, ctypes.c_int,
                                   ctypes.POINTER(wintypes.RECT), wintypes.UINT]
    _user32.DrawTextW.restype = ctypes.c_int

_SHGFI_ICON = 0x000000100
_SHGFI_LARGEICON = 0x000000000
_SHGFI_USEFILEATTRIBUTES = 0x000000010
_FILE_ATTRIBUTE_NORMAL = 0x00000080
_DI_NORMAL = 0x0003
_WHITE_BRUSH = 0
_DIB_RGB_COLORS = 0

# --- layout icono + etiqueta (nombre de archivo debajo del icono) -----------
# Mismas proporciones "guía" que usa Word de verdad para sus EMF de objeto
# OLE con icono (ver `docs/formato-ole-interno.md`): ancho fijo y un alto que
# se MIDE con GDI (no se adivina a ciegas) según cuánto ocupan realmente
# hasta `_TEXT_MAX_LINEAS` líneas de la fuente de la etiqueta a la
# resolución/DPI de esta máquina.
_TEXT_FONT_PT = 8          # tamaño de la fuente de la etiqueta (~8-9pt pedido)
_TEXT_FONT_FACE = "Segoe UI"
_TEXT_MAX_LINEAS = 3       # como máximo Word envuelve a 1-3 líneas; igual aquí
_PAD_LATERAL = 6           # margen izq/der del lienzo (icono y texto)
_PAD_ICONO_TEXTO = 4       # separación vertical entre el icono y la etiqueta
_PAD_INFERIOR = 4          # margen inferior del lienzo
_ANCHO_LIENZO = 100        # ancho fijo del lienzo (icono + etiqueta), en px
_LOGPIXELSY = 90           # índice GetDeviceCaps para "puntos por pulgada" vertical
_DEFAULT_GUI_FONT = 17     # índice GetStockObject (fallback si CreateFontW falla)
_TRANSPARENT = 1           # SetBkMode: fondo transparente para el texto
_DT_TOP = 0x00000000
_DT_CENTER = 0x00000001
_DT_WORDBREAK = 0x00000010
_DT_CALCRECT = 0x00000400
_DT_NOPREFIX = 0x00000800

# Fallback fijo (no-Windows / sin GDI) para las dimensiones del lienzo, con
# una relación de aspecto parecida a la medida en Word (ancho:alto ~1.43:1).
_DIMENSIONES_FALLBACK = (_ANCHO_LIENZO, 70)


def _hicon_para_ext(ext: str):
    """HICON (entero) que el sistema asocia a `ext` (p.ej. ".zip"), o None."""
    if not _WIN:
        return None
    info = _SHFILEINFO()
    flags = _SHGFI_ICON | _SHGFI_USEFILEATTRIBUTES | _SHGFI_LARGEICON
    ok = _shell32.SHGetFileInfoW(f"dummy{ext}", _FILE_ATTRIBUTE_NORMAL,
                                  ctypes.byref(info), ctypes.sizeof(info), flags)
    if not ok or not info.hIcon:
        return None
    return info.hIcon


def _grabar_emf(dibujar, w: int = _SIZE, h: int = _SIZE) -> bytes | None:
    """Graba un EMF con GDI: abre un DC de grabación en memoria, invoca
    `dibujar(hdc, w, h)` para pintar el contenido sobre el rectángulo
    (0, 0, w, h), y devuelve los bytes finales del metarchivo (o None si
    algo del camino GDI falla).

    `lprc=NULL` en `CreateEnhMetaFileW` (ver `docs/formato-ole-interno.md`):
    así el frame del EMF queda definido por la caja englobante real de lo
    dibujado, sin depender de un cálculo manual de DPI/mm que puede
    desalinearse del que usa GDI internamente."""
    if not _WIN:
        return None
    hdc_ref = _user32.GetDC(None)
    if not hdc_ref:
        return None
    hemf = None
    try:
        hdc_emf = _gdi32.CreateEnhMetaFileW(hdc_ref, None, None, None)
        if not hdc_emf:
            return None
        try:
            dibujar(hdc_emf, w, h)
        except Exception:
            pass
        hemf = _gdi32.CloseEnhMetaFile(hdc_emf)
        if not hemf:
            return None
        n = _gdi32.GetEnhMetaFileBits(hemf, 0, None)
        if not n:
            return None
        buf = (ctypes.c_ubyte * n)()
        if _gdi32.GetEnhMetaFileBits(hemf, n, buf) != n:
            return None
        return bytes(buf)
    except Exception:
        return None
    finally:
        if hemf:
            _gdi32.DeleteEnhMetaFile(hemf)
        _user32.ReleaseDC(None, hdc_ref)


def _crear_fuente_etiqueta():
    """Fuente pequeña (~`_TEXT_FONT_PT` pt) para la etiqueta del nombre de
    archivo. Devuelve `(hfont, destruible)`: `destruible` indica si el
    llamador debe liberarla con `DeleteObject` (no aplica al stock object de
    respaldo). Nunca lanza: si `CreateFontW` falla cae a
    `GetStockObject(DEFAULT_GUI_FONT)` (aceptado explícitamente como
    fallback)."""
    if not _WIN:
        return None, False
    hdc_ref = _user32.GetDC(None)
    try:
        dpi_y = _gdi32.GetDeviceCaps(hdc_ref, _LOGPIXELSY) if hdc_ref else 0
    finally:
        _user32.ReleaseDC(None, hdc_ref)
    dpi_y = dpi_y or 96
    alto = -round(_TEXT_FONT_PT * dpi_y / 72)  # negativo = alto de carácter, no de celda
    hfont = _gdi32.CreateFontW(
        alto, 0, 0, 0, 400,   # cHeight, cWidth(auto), cEscapement, cOrientation, cWeight=FW_NORMAL
        0, 0, 0, 1,           # italic=No, underline=No, strikeout=No, charset=DEFAULT_CHARSET
        0, 0, 0, 0,           # outprecision/clipprecision/quality/pitch&family = por defecto
        _TEXT_FONT_FACE,
    )
    if hfont:
        return hfont, True
    return _gdi32.GetStockObject(_DEFAULT_GUI_FONT), False


def _medir_alto_texto(hfont, ancho_texto: int, lineas: int = _TEXT_MAX_LINEAS) -> int:
    """Alto (px) que ocupan `lineas` líneas de texto con la fuente `hfont` en
    un ancho `ancho_texto`, medido de verdad con `DrawTextW`+`DT_CALCRECT`
    (no una constante adivinada): así el lienzo se dimensiona según la
    métrica real de la fuente/DPI de esta máquina."""
    hdc_screen = _user32.GetDC(None)
    hdc = _gdi32.CreateCompatibleDC(hdc_screen)
    anterior = _gdi32.SelectObject(hdc, hfont)
    try:
        muestra = "\n".join(["Ñyj"] * lineas)  # ascendentes+descendentes+ñ
        rect = wintypes.RECT(0, 0, ancho_texto, 0)
        _user32.DrawTextW(hdc, muestra, -1, ctypes.byref(rect),
                           _DT_CALCRECT | _DT_WORDBREAK | _DT_NOPREFIX)
        alto = rect.bottom - rect.top
    finally:
        _gdi32.SelectObject(hdc, anterior)
        _gdi32.DeleteDC(hdc)
        _user32.ReleaseDC(None, hdc_screen)
    return max(alto, 1)


_dimensiones_cache: tuple[int, int] | None = None


def dimensiones_lienzo() -> tuple[int, int]:
    """(ancho_px, alto_px) del lienzo del EMF icono+etiqueta. Se calcula una
    sola vez (cacheado): ancho fijo (`_ANCHO_LIENZO`) + alto = icono
    (`_SIZE`) + separación + el alto REAL medido para hasta
    `_TEXT_MAX_LINEAS` líneas de la fuente de la etiqueta + margen inferior.

    Expuesta para que `oleembed.embed` pueda derivar las dimensiones del
    `v:shape` (pt) con la MISMA relación de aspecto que el EMF que de verdad
    se grabó, en vez de duplicar constantes que podrían desincronizarse."""
    global _dimensiones_cache
    if _dimensiones_cache is not None:
        return _dimensiones_cache
    if not _WIN:
        _dimensiones_cache = _DIMENSIONES_FALLBACK
        return _dimensiones_cache
    hfont, destruible = _crear_fuente_etiqueta()
    try:
        if not hfont:
            _dimensiones_cache = _DIMENSIONES_FALLBACK
            return _dimensiones_cache
        ancho_texto = _ANCHO_LIENZO - 2 * _PAD_LATERAL
        alto_texto = _medir_alto_texto(hfont, ancho_texto)
    finally:
        if destruible and hfont:
            _gdi32.DeleteObject(hfont)
    alto = _SIZE + _PAD_ICONO_TEXTO + alto_texto + _PAD_INFERIOR
    _dimensiones_cache = (_ANCHO_LIENZO, alto)
    return _dimensiones_cache


def _cabe_texto(hdc, texto: str, ancho: int, alto: int) -> bool:
    """¿El `texto` entra en `ancho`x`alto` con ajuste de línea (DT_WORDBREAK)?"""
    rect = wintypes.RECT(0, 0, ancho, 0)
    _user32.DrawTextW(hdc, texto, -1, ctypes.byref(rect),
                       _DT_CALCRECT | _DT_CENTER | _DT_WORDBREAK | _DT_NOPREFIX)
    return (rect.bottom - rect.top) <= alto


def _ajustar_texto(hdc, texto: str, ancho: int, alto: int) -> str:
    """Devuelve `texto` tal cual si cabe (ajustado a `_TEXT_MAX_LINEAS`
    líneas) en el rectángulo `ancho`x`alto`; si no, lo trunca
    progresivamente añadiendo "…" hasta que quepa (DT_WORDBREAK no admite
    combinarse con los flags de elipsis de Windows, así que la elipsis se
    resuelve a mano aquí). Último recurso: al menos un carácter + "…"."""
    if not texto or _cabe_texto(hdc, texto, ancho, alto):
        return texto
    base = texto
    while len(base) > 1:
        base = base[:-1]
        candidato = base.rstrip() + "…"
        if _cabe_texto(hdc, candidato, ancho, alto):
            return candidato
    return texto[:1] + "…"


def _pintar_icono_etiqueta(hicon, nombre: str):
    """Callback de dibujo: fondo blanco + icono centrado arriba (DrawIconEx)
    + nombre del archivo centrado debajo (DrawTextW, DT_CENTER|DT_WORDBREAK),
    igual que hace Word cuando inserta un objeto OLE como icono."""
    def _dibujar(hdc, w, h):
        rect = wintypes.RECT(0, 0, w, h)
        blanco = _gdi32.GetStockObject(_WHITE_BRUSH)
        _user32.FillRect(hdc, ctypes.byref(rect), blanco)

        x_icono = (w - _SIZE) // 2
        _user32.DrawIconEx(hdc, x_icono, 0, hicon, _SIZE, _SIZE, 0, None, _DI_NORMAL)

        hfont, destruible = _crear_fuente_etiqueta()
        if not hfont:
            return
        anterior_fuente = _gdi32.SelectObject(hdc, hfont)
        _gdi32.SetBkMode(hdc, _TRANSPARENT)
        _gdi32.SetTextColor(hdc, 0x00000000)  # negro (COLORREF 0x00bbggrr)
        try:
            ancho_txt = w - 2 * _PAD_LATERAL
            alto_txt = h - _SIZE - _PAD_ICONO_TEXTO - _PAD_INFERIOR
            texto = _ajustar_texto(hdc, nombre, ancho_txt, alto_txt)
            rect_txt = wintypes.RECT(_PAD_LATERAL, _SIZE + _PAD_ICONO_TEXTO,
                                      w - _PAD_LATERAL, h - _PAD_INFERIOR)
            _user32.DrawTextW(hdc, texto, -1, ctypes.byref(rect_txt),
                               _DT_CENTER | _DT_WORDBREAK | _DT_NOPREFIX)
        finally:
            _gdi32.SelectObject(hdc, anterior_fuente)
            if destruible:
                _gdi32.DeleteObject(hfont)
    return _dibujar


def _pintar_respaldo(nombre: str = ""):
    """Callback de dibujo de respaldo: fondo blanco + recuadro gris (+ el
    nombre del archivo debajo, igual que el caso con icono real), para
    cuando no se pudo obtener un HICON real (p.ej. extensión desconocida)."""
    def _dibujar(hdc, w, h):
        rect = wintypes.RECT(0, 0, w, h)
        blanco = _gdi32.GetStockObject(_WHITE_BRUSH)
        _user32.FillRect(hdc, ctypes.byref(rect), blanco)
        gris = _gdi32.CreateSolidBrush(0x00D0D0D0)  # COLORREF 0x00bbggrr
        anterior = _gdi32.SelectObject(hdc, gris)
        _gdi32.Rectangle(hdc, 1, 1, min(_SIZE, w) - 1, min(_SIZE, h) - 1)
        _gdi32.SelectObject(hdc, anterior)
        _gdi32.DeleteObject(gris)

        if not nombre:
            return
        hfont, destruible = _crear_fuente_etiqueta()
        if not hfont:
            return
        anterior_fuente = _gdi32.SelectObject(hdc, hfont)
        _gdi32.SetBkMode(hdc, _TRANSPARENT)
        _gdi32.SetTextColor(hdc, 0x00000000)
        try:
            ancho_txt = w - 2 * _PAD_LATERAL
            alto_txt = h - _SIZE - _PAD_ICONO_TEXTO - _PAD_INFERIOR
            texto = _ajustar_texto(hdc, nombre, ancho_txt, alto_txt)
            rect_txt = wintypes.RECT(_PAD_LATERAL, _SIZE + _PAD_ICONO_TEXTO,
                                      w - _PAD_LATERAL, h - _PAD_INFERIOR)
            _user32.DrawTextW(hdc, texto, -1, ctypes.byref(rect_txt),
                               _DT_CENTER | _DT_WORDBREAK | _DT_NOPREFIX)
        finally:
            _gdi32.SelectObject(hdc, anterior_fuente)
            if destruible:
                _gdi32.DeleteObject(hfont)
    return _dibujar


def _emf_minimo_vacio(w: int = _SIZE, h: int = _SIZE) -> bytes:
    """Último recurso ABSOLUTO (solo si ni siquiera se pudo abrir un DC de
    grabación GDI, p.ej. fuera de Windows): header+EOF sin ningún registro
    de dibujo, pero con `nHandles=1` (tal como exige el formato EMF) — sigue
    siendo un EMF sin contenido visual, pero uno que GDI no rechaza."""
    n_bytes = 108
    header = struct.pack(
        "<II" "iiii" "iiii" "II" "IIHHII" "I" "ii" "ii",
        1, 88,
        0, 0, w - 1, h - 1,
        0, 0, w * 26, h * 26,
        0x464D4520, 0x00010000,
        n_bytes, 2, 1, 0, 0, 0,
        0,
        w * 4, h * 4,
        w // 4, h // 4,
    )
    eof = struct.pack("<IIIII", 14, 20, 0, 0, 20)
    return header + eof


def icono_emf(archivo: str | Path) -> bytes:
    """EMF (bytes) con el icono real del tipo de `archivo` ARRIBA y el
    nombre del archivo (`Path(archivo).name`) como etiqueta de texto
    centrada DEBAJO — igual que hace Word al insertar un objeto OLE como
    icono. El lienzo lo dimensiona `dimensiones_lienzo()` (ancho fijo + alto
    medido con GDI para hasta `_TEXT_MAX_LINEAS` líneas de la etiqueta).

    Nunca lanza: ante cualquier fallo de GDI cae a un recuadro gris + la
    misma etiqueta (grabado por la misma vía GDI, así que también es un EMF
    válido) y, en el peor caso absoluto, a un EMF vacío pero bien formado."""
    ext = Path(archivo).suffix or ".bin"
    nombre = Path(archivo).name
    w, h = dimensiones_lienzo()
    hicon = None
    data = None
    try:
        hicon = _hicon_para_ext(ext)
        if hicon:
            data = _grabar_emf(_pintar_icono_etiqueta(hicon, nombre), w, h)
    except Exception:
        data = None
    finally:
        if hicon:
            try:
                _user32.DestroyIcon(hicon)
            except Exception:
                pass
    if not data:
        data = _grabar_emf(_pintar_respaldo(nombre), w, h)
    if not data:
        data = _emf_minimo_vacio(w, h)
    return data


# --- PNG (alternativa / inspección visual) -----------------------------------
def bgra_a_png(bgra: bytes, w: int, h: int) -> bytes:
    """PNG (bytes) a partir de un buffer BGRA top-down `w`x`h`. Codificación
    stdlib pura (`zlib`). La reutilizan `icono_png` y los tests de iconos
    para volcar a disco, en PNG, lo que realmente reprodujo GDI a partir de
    un EMF — así se puede inspeccionar el icono sin abrir Word.

    El canal alfa de entrada se IGNORA a propósito (se fuerza opaco, 0xFF):
    `FillRect`/`DrawTextW` no escriben el byte de alfa de un DIB de 32bpp
    (queda en 0, transparente); si se respetara ese alfa tal cual, el fondo
    blanco y el texto (negro) saldrían invisibles en cualquier visor de PNG
    que sí componga por alfa. Esto es puramente un artefacto de esta
    herramienta de inspección; Word no se ve afectado porque reproduce el
    EMF sobre una superficie sin canal alfa."""
    rgba = bytearray(len(bgra))
    rgba[0::4], rgba[1::4], rgba[2::4] = bgra[2::4], bgra[1::4], bgra[0::4]
    rgba[3::4] = b"\xff" * (len(bgra) // 4)

    def _chunk(t, d):
        return struct.pack(">I", len(d)) + t + d + struct.pack(">I", zlib.crc32(t + d) & 0xFFFFFFFF)

    filas = bytearray()
    for y in range(h):
        filas.append(0)
        filas.extend(rgba[y * w * 4:(y + 1) * w * 4])
    return (b"\x89PNG\r\n\x1a\n"
            + _chunk(b"IHDR", struct.pack(">IIBBBBB", w, h, 8, 6, 0, 0, 0))
            + _chunk(b"IDAT", zlib.compress(bytes(filas), 9))
            + _chunk(b"IEND", b""))


def _bgra_de_hicon(hicon, w: int = _SIZE, h: int = _SIZE) -> bytes:
    """Rasteriza `hicon` a BGRA sobre fondo blanco (para `icono_png`, que no
    necesita pasar por EMF: dibuja directo sobre un DIB en memoria)."""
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
        rect = wintypes.RECT(0, 0, w, h)
        blanco = _gdi32.GetStockObject(_WHITE_BRUSH)
        _user32.FillRect(hdc, ctypes.byref(rect), blanco)
        _user32.DrawIconEx(hdc, 0, 0, hicon, w, h, 0, None, _DI_NORMAL)
        bgra = bytes((ctypes.c_char * (w * h * 4)).from_address(bits.value))
    finally:
        _gdi32.SelectObject(hdc, old)
        _gdi32.DeleteObject(hbmp)
        _gdi32.DeleteDC(hdc)
        _user32.ReleaseDC(None, hdc_screen)
    return bgra


def icono_png(archivo: str | Path) -> bytes:
    """PNG (bytes) con el icono real del tipo de `archivo`. Nunca lanza."""
    ext = Path(archivo).suffix or ".bin"
    hicon = None
    bgra = None
    try:
        hicon = _hicon_para_ext(ext)
        if hicon:
            bgra = _bgra_de_hicon(hicon)
    except Exception:
        bgra = None
    finally:
        if hicon:
            try:
                _user32.DestroyIcon(hicon)
            except Exception:
                pass
    if bgra is None:
        bgra = bytes((0xD0, 0xD0, 0xD0, 0xFF)) * (_SIZE * _SIZE)
    return bgra_a_png(bgra, _SIZE, _SIZE)
