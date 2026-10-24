"""
Internals del objeto OLE "Package" (Object Packager): construcción del
Compound File Binary (`oleObject.bin`) que envuelve un archivo arbitrario
(.zip, .pdf, .txt, ...) con sus tres streams de control
(`\x01CompObj`, `\x01Ole10Native`, `\x03ObjInfo`).

Para archivos de Office (.xlsx/.docx/.pptx) NO hace falta nada de esto: se
embeben "nativos" (el archivo tal cual como parte del paquete OOXML) — ver
`_OFFICE_NATIVO` más abajo y `oleembed.embed`, que decide la vía según la
extensión.

Layout del stream `\x01Ole10Native` y detalle de la ingeniería inversa que
lo confirmó: ver `docs/formato-ole-interno.md`.
"""

from __future__ import annotations

import struct
import sys
from pathlib import Path

from .cfb import build_cfb

# Codec para las cadenas "ANSI" que exige el formato Ole10Native (label,
# fileName, tempPath): en Windows es el codepage ANSI activo del sistema
# ("mbcs" lo resuelve automáticamente, p.ej. cp1252); fuera de Windows no
# hay codepage de sistema, así que se usa latin-1 como aproximación robusta
# de 1 byte por carácter (nunca lanza UnicodeEncodeError).
_CODEC_ANSI = "mbcs" if sys.platform == "win32" else "latin-1"

# CLSID del root storage para objetos "OLE Package" (Object Packager).
_CLSID_PACKAGE = "0003000C-0000-0000-C000-000000000046"

# Archivos de Office que se embeben como OLE NATIVO (la parte es el archivo tal
# cual, sin CFB): extensión -> (ProgID, content type). Cualquier otra extensión
# (.zip, .pdf, .txt, ...) va por la vía genérica "Package" (CFB + Ole10Native).
_OFFICE_NATIVO = {
    ".xlsx": ("Excel.Sheet.12",
              "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"),
    ".docx": ("Word.Document.12",
              "application/vnd.openxmlformats-officedocument.wordprocessingml.document"),
    ".pptx": ("PowerPoint.Show.12",
              "application/vnd.openxmlformats-officedocument.presentationml.presentation"),
}

# Streams de control \x01CompObj y \x03ObjInfo — bytes EXACTOS tomados de un
# oleObject.bin real producido por Word para un objeto "OLE Package". Son
# constantes (idénticos en todos los objetos Package), así que se copian
# literalmente en vez de re-derivarlos (ver docs/formato-ole-interno.md).
_COMPOBJ_PACKAGE = bytes.fromhex(
    "0100feff"                          # Reserved1 (0x0001) + Version (0xFFFE)
    "030a0000"                          # Reserved
    "ffffffff"                          # Reserved
    "0c00030000000000c000000000000046"  # CLSID {0003000C-...-46}
    "0c000000" "4f4c45205061636b61676500"  # AnsiUserType len=12 "OLE Package\0"
    "00000000"                          # AnsiClipboardFormat = 0
    "08000000" "5061636b61676500"       # Reserved1 str len=8 "Package\0"
    "f439b271"                          # UnicodeMarker
    "000000000000000000000000"          # campos Unicode (longitud 0)
)
_OBJINFO_PACKAGE = bytes.fromhex("400003000100")


def _guid_a_bytes(guid: str) -> bytes:
    """Convierte un GUID en formato texto ("XXXXXXXX-XXXX-XXXX-XXXX-XXXXXXXXXXXX")
    a su representación binaria estándar (la que usan CLSIDs en CFB/OLE):
    Data1 y Data2/Data3 en little-endian, Data4 tal cual (8 bytes)."""
    guid = guid.strip("{}")
    d1_s, d2_s, d3_s, d4a_s, d4b_s = guid.split("-")
    d1, d2, d3 = int(d1_s, 16), int(d2_s, 16), int(d3_s, 16)
    d4 = bytes.fromhex(d4a_s + d4b_s)
    return struct.pack("<IHH", d1, d2, d3) + d4


def _ole10native_from_parts(
    label_txt: str, filename_txt: str, temp_txt: str, contenido: bytes
) -> bytes:
    """Núcleo del builder del stream \x01Ole10Native, parametrizado por las
    cadenas (para poder validarlo reconstruyendo byte a byte un stream real
    de Word, ver `tests/test_embed.py`)."""
    # "ANSI string" en el sentido OLE = codepage ANSI del sistema (en Windows,
    # el códec "mbcs" resuelve automáticamente al codepage activo, p.ej.
    # cp1252). Usar ascii puro mutila acentos ("Sincronización" -> "?").
    label = label_txt.encode(_CODEC_ANSI, "replace") + b"\x00"
    filename = filename_txt.encode(_CODEC_ANSI, "replace") + b"\x00"
    temp_path = temp_txt.encode(_CODEC_ANSI, "replace") + b"\x00"

    def _uni(s: str) -> bytes:
        u = s.encode("utf-16-le")
        return struct.pack("<I", len(u) // 2) + u   # len en code units, sin null

    cuerpo = (
        struct.pack("<H", 0x0002)               # flags1
        + label
        + filename
        + struct.pack("<H", 0x0000)             # flags2
        + struct.pack("<H", 0x0003)             # reserved (real = 3)
        + struct.pack("<I", len(temp_path)) + temp_path
        + struct.pack("<I", len(contenido)) + contenido
        + _uni(temp_txt)                        # cola Unicode: tempPath
        + _uni(label_txt)                       #               label
        + _uni(filename_txt)                    #               fileName
    )
    total_size = len(cuerpo)
    return struct.pack("<I", total_size) + cuerpo


def _ole10native_stream(archivo: Path, contenido: bytes) -> bytes:
    """Construye el stream \x01Ole10Native que envuelve `contenido` (los
    bytes crudos del archivo a embeber), derivando label/fileName/tempPath
    a partir del NOMBRE de `archivo`.

    Privacidad: fileName/tempPath llevan solo el nombre del archivo, nunca
    su ruta absoluta ni el `%TEMP%` de quien genera el documento (ambos
    incluyen el nombre de usuario de Windows y la estructura de carpetas, y
    quedarían visibles para cualquiera que reciba el `.docx`). Word no los
    necesita para abrir el objeto: al hacer doble clic extrae `nativeData` a
    su propio directorio temporal."""
    archivo = Path(archivo)
    return _ole10native_from_parts(
        label_txt=archivo.name,
        filename_txt=archivo.name,
        temp_txt=archivo.name,
        contenido=contenido,
    )


def parsear_ole10native(data: bytes) -> dict:
    """Inverso de `_ole10native_stream`/`_ole10native_from_parts`: parsea un
    stream \x01Ole10Native (los bytes crudos, con el eventual relleno
    anti-ministream de cola, que se ignora porque los campos de longitud
    internos son autoritativos) y devuelve sus campos, incluyendo
    `native_data` (el archivo embebido tal cual). Usado en el round-trip
    SHA256 de los tests."""
    off = 0
    total_size = struct.unpack_from("<I", data, off)[0]; off += 4
    flags1 = struct.unpack_from("<H", data, off)[0]; off += 2

    def _asciiz(data: bytes, off: int) -> tuple[str, int]:
        fin = data.index(b"\x00", off)
        return data[off:fin].decode(_CODEC_ANSI, "replace"), fin + 1

    label, off = _asciiz(data, off)
    filename, off = _asciiz(data, off)
    flags2 = struct.unpack_from("<H", data, off)[0]; off += 2
    reserved = struct.unpack_from("<H", data, off)[0]; off += 2
    temp_path_len = struct.unpack_from("<I", data, off)[0]; off += 4
    temp_path = data[off:off + temp_path_len].rstrip(b"\x00").decode(_CODEC_ANSI, "replace")
    off += temp_path_len
    native_size = struct.unpack_from("<I", data, off)[0]; off += 4
    native_data = data[off:off + native_size]

    return {
        "total_size_declarado": total_size,
        "flags1": flags1,
        "label": label,
        "filename": filename,
        "flags2": flags2,
        "reserved": reserved,
        "temp_path": temp_path,
        "native_size": native_size,
        "native_data": native_data,
    }


def _oleobject_bin(archivo: Path) -> bytes:
    """Produce los bytes completos de oleObject.bin (el Compound File Binary)
    para embeber `archivo` como OLE Package, con los tres streams que usa un
    objeto Package real de Word: \x01CompObj, \x01Ole10Native y \x03ObjInfo."""
    archivo = Path(archivo)
    contenido = archivo.read_bytes()
    streams = {
        "\x01CompObj": _COMPOBJ_PACKAGE,
        "\x01Ole10Native": _ole10native_stream(archivo, contenido),
        "\x03ObjInfo": _OBJINFO_PACKAGE,
    }
    root_clsid = _guid_a_bytes(_CLSID_PACKAGE)
    return build_cfb(streams, root_clsid)
