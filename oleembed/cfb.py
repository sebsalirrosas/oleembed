"""
Escritor mínimo de Compound File Binary (CFB / OLE2) en Python puro (solo
`struct` de la stdlib). Ninguna dependencia externa.

Implementa el layout público documentado por Microsoft ([MS-CFB]: Compound
File Binary File Format) versión 3 (sectores de 512 bytes):

  - Header (512 bytes) con firma, versión, DIFAT embebido (109 entradas).
  - Uno o más sectores FAT (cadenas de sectores, 128 entradas de 4 bytes c/u).
  - Sectores DIFAT adicionales si hay más de 109 sectores FAT (archivos grandes).
  - Uno o más sectores de directorio (entradas de 128 bytes: Root Entry +
    streams).
  - Sectores de datos para cada stream.

Simplificación deliberada (aprobada en la metodología de la POC): NO se
implementa el MiniFAT / ministream. Para evitar que un stream pequeño (menor
al "Mini Stream Cutoff Size", 4096 bytes) tenga que vivir en el ministream
(que no existe aquí), se rellena su contenido con ceros hasta alcanzar el
cutoff antes de guardarlo. El padding queda "dentro" del stream pero es
inocuo: el contenido real (p. ej. el stream \x01Ole10Native) lleva sus
propios campos de longitud internos, así que un lector correcto (Word,
olefile) ignora el relleno de cola. Ver `docs/formato-ole-interno.md` para
el detalle de cómo se confirmó esto empíricamente.

El árbol rojo-negro de directorio se construye como un BST válido (mismo
orden de comparación que exige el spec: primero por longitud de nombre,
luego por valor) pero SIN balancear ni fijar colores reales (todas las
entradas usadas se marcan "negro"). Esto es una simplificación común y
ampliamente usada por escritores de CFB no oficiales: los lectores
(incluido el motor de OLE de Windows/Word y `olefile`) recorren la
estructura de enlaces para ubicar streams por nombre; no validan el
balance/color del árbol rojo-negro para lectura.
"""

from __future__ import annotations

import math
import struct
from dataclasses import dataclass, field

SECTOR_SIZE = 512
MINI_CUTOFF = 4096

FREESECT = 0xFFFFFFFF
ENDOFCHAIN = 0xFFFFFFFE
FATSECT = 0xFFFFFFFD
DIFSECT = 0xFFFFFFFC
NOSTREAM = 0xFFFFFFFF

HEADER_SIGNATURE = bytes.fromhex("D0CF11E0A1B11AE1")

# Object types de entrada de directorio
_OT_UNKNOWN = 0
_OT_STORAGE = 1
_OT_STREAM = 2
_OT_ROOT = 5


def _pack_name(name: str) -> tuple[bytes, int]:
    """UTF-16LE + null terminator, en campo fijo de 64 bytes; y su longitud
    declarada (incluye el terminador null), como exige el spec."""
    if not name:
        return b"\x00" * 64, 0
    raw = name.encode("utf-16-le") + b"\x00\x00"
    if len(raw) > 64:
        raise ValueError(f"nombre de stream demasiado largo: {name!r}")
    return raw + b"\x00" * (64 - len(raw)), len(raw)


def _pack_dir_entry(
    name: str,
    object_type: int,
    color_black: bool,
    left_id: int,
    right_id: int,
    child_id: int,
    clsid: bytes,
    start_sector: int,
    stream_size: int,
) -> bytes:
    name_bytes, name_len = _pack_name(name)
    assert len(clsid) == 16
    return struct.pack(
        "<64sHBBIII16sIQQIQ",
        name_bytes,
        name_len,
        object_type,
        1 if color_black else 0,
        left_id,
        right_id,
        child_id,
        clsid,
        0,          # state bits
        0,          # creation time (FILETIME) - no usado
        0,          # modified time (FILETIME) - no usado
        start_sector,
        stream_size,
    )


@dataclass
class _StreamPlan:
    name: str
    logical_data: bytes   # datos reales + relleno anti-ministream (si aplica)
    sector_indices: list[int] = field(default_factory=list)


def build_cfb(streams: "dict[str, bytes]", root_clsid: bytes) -> bytes:
    """Construye un Compound File Binary mínimo con los streams dados
    (nombres tipo "\x01Ole10Native"), todos como hijos directos del Root
    Entry. `root_clsid` son los 16 bytes crudos del CLSID del root storage.

    Maneja tamaños arbitrarios de archivo: agrega sectores FAT y, si hacen
    falta más de 109 (>~6.8 MB de datos), sectores DIFAT adicionales.
    """
    assert len(root_clsid) == 16

    # Orden que exige el spec para que el árbol rojo-negro sea un BST válido:
    # primero por longitud de nombre, luego por valor. Se ordena aquí (no se
    # confía en el orden de inserción del llamador) para que el recorrido
    # binario que hacen los lectores estrictos (el motor OLE nativo de
    # Windows, no solo `olefile`) encuentre cada entrada correctamente.
    nombres_ordenados = sorted(streams.keys(), key=lambda n: (len(n), n))

    plans: list[_StreamPlan] = []
    for name in nombres_ordenados:
        data = streams[name]
        if len(data) < MINI_CUTOFF:
            data = data + b"\x00" * (MINI_CUTOFF - len(data))
        plans.append(_StreamPlan(name=name, logical_data=data))

    num_dir_entries = 1 + len(plans)
    entries_per_dir_sector = SECTOR_SIZE // 128
    num_dir_sectors = max(1, math.ceil(num_dir_entries / entries_per_dir_sector))
    num_dir_entries_padded = num_dir_sectors * entries_per_dir_sector

    # --- Árbol BST válido: root.child -> primer stream (el "menor"); cada
    # entrada usa su puntero .right para encadenar al siguiente en orden
    # ascendente. Como `plans` ya está ordenado ascendentemente, esto
    # respeta la invariante de BST (right-child siempre "mayor" que su
    # padre) sin necesidad de balancear el árbol.
    stream_dir_ids = list(range(1, 1 + len(plans)))  # id 0 = Root Entry

    # --- Sectores de datos por stream
    for p in plans:
        n_sectors = max(1, math.ceil(len(p.logical_data) / SECTOR_SIZE))
        p.n_sectors = n_sectors  # type: ignore[attr-defined]

    non_fat_sectors = num_dir_sectors + sum(p.n_sectors for p in plans)  # type: ignore[attr-defined]

    # --- Resolver iterativamente cuántos sectores FAT (y DIFAT de overflow)
    # hacen falta, dado que ellos mismos ocupan sectores que también deben
    # estar cubiertos por el FAT.
    num_fat = 1
    while True:
        num_difat_overflow = 0
        if num_fat > 109:
            num_difat_overflow = math.ceil((num_fat - 109) / 127)
        total_needing_fat = non_fat_sectors + num_fat + num_difat_overflow
        needed_fat = math.ceil(total_needing_fat / 128)
        if needed_fat == num_fat:
            break
        num_fat = needed_fat

    # --- Asignación de índices de sector (0-based, tras el header)
    idx = 0
    difat_overflow_indices = list(range(idx, idx + num_difat_overflow))
    idx += num_difat_overflow
    fat_sector_indices = list(range(idx, idx + num_fat))
    idx += num_fat
    dir_sector_indices = list(range(idx, idx + num_dir_sectors))
    idx += num_dir_sectors
    for p in plans:
        n = p.n_sectors  # type: ignore[attr-defined]
        p.sector_indices = list(range(idx, idx + n))
        idx += n
    total_sectors = idx

    # --- Construir el arreglo FAT completo
    fat = [FREESECT] * total_sectors
    for i in difat_overflow_indices:
        fat[i] = DIFSECT
    for i in fat_sector_indices:
        fat[i] = FATSECT
    _chain(fat, dir_sector_indices)
    for p in plans:
        _chain(fat, p.sector_indices)

    # --- Serializar sectores FAT
    fat_bytes = b"".join(struct.pack("<I", v) for v in fat)
    fat_bytes += b"\xff" * (num_fat * SECTOR_SIZE - len(fat_bytes))  # FREESECT padding

    # --- Serializar sectores DIFAT de overflow (si los hay)
    difat_overflow_bytes = b""
    if num_difat_overflow:
        remaining = fat_sector_indices[109:]
        for i, sec in enumerate(difat_overflow_indices):
            chunk = remaining[i * 127 : (i + 1) * 127]
            entries = list(chunk) + [FREESECT] * (127 - len(chunk))
            next_sector = (
                difat_overflow_indices[i + 1]
                if i + 1 < len(difat_overflow_indices)
                else ENDOFCHAIN
            )
            difat_overflow_bytes += b"".join(struct.pack("<I", v) for v in entries)
            difat_overflow_bytes += struct.pack("<I", next_sector)

    # --- Serializar directorio
    dir_entries_bytes = []
    # Root Entry (id 0)
    root_child = stream_dir_ids[0] if stream_dir_ids else NOSTREAM
    dir_entries_bytes.append(
        _pack_dir_entry(
            "Root Entry", _OT_ROOT, True,
            NOSTREAM, NOSTREAM, root_child,
            root_clsid, ENDOFCHAIN, 0,
        )
    )
    for i, p in enumerate(plans):
        right = stream_dir_ids[i + 1] if i + 1 < len(stream_dir_ids) else NOSTREAM
        dir_entries_bytes.append(
            _pack_dir_entry(
                p.name, _OT_STREAM, True,
                NOSTREAM, right, NOSTREAM,
                # OJO: el tamaño declarado debe ser el tamaño FÍSICO ya
                # relleno (>= MINI_CUTOFF), no el tamaño lógico original.
                # Un lector conforme al spec decide FAT normal vs MiniFAT
                # comparando ESTE campo contra el cutoff del header; si
                # aquí pusiéramos el tamaño lógico (pre-relleno) y este es
                # < cutoff, el lector buscaría el stream en el ministream
                # (que no existe) y leería 0 bytes. El contenido lógico
                # real se recupera igual, vía los campos de longitud
                # internos de Ole10Native/CompObj (ver oleembed/ole.py).
                b"\x00" * 16, p.sector_indices[0], len(p.logical_data),
            )
        )
    for _ in range(num_dir_entries_padded - num_dir_entries):
        dir_entries_bytes.append(
            _pack_dir_entry("", _OT_UNKNOWN, False, NOSTREAM, NOSTREAM, NOSTREAM, b"\x00" * 16, 0, 0)
        )
    dir_bytes = b"".join(dir_entries_bytes)
    assert len(dir_bytes) == num_dir_sectors * SECTOR_SIZE

    # --- Serializar datos de cada stream (con padding al límite de sector)
    stream_data_bytes = b""
    for p in plans:
        data = p.logical_data
        pad = (-len(data)) % SECTOR_SIZE
        stream_data_bytes += data + b"\x00" * pad

    # --- Header
    first_dir_sector = dir_sector_indices[0]
    difat_header = fat_sector_indices[:109] + [FREESECT] * max(0, 109 - len(fat_sector_indices))
    first_difat_sector = difat_overflow_indices[0] if difat_overflow_indices else ENDOFCHAIN

    header = struct.pack(
        "<8s16sHHHHH6sIIIIIIIII",
        HEADER_SIGNATURE,
        b"\x00" * 16,          # header CLSID (no usado)
        0x003E,                # minor version
        0x0003,                # major version (v3, sectores de 512)
        0xFFFE,                # byte order (little endian)
        0x0009,                # sector shift (2^9 = 512)
        0x0006,                # mini sector shift (2^6 = 64) - no se usa
        b"\x00" * 6,           # reserved
        0,                     # num directory sectors (debe ser 0 en v3)
        num_fat,               # num FAT sectors
        first_dir_sector,      # first directory sector location
        0,                     # transaction signature (no usado)
        MINI_CUTOFF,           # mini stream cutoff size
        ENDOFCHAIN,            # first mini FAT sector (no hay minifat)
        0,                     # num mini FAT sectors
        first_difat_sector,    # first DIFAT sector location
        num_difat_overflow,    # num DIFAT sectors
    )
    header += b"".join(struct.pack("<I", v) for v in difat_header)
    assert len(header) == SECTOR_SIZE

    out = (
        header
        + difat_overflow_bytes
        + fat_bytes
        + dir_bytes
        + stream_data_bytes
    )
    assert len(out) == SECTOR_SIZE + total_sectors * SECTOR_SIZE
    return out


def _chain(fat: list[int], sector_indices: list[int]) -> None:
    for a, b in zip(sector_indices, sector_indices[1:]):
        fat[a] = b
    if sector_indices:
        fat[sector_indices[-1]] = ENDOFCHAIN


# ---------------------------------------------------------------------------
# Lector mínimo (espejo del escritor de arriba), también stdlib puro. Se usa
# en los tests (round-trip byte-perfecto) para no depender de `olefile` en
# nada que se pudiera considerar "runtime" de la librería. Soporta lo mismo
# que el escritor: múltiples sectores FAT y overflow de DIFAT; NO soporta
# MiniFAT (nuestro escritor nunca lo usa).
# ---------------------------------------------------------------------------


@dataclass
class DirEntry:
    name: str
    object_type: int
    left: int
    right: int
    child: int
    clsid: str
    start_sector: int
    size: int


def _sector(data: bytes, index: int, sector_size: int = SECTOR_SIZE) -> bytes:
    off = SECTOR_SIZE + index * sector_size
    return data[off : off + sector_size]


def _read_fat_chain(fat: list[int], start: int) -> list[int]:
    chain = []
    cur = start
    seen = set()
    while cur != ENDOFCHAIN and cur not in (FREESECT, FATSECT, DIFSECT):
        if cur in seen:
            raise ValueError("ciclo detectado en la cadena FAT")
        seen.add(cur)
        chain.append(cur)
        cur = fat[cur]
    return chain


def _parse_header(data: bytes) -> dict:
    if data[:8] != HEADER_SIGNATURE:
        raise ValueError("firma CFB inválida")
    (
        _sig, _clsid, _minor, major, _byteorder, sector_shift, _minisec_shift,
        _reserved, _num_dir_sectors, num_fat, first_dir_sector, _txn,
        _mini_cutoff, _first_minifat, _num_minifat, first_difat, num_difat,
    ) = struct.unpack("<8s16sHHHHH6sIIIIIIIII", data[:76])
    if (1 << sector_shift) != SECTOR_SIZE:
        raise ValueError("solo se soporta sector_shift=9 (512 bytes)")
    difat_header = list(struct.unpack("<109I", data[76:76 + 109 * 4]))
    return {
        "num_fat": num_fat,
        "first_dir_sector": first_dir_sector,
        "first_difat": first_difat,
        "num_difat": num_difat,
        "difat_header": difat_header,
    }


def read_cfb_stream(data: bytes, stream_name: str) -> bytes:
    """Dado un Compound File Binary completo (bytes), localiza y devuelve el
    contenido íntegro (tal como fue declarado, ya con el eventual relleno
    anti-ministream) del stream `stream_name` (p.ej. "\x01Ole10Native")."""
    h = _parse_header(data)

    # --- reconstruir la lista de sectores FAT (embebidos en el header +
    # overflow en sectores DIFAT si hiciera falta)
    fat_sector_indices = [v for v in h["difat_header"] if v != FREESECT]
    if h["num_difat"]:
        cur = h["first_difat"]
        while cur != ENDOFCHAIN:
            sec = _sector(data, cur)
            entries = struct.unpack("<127I", sec[:127 * 4])
            fat_sector_indices += [v for v in entries if v != FREESECT]
            (cur,) = struct.unpack("<I", sec[127 * 4:127 * 4 + 4])
    fat_sector_indices = fat_sector_indices[: h["num_fat"]]

    # --- reconstruir el arreglo FAT completo
    fat: list[int] = []
    for sec_idx in fat_sector_indices:
        sec = _sector(data, sec_idx)
        fat.extend(struct.unpack("<128I", sec))

    # --- reunir todos los sectores de directorio y parsear las entradas
    dir_sectors = _read_fat_chain(fat, h["first_dir_sector"])
    dir_bytes = b"".join(_sector(data, i) for i in dir_sectors)

    entries: list[DirEntry] = []
    for off in range(0, len(dir_bytes), 128):
        chunk = dir_bytes[off : off + 128]
        (name_raw, name_len, obj_type, _color, left, right, child, clsid_raw,
         _state, _ctime, _mtime, start_sector, size) = struct.unpack(
            "<64sHBBIII16sIQQIQ", chunk
        )
        name = name_raw[: max(0, name_len - 2)].decode("utf-16-le") if name_len else ""
        clsid = (
            "{:08x}-{:04x}-{:04x}-{}-{}".format(
                *struct.unpack("<IHH", clsid_raw[:8]),
                clsid_raw[8:10].hex(), clsid_raw[10:16].hex(),
            )
            if any(clsid_raw)
            else ""
        )
        entries.append(DirEntry(name, obj_type, left, right, child, clsid, start_sector, size))

    by_name = {e.name: e for e in entries if e.object_type in (_OT_STREAM, _OT_STORAGE, _OT_ROOT)}
    if stream_name not in by_name:
        raise KeyError(f"stream no encontrado: {stream_name!r} (disponibles: {list(by_name)})")
    entry = by_name[stream_name]

    chain = _read_fat_chain(fat, entry.start_sector)
    raw = b"".join(_sector(data, i) for i in chain)
    return raw[: entry.size]
