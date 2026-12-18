"""Tests de `oleembed.embeber_anexos`: chequeos estructurales del `.docx`
resultante (N objetos OLE, content types, relaciones) + round-trip SHA256 de
cada archivo embebido contra su original + que los iconos EMF embebidos
realmente se vean (oráculo GDI).

Autocontenido: genera sus propios `.docx` base y anexos de muestra (xlsx,
zip, pdf) dentro de fixtures de pytest -- no depende de nada fuera de este
archivo ni del proyecto padre.

El chequeo con Word COM (`Documents.Open`, solo lectura) es OPCIONAL: se
salta si no hay `pywin32` instalado (`pytest.importorskip`). NUNCA usa
`OLEFormat.DoVerb`/`SaveAs` (se cuelgan con Word real) -- solo abre el
documento, cuenta los `InlineShapes` y lo cierra; al final mata el WINWORD
que haya lanzado el propio test, si quedó huérfano (COM a veces lo deja
vivo pese a `Quit()`), sin tocar los Word que ya estuvieran abiertos.
"""
from __future__ import annotations

import hashlib
import re
import struct
import subprocess
import sys
import zipfile
from io import BytesIO
from pathlib import Path

import pytest
from docx import Document

from oleembed import embeber_anexos
from oleembed.cfb import read_cfb_stream
from oleembed.ole import parsear_ole10native

# --- generación de anexos de muestra (autocontenida) ------------------------


def _pdf_minimo() -> bytes:
    """PDF mínimo válido (1 página, texto), construido a mano en stdlib pura
    (ver `examples/crear_pdf_muestra.py` para la versión CLI/comentada)."""
    contenido_stream = b"BT /F1 18 Tf 20 50 Td (oleembed - test) Tj ET"
    objetos = [
        b"<< /Type /Catalog /Pages 2 0 R >>",
        b"<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
        b"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 200 100] "
        b"/Resources << /Font << /F1 4 0 R >> >> /Contents 5 0 R >>",
        b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>",
        b"<< /Length %d >>\nstream\n%s\nendstream" % (len(contenido_stream), contenido_stream),
    ]
    out = bytearray(b"%PDF-1.4\n%\xe2\xe3\xcf\xd3\n")
    offsets = [0]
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


def _xlsx_minimo() -> bytes:
    """Un `.xlsx` real mínimo (usa `openpyxl`, dependencia de test/dev)."""
    from openpyxl import Workbook

    wb = Workbook()
    ws = wb.active
    ws["A1"] = "hola"
    buf = BytesIO()
    wb.save(buf)
    return buf.getvalue()


def _zip_minimo() -> bytes:
    buf = BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("archivo.txt", "contenido de prueba\n")
    return buf.getvalue()


@pytest.fixture
def anexos(tmp_path: Path) -> dict[str, Path]:
    """Crea, dentro de `tmp_path`, los tres anexos de muestra (1 xlsx + 1 zip
    + 1 pdf) usados por los tests de esta suite. Devuelve
    {nombre_archivo: ruta}, en el orden en que se embeben."""
    datos = {
        "Reporte.xlsx": _xlsx_minimo(),
        "Sincronización.zip": _zip_minimo(),
        "muestra.pdf": _pdf_minimo(),
    }
    rutas = {}
    for nombre, data in datos.items():
        ruta = tmp_path / nombre
        ruta.write_bytes(data)
        rutas[nombre] = ruta
    return rutas


@pytest.fixture
def docx_base(tmp_path: Path) -> Path:
    """`.docx` base con el placeholder por defecto ("OLE_AQUI")."""
    ruta = tmp_path / "_base.docx"
    doc = Document()
    doc.add_heading("Test oleembed", level=1)
    doc.add_paragraph("OLE_AQUI")
    doc.save(str(ruta))
    return ruta


@pytest.fixture
def salida_docx(tmp_path: Path, docx_base: Path, anexos: dict[str, Path]) -> Path:
    salida = tmp_path / "salida.docx"
    embeber_anexos(docx_base, list(anexos.values()), salida)
    return salida


# --- helpers de verificación --------------------------------------------


def _native_de_bin_independiente(binb: bytes) -> bytes:
    """Extrae `nativeData` de un `oleObject*.bin` (CFB) usando `olefile`
    (parser independiente de terceros, NO el `oleembed.cfb` propio) para que
    el round-trip no sea circular. Solo se llama si `olefile` está instalado
    (ver `test_roundtrip_sha256_por_anexo`)."""
    import olefile

    raw = olefile.OleFileIO(BytesIO(binb)).openstream("\x01Ole10Native").read()
    off = 4 + 2
    for _ in range(2):  # saltar label y fileName (ASCIIZ)
        off = raw.index(b"\x00", off) + 1
    off += 2 + 2
    tplen = struct.unpack_from("<I", raw, off)[0]
    off += 4 + tplen
    nsize = struct.unpack_from("<I", raw, off)[0]
    off += 4
    return raw[off:off + nsize]


def _native_de_bin_propio(binb: bytes) -> bytes:
    """Igual que arriba, pero con el lector CFB propio (`oleembed.cfb`) +
    `oleembed.ole.parsear_ole10native`. Sirve de verificación adicional
    (además de la independiente con `olefile`) de que nuestro escritor y
    lector son consistentes entre sí."""
    raw = read_cfb_stream(binb, "\x01Ole10Native")
    return parsear_ole10native(raw)["native_data"]


def _pids_winword() -> set[int]:
    """PIDs de los procesos WINWORD.EXE vivos en este momento."""
    out = subprocess.run(
        ["tasklist", "/FI", "IMAGENAME eq WINWORD.EXE", "/FO", "CSV", "/NH"],
        capture_output=True, text=True,
    ).stdout
    pids = set()
    for linea in out.splitlines():
        campos = [c.strip('"') for c in linea.split('","')]
        if len(campos) > 1 and campos[1].isdigit():
            pids.add(int(campos[1]))
    return pids


def _matar_winword(previos: set[int]) -> None:
    """Mata SOLO los WINWORD.EXE que no existían antes de lanzar el test (el
    huérfano que a veces deja COM), nunca los Word que el desarrollador ya
    tenía abiertos (podría perder trabajo sin guardar)."""
    for pid in _pids_winword() - previos:
        subprocess.run(["taskkill", "/PID", str(pid), "/F"], capture_output=True)


# --- tests ---------------------------------------------------------------


def test_estructura_del_paquete(salida_docx: Path, anexos: dict[str, Path]) -> None:
    with zipfile.ZipFile(salida_docx) as z:
        nombres = z.namelist()
        doc = z.read("word/document.xml").decode("utf-8")
        content_types = z.read("[Content_Types].xml").decode("utf-8")
        rels = z.read("word/_rels/document.xml.rels").decode("utf-8")
        embeds = [n for n in nombres if n.startswith("word/embeddings/")]
        iconos = [n for n in nombres if n.startswith("word/media/oleicon")]

    n = len(anexos)
    assert doc.count("<w:object") == n
    assert "OLE_AQUI" not in doc
    assert doc.count('ProgID="Excel.Sheet.12"') == 1   # el .xlsx
    assert doc.count('ProgID="Package"') == 2          # el .zip + el .pdf
    assert len(embeds) == n
    assert len(iconos) == n
    assert 'Extension="emf"' in content_types
    assert 'Extension="bin"' in content_types
    assert "/word/embeddings/oleObject1.xlsx" in content_types
    assert rels.count("<Relationship") >= 2 * n  # 1 ole + 1 icono por anexo


def test_roundtrip_sha256_por_anexo(salida_docx: Path, anexos: dict[str, Path]) -> None:
    with zipfile.ZipFile(salida_docx) as z:
        embeds = {n: z.read(n) for n in z.namelist() if n.startswith("word/embeddings/")}

    sha_esperados = {hashlib.sha256(p.read_bytes()).hexdigest() for p in anexos.values()}

    sha_obtenidos_propio = set()
    for nombre, data in embeds.items():
        emb = data if nombre.endswith(".xlsx") else _native_de_bin_propio(data)
        sha_obtenidos_propio.add(hashlib.sha256(emb).hexdigest())
    assert sha_obtenidos_propio == sha_esperados

    try:
        import olefile  # noqa: F401
    except ImportError:
        return  # verificación independiente opcional; ya se probó arriba con el lector propio

    sha_obtenidos_indep = set()
    for nombre, data in embeds.items():
        emb = data if nombre.endswith(".xlsx") else _native_de_bin_independiente(data)
        sha_obtenidos_indep.add(hashlib.sha256(emb).hexdigest())
    assert sha_obtenidos_indep == sha_esperados


def test_placeholder_configurable(tmp_path: Path, anexos: dict[str, Path]) -> None:
    """`embeber_anexos` acepta un `placeholder` distinto del default
    ("OLE_AQUI")."""
    base = tmp_path / "_base_custom.docx"
    doc = Document()
    doc.add_paragraph("MI_MARCADOR")
    doc.save(str(base))

    salida = tmp_path / "salida_custom.docx"
    embeber_anexos(base, list(anexos.values()), salida, placeholder="MI_MARCADOR")

    with zipfile.ZipFile(salida) as z:
        doc_xml = z.read("word/document.xml").decode("utf-8")
    assert doc_xml.count("<w:object") == len(anexos)
    assert "MI_MARCADOR" not in doc_xml


def test_no_filtra_rutas_absolutas(salida_docx: Path, anexos: dict[str, Path]) -> None:
    """Privacidad: los streams \\x01Ole10Native guardan solo el nombre del
    archivo, nunca su ruta absoluta ni el `%TEMP%` de quien generó el
    documento (ambos incluyen el nombre de usuario de Windows)."""
    nombres = set(anexos)
    with zipfile.ZipFile(salida_docx) as z:
        bins = [z.read(n) for n in z.namelist() if n.endswith(".bin")]
    assert bins
    for binb in bins:
        raw = read_cfb_stream(binb, "\x01Ole10Native")
        campos = parsear_ole10native(raw)
        assert campos["filename"] in nombres
        assert campos["temp_path"] in nombres
        # ni en la parte ANSI ni en la cola Unicode (los anexos viven bajo
        # tests/_work/, ver conftest.py)
        metadatos = raw.replace(campos["native_data"], b"")
        for ruta in (str(Path.home()), str(Path(__file__).parent)):
            assert ruta.encode("utf-16-le") not in metadatos
            assert ruta.encode("latin-1", "replace") not in metadatos


def test_placeholder_ausente_lanza(tmp_path: Path, anexos: dict[str, Path]) -> None:
    """Sin el placeholder en la plantilla se lanza `ValueError` (antes se
    generaba en silencio un `.docx` con las partes pero sin los objetos)."""
    base = tmp_path / "_base_sin_marcador.docx"
    doc = Document()
    doc.add_paragraph("sin marcador")
    doc.save(str(base))

    salida = tmp_path / "salida.docx"
    with pytest.raises(ValueError, match="OLE_AQUI"):
        embeber_anexos(base, list(anexos.values()), salida)
    assert not salida.exists()


def test_no_pisa_partes_existentes(tmp_path: Path, docx_base: Path, anexos: dict[str, Path]) -> None:
    """Si la plantilla ya trae objetos OLE (p.ej. salida de una corrida
    previa), los nuevos usan rIds y nombres de parte libres en vez de
    sobrescribir los existentes."""
    previa = tmp_path / "previa.docx"
    embeber_anexos(docx_base, list(anexos.values()), previa)
    # la salida previa como plantilla, con un nuevo placeholder al final
    with zipfile.ZipFile(previa) as z:
        contenido = {n: z.read(n) for n in z.namelist()}
    doc = contenido["word/document.xml"].decode("utf-8")
    doc = doc.replace("</w:body>", "<w:p><w:r><w:t>OLE_AQUI</w:t></w:r></w:p></w:body>", 1)
    contenido["word/document.xml"] = doc.encode("utf-8")
    base2 = tmp_path / "base2.docx"
    with zipfile.ZipFile(base2, "w") as z:
        for n, d in contenido.items():
            z.writestr(n, d)

    salida = tmp_path / "salida2.docx"
    embeber_anexos(base2, list(anexos.values()), salida)

    n = len(anexos)
    with zipfile.ZipFile(salida) as z:
        nombres = z.namelist()
        doc_xml = z.read("word/document.xml").decode("utf-8")
        rels = z.read("word/_rels/document.xml.rels").decode("utf-8")
    assert len(nombres) == len(set(nombres))
    assert doc_xml.count("<w:object") == 2 * n
    assert len([x for x in nombres if x.startswith("word/embeddings/")]) == 2 * n
    assert len([x for x in nombres if x.startswith("word/media/oleicon")]) == 2 * n
    ids = re.findall(r'Id="([^"]+)"', rels)
    assert len(ids) == len(set(ids))
    for attr in ("ShapeID", "ObjectID"):
        valores = re.findall(attr + r'="([^"]+)"', doc_xml)
        assert len(valores) == len(set(valores)) == 2 * n


@pytest.mark.skipif(sys.platform != "win32", reason="requiere GDI de Windows")
def test_iconos_embebidos_renderizan(salida_docx: Path) -> None:
    """Cada icono EMF embebido en el `.docx` de salida se ve de verdad
    (oráculo GDI: `SetEnhMetaFileBits` + `PlayEnhMetaFile` sobre un DIB
    centinela) -- no hace falta abrir Word para confirmar que no está en
    blanco."""
    from _oraculo_emf import EMFInvalido, render_y_analizar
    from oleembed.icons import dimensiones_lienzo

    w_px, h_px = dimensiones_lienzo()
    with zipfile.ZipFile(salida_docx) as z:
        iconos = [n for n in z.namelist() if n.startswith("word/media/oleicon")]
        assert iconos
        for nombre in iconos:
            data = z.read(nombre)
            try:
                r = render_y_analizar(data, w_px * 4, h_px * 4)
            except EMFInvalido as exc:
                pytest.fail(f"{nombre}: EMF rechazado por GDI ({exc})")
            assert r["veredicto_ok"], f"{nombre}: no muestra contenido (EMF en blanco)"


def test_word_com_reconoce_los_objetos(salida_docx: Path, anexos: dict[str, Path]) -> None:
    """Verificación opcional con Word COM real: abre el `.docx` (solo
    lectura, `Documents.Open` -- NUNCA `DoVerb`/`SaveAs`, que se cuelgan) y
    confirma que Word reconoce los N objetos OLE con su ProgID correcto. Se
    salta si no hay `pywin32` instalado.

    También se salta (en vez de fallar) ante un `pywintypes.com_error` al
    intentar abrir el documento: en algunos entornos sandboxeados la
    automatización COM de Word queda bloqueada por completo (falla incluso
    para abrir un `.docx` sin ningún objeto OLE) por motivos ajenos a esta
    librería -- ver el caveat en `README.md`. La corrección del formato ya
    está cubierta, de forma independiente, por
    `test_estructura_del_paquete`, `test_roundtrip_sha256_por_anexo` y
    `test_iconos_embebidos_renderizan`."""
    win32 = pytest.importorskip("win32com.client")
    import pywintypes

    pids_previos = _pids_winword()
    try:
        word = win32.DispatchEx("Word.Application")
    except pywintypes.com_error as exc:
        pytest.skip(f"Word no está instalado/registrado (p.ej. en CI): {exc}")
    word.Visible = False
    word.DisplayAlerts = 0
    try:
        try:
            doc = word.Documents.Open(str(salida_docx), False, True)
        except pywintypes.com_error as exc:
            pytest.skip(
                "Word COM rechazó Documents.Open en este entorno "
                f"(automatización de Word no disponible/bloqueada): {exc}"
            )
        try:
            total = doc.InlineShapes.Count
            progids = []
            for i in range(total):
                sh = doc.InlineShapes.Item(i + 1)
                es_ole = sh.Type == 1  # wdInlineShapeEmbeddedOLEObject
                progids.append(sh.OLEFormat.ProgID if es_ole else None)
        finally:
            doc.Close(False)
    finally:
        try:
            word.Quit()
        finally:
            _matar_winword(pids_previos)

    assert total == len(anexos)
    assert all(progids)
    assert progids.count("Excel.Sheet.12") == 1
    assert progids.count("Package") == 2
