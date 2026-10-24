"""
API pública de `oleembed`: `embeber_anexos`.

Embebe una lista de archivos como objetos OLE (mostrados como icono) dentro
de un `.docx`, SIN usar Word ni COM en runtime. Técnica: se parte de un
`.docx` base (creado con `python-docx` o cualquier herramienta, sin Word) que
contiene un párrafo placeholder, y se hace "cirugía" sobre el paquete ZIP que
es un `.docx`: se añaden las partes embebidas, los iconos, los content types
y las relaciones, y se reemplaza el párrafo del placeholder por un markup
`<w:object>` por archivo.

- Archivos de Office (`.xlsx`/`.docx`/`.pptx`) se embeben como OLE **nativo**
  (el archivo se guarda tal cual como parte del paquete OOXML).
- Cualquier otro archivo (`.zip`, `.pdf`, `.txt`, ...) se embebe como OLE
  genérico **"Package"** (Compound File Binary con streams `\x01CompObj`,
  `\x01Ole10Native`, `\x03ObjInfo` — ver `oleembed.ole`).

Cada objeto obtiene su propio icono real (según el tipo de archivo, ver
`oleembed.icons`) con el nombre de archivo como etiqueta debajo, e
identificadores únicos (rId, ShapeID, ObjectID, nombre de parte).

Ver `docs/formato-ole-interno.md` para el detalle profundo del formato OLE
interno (layout del stream `\x01Ole10Native`, internals del CFB, iconos EMF).
"""

from __future__ import annotations

import re
import zipfile
from pathlib import Path
from typing import Iterable

from .icons import icono_emf, dimensiones_lienzo
from .ole import _OFFICE_NATIVO, _oleobject_bin

# Placeholder por defecto que `embeber_anexos` busca y reemplaza en el
# `.docx` base. Configurable vía el parámetro `placeholder`.
PLACEHOLDER_DEFAULT = "OLE_AQUI"

_REL_PACKAGE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/package"
_REL_IMAGE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"

# Content type/relación para el objeto OLE genérico "Package" (.bin = CFB).
# Ambos son estándar OOXML (ECMA-376), no específicos de esta librería.
_CT_OLEOBJECT = "application/vnd.openxmlformats-officedocument.oleObject"
_REL_OLEOBJECT = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject"

# Namespaces VML que Word necesita para <v:shape>/<o:OLEObject>
_NS_EXTRA = {
    "xmlns:v": "urn:schemas-microsoft-com:vml",
    "xmlns:o": "urn:schemas-microsoft-com:office:office",
    "xmlns:w10": "urn:schemas-microsoft-com:office:word",
}

# Ancho "base" (pt) del recuadro <v:shape> para el objeto OLE (icono real +
# etiqueta con el nombre de archivo, ver `oleembed.icons.icono_emf`). NO es
# un valor fijo de alto: el alto se DERIVA de la relación de aspecto real
# del EMF grabado (`icons.dimensiones_lienzo()`), para que el recuadro nunca
# quede desproporcionado respecto al contenido (aplastado o estirado).
_ANCHO_PT_OBJETO = 54.0


def _dimensiones_pt(ancho_pt: float = _ANCHO_PT_OBJETO) -> tuple[float, float]:
    """(ancho_pt, alto_pt) para el `v:shape` del objeto OLE, con la MISMA
    relación de aspecto que `icons.dimensiones_lienzo()` (el lienzo
    icono+etiqueta que de verdad graba `icons.icono_emf`). Si el `v:shape`
    declarara otra relación de aspecto, Word escalaría el EMF de forma NO
    uniforme para llenar el recuadro (se vería aplastado/estirado) — este
    helper evita justamente eso, derivando el alto en vez de hardcodearlo
    junto al ancho por separado (lo que podría desincronizarse si
    `icons.py` cambia sus proporciones)."""
    ancho_px, alto_px = dimensiones_lienzo()
    alto_pt = round(ancho_pt * alto_px / ancho_px, 1)
    return round(ancho_pt, 1), alto_pt


def _asegurar_ns(xml: str) -> str:
    """Añade los namespaces VML (v, o, w10) al elemento raíz <w:document> si faltan."""
    m = re.search(r"<w:document\b[^>]*>", xml)
    tag = m.group(0)
    extra = "".join(f' {k}="{v}"' for k, v in _NS_EXTRA.items() if k not in tag)
    return xml.replace(tag, tag[:-1] + extra + ">", 1) if extra else xml


def _markup_objeto(shape_id: str, obj_id: str, rid_ole: str, rid_img: str,
                    prog_id: str,
                    ancho_pt: float | None = None, alto_pt: float | None = None) -> str:
    """Un objeto OLE (icono real + etiqueta con el nombre de archivo) en su
    propio párrafo. Si no se pasan `ancho_pt`/`alto_pt` explícitos, se
    derivan con `_dimensiones_pt()` (misma relación de aspecto que el EMF
    real de `icons.icono_emf`)."""
    if ancho_pt is None or alto_pt is None:
        ancho_pt, alto_pt = _dimensiones_pt()
    return (
        f'<w:p><w:r><w:object w:dxaOrig="{round(ancho_pt * 20)}" w:dyaOrig="{round(alto_pt * 20)}">'
        f'<v:shape id="{shape_id}" type="#_x0000_t75" '
        f'style="width:{ancho_pt:.1f}pt;height:{alto_pt:.1f}pt" o:ole="">'
        f'<v:imagedata r:id="{rid_img}" o:title=""/></v:shape>'
        f'<o:OLEObject Type="Embed" ProgID="{prog_id}" ShapeID="{shape_id}" '
        f'DrawAspect="Icon" ObjectID="{obj_id}" r:id="{rid_ole}"/>'
        f'</w:object></w:r></w:p>'
    )


def embeber_anexos(
    docx_base: str | Path,
    archivos: Iterable[str | Path],
    salida: str | Path,
    *,
    placeholder: str = PLACEHOLDER_DEFAULT,
) -> None:
    """Embebe una lista de `archivos` como objetos OLE (icono) en `docx_base`,
    reemplazando el párrafo que contiene `placeholder` por un objeto por
    archivo. Sin Word, sin COM: todo el trabajo es cirugía de paquete ZIP +
    XML sobre el `.docx`.

    Parámetros:
      docx_base: ruta al `.docx` de partida. Debe contener, en algún párrafo,
        el texto `placeholder` (por defecto `"OLE_AQUI"`) — ese párrafo se
        reemplaza íntegramente por los objetos OLE.
      archivos: rutas de los archivos a embeber, en el orden en que
        aparecerán en el documento.
      salida: ruta del `.docx` resultante (se crea/sobrescribe).
      placeholder: texto marcador a buscar en `docx_base`. Configurable por
        si el `.docx` base usa un marcador distinto de `"OLE_AQUI"`.

    Comportamiento por tipo de archivo:
      - Office (`.xlsx`/`.docx`/`.pptx`) → OLE nativo (el archivo se guarda
        tal cual como parte del paquete).
      - Cualquier otro (`.zip`, `.pdf`, `.txt`, ...) → OLE genérico "Package"
        (Compound File Binary, ver `oleembed.ole`).

    Cada objeto resultante tiene su icono real según el tipo de archivo y
    sus propios identificadores (rId, ShapeID, ObjectID, nombre de parte)
    únicos, para poder coexistir varios en el mismo documento.

    No lanza si `archivos` está vacío (el placeholder simplemente se
    reemplaza por nada); sí propaga errores de E/S si algún archivo no
    existe o `docx_base`/`salida` no son rutas válidas.
    """
    docx_base = Path(docx_base)
    salida = Path(salida)
    archivos = [Path(a) for a in archivos]

    with zipfile.ZipFile(docx_base, "r") as z:
        contenido = {n: z.read(n) for n in z.namelist()}

    partes: dict[str, bytes] = {}
    ct_defaults: dict[str, str] = {"emf": "image/x-emf"}
    ct_overrides: dict[str, str] = {}
    rels: list[tuple[str, str, str]] = []
    markups: list[str] = []

    for i, arch in enumerate(archivos, start=1):
        ext = arch.suffix.lower()
        rid_ole, rid_img = f"rId{900 + i}", f"rId{950 + i}"
        shape_id, obj_id = f"_x0000_i{1030 + i}", f"_160000{i:04d}"
        partes[f"word/media/oleicon{i}.emf"] = icono_emf(arch)
        rels.append((rid_img, _REL_IMAGE, f"media/oleicon{i}.emf"))

        if ext in _OFFICE_NATIVO:                      # OLE nativo de Office
            prog_id, ct = _OFFICE_NATIVO[ext]
            part = f"embeddings/oleObject{i}{ext}"
            partes[f"word/{part}"] = arch.read_bytes()
            ct_overrides[f"/word/{part}"] = ct
            rels.append((rid_ole, _REL_PACKAGE, part))
        else:                                          # OLE genérico "Package"
            prog_id = "Package"
            part = f"embeddings/oleObject{i}.bin"
            partes[f"word/{part}"] = _oleobject_bin(arch)
            ct_defaults["bin"] = _CT_OLEOBJECT
            rels.append((rid_ole, _REL_OLEOBJECT, part))

        markups.append(_markup_objeto(shape_id, obj_id, rid_ole, rid_img, prog_id))

    # --- document.xml: namespaces + reemplazar el párrafo del placeholder ---
    doc = _asegurar_ns(contenido["word/document.xml"].decode("utf-8"))
    doc = re.sub(
        r"<w:p\b(?:(?!</w:p>).)*?" + re.escape(placeholder) + r".*?</w:p>",
        "".join(markups), doc, count=1, flags=re.DOTALL,
    )
    contenido["word/document.xml"] = doc.encode("utf-8")

    # --- [Content_Types].xml ---
    ct_xml = contenido["[Content_Types].xml"].decode("utf-8")
    add = "".join(
        f'<Default Extension="{e}" ContentType="{t}"/>'
        for e, t in ct_defaults.items() if f'Extension="{e}"' not in ct_xml
    ) + "".join(
        f'<Override PartName="{p}" ContentType="{t}"/>' for p, t in ct_overrides.items()
    )
    contenido["[Content_Types].xml"] = ct_xml.replace("</Types>", add + "</Types>", 1).encode("utf-8")

    # --- relaciones ---
    rels_xml = contenido["word/_rels/document.xml.rels"].decode("utf-8")
    add = "".join(f'<Relationship Id="{rid}" Type="{t}" Target="{tgt}"/>' for rid, t, tgt in rels)
    contenido["word/_rels/document.xml.rels"] = rels_xml.replace(
        "</Relationships>", add + "</Relationships>", 1).encode("utf-8")

    for nombre, data in partes.items():
        contenido[nombre] = data

    with zipfile.ZipFile(salida, "w", zipfile.ZIP_DEFLATED) as z:
        for nombre, data in contenido.items():
            z.writestr(nombre, data)
