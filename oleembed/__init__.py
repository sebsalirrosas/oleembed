"""
oleembed — embebe archivos como objetos OLE (icono) dentro de un `.docx`,
sin usar Word ni COM en runtime (stdlib puro + ctypes, Windows-only).

Uso rápido:

    from oleembed import embeber_anexos

    embeber_anexos(
        "plantilla_base.docx",
        ["reporte.xlsx", "anexo.pdf", "datos.zip"],
        "salida.docx",
    )

Ver `README.md` para la guía de uso y `docs/formato-ole-interno.md` para el
detalle técnico interno del formato OLE.
"""

from .embed import PLACEHOLDER_DEFAULT, embeber_anexos

# Única fuente de la versión: pyproject.toml la lee de aquí. Para publicar,
# cambiarla aquí y crear un release en GitHub con el tag "v" + versión.
__version__ = "0.1.0"

__all__ = ["embeber_anexos", "PLACEHOLDER_DEFAULT", "__version__"]
