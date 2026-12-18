# oleembed

Embebe archivos (`.xlsx`, `.pdf`, `.zip`, ...) como objetos OLE (mostrados
como icono, doble clic abre el archivo) dentro de un `.docx`, **sin usar
Word ni COM en runtime**.

Todo el código de runtime es **stdlib pura + `ctypes`** (sin dependencias
externas): manipula el `.docx` como el paquete ZIP+XML que en realidad es, y
usa la API de GDI de Windows (vía `ctypes`) solo para obtener los iconos
reales del sistema.

## Requisitos

- **Windows.** La librería usa GDI (`ctypes.windll.gdi32`/`user32`/`shell32`)
  para: (1) obtener el icono real que el sistema asocia a cada extensión de
  archivo, y (2) grabarlo como EMF (el formato de imagen que usa Word para
  iconos de objetos OLE). No hay ruta de implementación equivalente fuera de
  Windows.
- Python 3.10+.
- Word (vía `pywin32`) **no es necesario para generar documentos** — solo se
  usa, opcionalmente, en los tests, para *validar* (con `Documents.Open` de
  solo lectura) que Word reconoce los objetos generados.

## Instalación

Desde la raíz del repositorio clonado:

```powershell
python -m pip install -e .
```

Para desarrollo (tests, ejemplos, herramientas de validación):

```powershell
python -m pip install -e ".[dev]"
```

## Uso rápido

```python
from oleembed import embeber_anexos

embeber_anexos(
    "plantilla_base.docx",   # .docx con un párrafo que contenga el placeholder
    ["reporte.xlsx", "anexo.pdf", "datos.zip"],
    "salida.docx",
)
```

`plantilla_base.docx` es cualquier `.docx` válido (puede crearse con
`python-docx`, o a mano en Word) que contenga, en algún párrafo, el texto
placeholder — por defecto `"OLE_AQUI"`. Ese párrafo se reemplaza por un
objeto OLE por cada archivo en `archivos`, en el mismo orden.

### El placeholder

Si tu plantilla usa un marcador distinto, pásalo explícitamente:

```python
embeber_anexos(base, archivos, salida, placeholder="ANEXOS_AQUI")
```

## Cómo funciona (resumen)

- Archivos de Office (`.xlsx`, `.docx`, `.pptx`) se embeben como objeto OLE
  **nativo**: el archivo se guarda tal cual como parte del paquete OOXML del
  `.docx` (ProgID `Excel.Sheet.12`, etc.).
- Cualquier otro archivo (`.zip`, `.pdf`, `.txt`, ...) se embebe como objeto
  OLE genérico **"Package"**: se construye un Compound File Binary (CFB /
  OLE2) en Python puro, con los streams `\x01CompObj`, `\x01Ole10Native` y
  `\x03ObjInfo` que Word espera de un objeto Package real.
- Cada objeto se muestra con el **icono real** que el sistema asocia a su
  extensión (vía `SHGetFileInfo` + grabación EMF con GDI) y el nombre del
  archivo como etiqueta debajo, igual que hace Word.

Ver `docs/formato-ole-interno.md` para el detalle técnico profundo (layout
binario exacto, simplificaciones del CFB, bugs históricos encontrados y
corregidos, metodología de validación contra Word real).

## API pública

```python
def embeber_anexos(
    docx_base: str | Path,
    archivos: Iterable[str | Path],
    salida: str | Path,
    *,
    placeholder: str = "OLE_AQUI",
) -> None: ...
```

Único punto de entrada del paquete (`oleembed.embeber_anexos`, re-exportado
desde `oleembed/__init__.py`). El resto de los módulos (`oleembed.ole`,
`oleembed.cfb`, `oleembed.icons`) son internals — no forman parte de la API
soportada, aunque están documentados para quien necesite mantenerlos.

## Estructura del proyecto

```
oleembed/  (raíz del repo)
├─ oleembed/          # el paquete (API pública: embeber_anexos)
│  ├─ embed.py         # cirugía del .docx + embeber_anexos
│  ├─ ole.py           # internals OLE "Package" (Ole10Native/CompObj/ObjInfo)
│  ├─ cfb.py           # Compound File Binary (lectura/escritura)
│  └─ icons.py         # iconos EMF reales por tipo de archivo
├─ examples/          # ejemplo runnable, autocontenido
├─ tests/             # pytest
└─ docs/              # notas técnicas profundas para mantenedores
```

## Ejemplo

```powershell
python examples\demo_multi.py
```

Genera sus propios archivos de muestra (un `.xlsx`, un `.zip` y un `.pdf`) y
produce un `.docx` con los tres embebidos como objetos OLE, sin abrir Word.
Requiere `python-docx` y `openpyxl` (incluidos en el extra `dev`).

## Tests

```powershell
python -m pip install -e ".[dev]"
python -m pytest tests -v
```

- `tests/test_embed.py` — estructura del `.docx` generado (N objetos,
  content types, relaciones), round-trip SHA256 de cada anexo embebido
  contra el original (con `olefile`, parser independiente, además del
  lector propio), y que los iconos EMF embebidos se vean de verdad
  (oráculo GDI). Incluye una verificación opcional con Word COM
  (`Documents.Open`, solo lectura) que se salta si no hay `pywin32`
  instalado.
- `tests/test_icons.py` — oráculo GDI (`SetEnhMetaFileBits` +
  `PlayEnhMetaFile`) que confirma que cada icono EMF generado muestra
  contenido real (icono y etiqueta), sin necesitar Word ni captura de
  pantalla.

> **Caveat de entorno (verificación con Word COM).** En algunos entornos
> con automatización de Office restringida (p.ej. ciertos sandboxes/EDR
> corporativos), `Documents.Open` vía COM puede fallar con un
> `pywintypes.com_error` genérico incluso para un `.docx` sin ningún objeto
> OLE — un bloqueo del entorno, no un defecto del `.docx` generado. El test
> detecta ese caso puntual y se salta (`pytest.skip`) en vez de fallar; la
> corrección del documento ya queda demostrada, de forma independiente, por
> los otros tres tests (estructura, round-trip SHA256 con `olefile`, y
> oráculo GDI sobre los iconos realmente embebidos). En un entorno de
> desarrollo/CI normal, este test valida además que Word reconoce los N
> objetos con su ProgID correcto.

Ambos módulos de test se saltan automáticamente fuera de Windows.

## Seguridad

- **Sin rutas de la máquina de origen.** El stream `Ole10Native` de los
  objetos "Package" guarda solo el *nombre* del archivo, nunca su ruta
  absoluta ni el `%TEMP%` de quien genera el documento (Word sí lo hace, y
  así filtra el usuario de Windows y la estructura de carpetas).
- **Plantillas de confianza.** `docx_base` y los anexos se leen completos en
  memoria; un `.docx` es un ZIP, así que una plantilla maliciosa podría ser
  un *zip bomb*. Usa solo plantillas propias o validadas.
- **Cualquier archivo se embebe tal cual**, incluidos ejecutables
  (`.exe`, `.js`, `.bat`, ...). Embeber ejecutables en objetos OLE Package es
  una técnica de phishing conocida: si los anexos vienen de terceros, filtra
  las extensiones antes de llamar a `embeber_anexos`.

Para reportar una vulnerabilidad, ver [`SECURITY.md`](SECURITY.md).

## Licencia

[MIT](LICENSE).
