# Formato OLE interno — notas para mantenedores

Este documento recoge el detalle técnico profundo de cómo `oleembed` produce
objetos OLE embebidos en un `.docx` sin Word: el layout binario exacto del
stream `\x01Ole10Native`, las simplificaciones del escritor de Compound File
Binary (CFB), los bugs históricos encontrados y corregidos durante el
desarrollo (y por qué), y la metodología con la que se validó todo contra
Word real. Para la guía de uso de la librería, ver `README.md`.

## 1. El objeto OLE "Package" y el stream `\x01Ole10Native`

Un archivo arbitrario (`.zip`, `.pdf`, `.txt`, ...) no puede guardarse "tal
cual" como parte de un `.docx` — a diferencia de un archivo de Office
(`.xlsx`/`.docx`/`.pptx`), que sí se guarda tal cual (ver `_OFFICE_NATIVO` en
`oleembed/ole.py`). Para todo lo demás, Word (y su "Object Packager") lo
envuelve en un **Compound File Binary** (CFB, también llamado OLE2) con tres
streams:

- `\x01CompObj` — identifica el tipo de objeto ("OLE Package").
- `\x01Ole10Native` — el archivo embebido + sus metadatos (nombre, ruta).
- `\x03ObjInfo` — flags de tipo de objeto.

### Layout confirmado del stream `\x01Ole10Native`

```
DWORD  totalSize      -- bytes que siguen (TODO lo de abajo, incluida la cola Unicode)
WORD   flags1         -- 0x0002
ASCIIZ label          -- nombre base del archivo, p.ej. "muestra.zip"          (codepage ANSI)
ASCIIZ fileName       -- ruta de origen (oleembed: solo el nombre, ver abajo)  (codepage ANSI)
WORD   flags2         -- 0x0000
WORD   reserved       -- 0x0003   (¡NO 0x0000!)
DWORD  tempPathLen    -- longitud de tempPath en bytes, incluyendo el terminador null
ASCIIZ tempPath       -- ruta temporal (oleembed: solo el nombre, ver abajo)   (codepage ANSI)
DWORD  nativeDataSize -- tamaño real del archivo embebido
BYTES  nativeData     -- el archivo embebido, tal cual, bit a bit
-- COLA UNICODE (obligatoria; su ausencia causaba el error de doble clic): --
DWORD  len1 + WCHAR[] -- tempPath   en UTF-16LE (len = nº de code units, sin null)
DWORD  len2 + WCHAR[] -- label      en UTF-16LE
DWORD  len3 + WCHAR[] -- fileName    en UTF-16LE
```

Implementado en `oleembed/ole.py` (`_ole10native_from_parts` /
`parsear_ole10native`). Las cadenas "ANSI" usan el codepage del sistema
(`mbcs` en Windows, vía `_CODEC_ANSI`) y no ASCII puro — con ASCII puro,
nombres con tildes como "Sincronización.zip" se mutilaban a
"Sincronizaci?n.zip"; con `mbcs` se preservan.

> **Privacidad: sin rutas absolutas.** Word guarda en `fileName`/`tempPath`
> la ruta absoluta de origen y la de `%TEMP%`, que incluyen el nombre de
> usuario de Windows y la estructura de carpetas de quien generó el
> documento. `oleembed` guarda en ambos campos **solo el nombre del
> archivo**: Word no los usa para abrir el objeto (extrae `nativeData` a
> su propio temporal), así que no se pierde funcionalidad y el `.docx`
> no filtra datos de la máquina de origen. Lo cubre
> `tests/test_embed.py::test_no_filtra_rutas_absolutas`.

> **Bug histórico corregido (doble clic).** Una versión temprana tenía
> `reserved = 0x0000` y **omitía la cola Unicode**. El resultado abría bien
> en Word (`Documents.Open` OK, `ProgID = Package`) pero al **hacer doble
> clic** Word mostraba *"El objeto insertado está dañado o tiene un nombre
> de archivo vacío"*. Un round-trip que solo usa el propio parser para
> validar su propio escritor es **circular** (mismo error en ambos lados),
> por eso no lo detectó — hizo falta comparar contra un objeto real
> producido por Word.

**Cómo se validó el layout correcto — contra Word real, byte a byte.** Se
usó como oráculo un `oleObject.bin` producido por el Word real de
producción (en un informe con `.zip` embebidos como Package). Sobre esa
referencia:

1. **Reconstrucción byte-idéntica**: alimentando al builder las mismas
   cadenas de la referencia, el stream `\x01Ole10Native` sale
   **byte-idéntico** al que escribió Word. Los streams `\x01CompObj` (76 B)
   y `\x03ObjInfo` (6 B) también son **byte-idénticos** (se copian tal cual
   de la referencia — son constantes para todo objeto "OLE Package", ver
   `_COMPOBJ_PACKAGE`/`_OBJINFO_PACKAGE` en `oleembed/ole.py`).
2. **`oletools`** (parser independiente) extrae del `.bin` generado el
   nombre y los datos correctos; SHA256 de `nativeData` == SHA256 del
   archivo original.
3. **A/B de activación en Word**: se comparó el comportamiento de
   `OLEFormat.DoVerb` entre un doc con el bug original y uno corregido.

El `.bin` completo (streams + Compound File Binary) se produce con
`oleembed.ole._oleobject_bin`.

## 2. El Compound File Binary (`oleembed/cfb.py`)

Escritor y lector mínimos de Compound File Binary v3 (sectores de 512
bytes), siguiendo el layout público de Microsoft ([MS-CFB]). Simplificaciones
deliberadas:

- **Sin MiniFAT/ministream.** Cualquier stream por debajo del cutoff (4096
  bytes) se rellena con ceros hasta ese tamaño antes de guardarlo, así todos
  los streams viven en el FAT normal. El relleno queda dentro del stream
  pero es inocuo: `\x01Ole10Native` lleva su propio campo
  `nativeDataSize`/`totalSize`, así que un lector correcto (Word, `olefile`,
  nuestro propio lector) lo ignora. Confirmado que Word lo acepta.
- **Árbol de directorio**: BST válido (orden por longitud de nombre y luego
  valor, tal como exige el spec para que la búsqueda binaria funcione), sin
  balancear como rojo-negro real (todas las entradas se marcan "negro").
  Esto es una simplificación común en escritores de CFB no oficiales: los
  lectores (incluido el motor OLE nativo de Windows) navegan la estructura
  de enlaces para ubicar streams por nombre, no validan el balance del
  árbol.
- **Tamaños arbitrarios de archivo**: soporta múltiples sectores FAT y, si
  hacen falta más de 109 (~6.8 MB de datos), sectores DIFAT de overflow
  encadenados. Probado con un archivo sintético de ~10 MB que sí fuerza ese
  camino (`num_fat_sectors=162`, `num_difat_sectors=1`) — round-trip SHA256
  perfecto también en ese caso.
- CLSID del root storage: `{0003000C-0000-0000-C000-000000000046}` (OLE
  Package) — `olefile` lo lee de vuelta correctamente y Word abre el objeto
  sin error.

### Cableado del `.docx` para el caso Package

Análogo al caso de archivo de Office pero con content type/relación
distintos (estándar OOXML, no específicos de esta librería):

- Parte: `word/embeddings/oleObjectN.bin`.
- `[Content_Types].xml`: `<Default Extension="bin" ContentType="application/vnd.openxmlformats-officedocument.oleObject"/>`.
- Relación: `http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject`.
- Markup: `<o:OLEObject Type="Embed" ProgID="Package" ... DrawAspect="Icon" r:id="...">` +
  `<v:shape><v:imagedata r:id="...icono..."/></v:shape>`.

## 3. Iconos EMF (`oleembed/icons.py`)

Cada objeto OLE se muestra con el **icono real que el sistema asocia a la
extensión** del archivo (zip → carpeta comprimida, xlsx → Excel, pdf → PDF,
…), igual que en el Explorador, y con el **nombre del archivo como etiqueta
de texto centrada debajo** — igual que hace Word al insertar un objeto OLE
como icono.

### Bug histórico: el EMF ensamblado a mano estaba REALMENTE mal formado

Una versión temprana de `icons.py` ensamblaba a mano los bytes de un
registro `EMR_STRETCHDIBITS` (puro `struct.pack` campo a campo). Los
objetos se veían en Word pero **sin icono** (blanco/roto). El diagnóstico
inicial ("puede que Word no lo renderice") resultó incompleto: el problema
no era una particularidad de Word, sino que el EMF era **inválido para el
propio GDI de Windows**. Se confirmó reproduciendo el EMF viejo con
`SetEnhMetaFileBits` (la misma llamada que cualquier lector, incluido Word,
usa para reconstruir un `HENHMETAFILE` a partir de bytes crudos): la llamada
devolvía `NULL`.

Causa concreta: el header declaraba `nHandles = 0`, pero el formato EMF
exige `nHandles >= 1` (reserva el índice 0 de la tabla de handles para el
propio DC del metarchivo). Más allá de ese defecto puntual, ensamblar a mano
un formato binario de decenas de campos posicionales es frágil ante
cualquier otro error sutil de layout — la lección general es que esa clase
de construcción manual no es confiable para producir EMF válidos.

### El fix: grabar el EMF con la propia API de GDI (no ensamblar bytes)

En vez de construir el registro EMR a mano, `icons.py` **graba** el EMF con
la API de metarchivos de GDI vía `ctypes` — lo mismo que hace cualquier
programa nativo de Windows:

```
CreateEnhMetaFileW   -- abre un DC de "grabación" en memoria (lprc=NULL)
FillRect (blanco)    -- fondo blanco
DrawIconEx           -- pinta el HICON real de la extensión (SHGetFileInfo)
CloseEnhMetaFile     -- cierra la grabación -> handle HENHMETAFILE
GetEnhMetaFileBits   -- extrae los bytes finales (se guardan como parte
                        /word/media/oleiconN.emf del docx)
```

Esto garantiza, por construcción, que el resultado sea un EMF que el propio
GDI de Windows considera válido.

**Detalle no obvio encontrado en el camino (y corregido): el bug de DPI.**
Al llamar `CreateEnhMetaFileW` hay que pasar `lprc=NULL`, y NO calcular el
"frame" (en .01 mm) a mano a partir de `GetDeviceCaps`/`LOGPIXELSX`. Un
primer intento calculaba el frame así y el resultado, al reproducirlo,
quedaba **encogido a la esquina superior izquierda** del área asignada
(icono chico rodeado de "nada" en vez de llenar el recuadro) — porque
`LOGPIXELSX` devuelve el DPI "virtualizado" (típicamente 96) para procesos
no-DPI-aware, que no coincide con el DPI físico real que GDI usa
internamente (`szlDevice`/`szlMillimeters`, derivados de
`HORZRES`/`HORZSIZE`) para reconciliar el frame al reproducir. Con
`lprc=NULL`, GDI calcula el frame como la caja englobante real de lo
dibujado usando su propia referencia interna, así que esa clase de error
queda eliminada por construcción.

`icono_png(archivo)` sigue disponible como alternativa PNG (codificada con
`zlib`), independiente del EMF (rasteriza el mismo `HICON` directo a un
DIB).

Ante cualquier fallo (`SHGetFileInfo` sin resultado, GDI no disponible, …)
`icono_emf` cae a un recuadro gris **grabado por la misma vía GDI** (sigue
siendo un EMF válido) y, en el peor caso absoluto (fuera de Windows), a un
EMF vacío pero bien formado (`nHandles=1`). Nunca lanza.

### Etiqueta de texto (nombre de archivo) debajo del icono

Word, al insertar un objeto OLE como icono, dibuja el icono arriba y el
**nombre del archivo** como texto centrado debajo (envuelto en 1-3 líneas).
Esto se confirmó diseccionando EMF reales de producción: usan
`EMR_EXTTEXTOUTW` para el nombre, y su `v:shape` en el `.docx` real declara
un recuadro icono+etiqueta más ancho que alto (no solo icono). `icono_emf`
reproduce ese mismo look, por la MISMA vía de grabación GDI que ya se usaba
para el icono (para que el EMF siga siendo válido por construcción, no una
reconstrucción manual):

```
FillRect (blanco)          -- fondo blanco sobre TODO el lienzo (icono+texto)
DrawIconEx                 -- icono centrado horizontalmente, arriba
CreateFontW (~8pt)         -- fuente pequeña para la etiqueta (fallback:
                               GetStockObject(DEFAULT_GUI_FONT) si CreateFontW
                               falla)
SetBkMode (TRANSPARENT)
SetTextColor (negro)
DrawTextW (DT_CENTER | DT_WORDBREAK) -- nombre del archivo, centrado, en el
                               rectángulo debajo del icono
```

**Dimensiones del lienzo, medidas, no adivinadas.** `dimensiones_lienzo()`
calcula `(ancho_px, alto_px)` una sola vez (cacheado): ancho fijo
(`_ANCHO_LIENZO = 100`px) + alto = icono (32px) + separación + el alto REAL
que ocupan hasta `_TEXT_MAX_LINEAS = 3` líneas de la fuente de la etiqueta,
medido con `DrawTextW`+`DT_CALCRECT` a la resolución/DPI de la máquina.
`oleembed/embed.py` (`_dimensiones_pt()`) usa esta misma función para que el
`v:shape` del `.docx` tenga la MISMA relación de aspecto que el EMF real —
si no, Word estiraría el EMF de forma no uniforme para llenar un recuadro
con otra proporción (se vería aplastado).

**Truncado de nombres largos.** `DT_WORDBREAK` no admite combinarse con los
flags de elipsis nativos de Windows (`DT_WORD_ELLIPSIS`/`DT_END_ELLIPSIS`
están documentados como incompatibles con `DT_WORDBREAK`), así que
`_ajustar_texto` lo resuelve a mano: si el nombre no entra en
`_TEXT_MAX_LINEAS` líneas (medido con `DT_CALCRECT`), lo trunca
progresivamente carácter a carácter añadiendo "…" hasta que sí quepa. El
nombre completo sigue estando disponible en otros lugares de Word (p.ej. al
pasar el mouse sobre el objeto, o en el nombre real de la parte OLE), así
que el truncado no es bloqueante.

**Caveat de la herramienta de validación (no del EMF/runtime).** Al depurar
por qué la etiqueta "no se veía" en los primeros PNG de inspección pese a
que el EMF sí traía los registros `EMR_EXTTEXTOUTW` correctos, se encontró
que `FillRect`/`DrawTextW` (a diferencia de `DrawIconEx`, que sí trae alfa
desde el HICON) NO escriben el byte de alfa de un DIB de 32bpp — queda en 0
(transparente), tal como lo deja `CreateDIBSection`. `bgra_a_png`
(`oleembed/icons.py`) fuerza alfa=0xFF (opaco) para que el PNG de
inspección se vea correctamente en visores que sí componen por alfa — esto
es puramente un artefacto de la herramienta de inspección; Word no se ve
afectado porque reproduce el EMF sobre una superficie sin canal alfa.

## 4. El oráculo GDI: "¿se ve el icono?" sin Word ni captura de pantalla

Para confirmar que un EMF generado **se ve** (sin depender de abrir Word ni
de tomar una captura de pantalla), `tests/_oraculo_emf.py` reproduce el EMF
con la misma API de reproducción que usaría cualquier lector:

```
SetEnhMetaFileBits   -- reconstruye el HENHMETAFILE (si el EMF está mal
                         formado, esto YA falla aquí)
PlayEnhMetaFile       -- "dibuja" el metarchivo sobre un DIB de memoria
```

El DIB de destino se pre-pinta con un color **centinela** (rojo puro) antes
de reproducir, para poder distinguir "no se dibujó nada ahí" (queda el
centinela) de "sí hay contenido real" (el color cambió a algo que no es ni
el centinela ni un blanco plano). `tests/test_icons.py` corre esto para
varios nombres de archivo representativos (`.zip`/`.xlsx`/`.pdf` y uno
largo, para ejercitar el truncado) y verifica **por separado** que la zona
del icono (arriba) y la zona de la etiqueta (debajo) tengan cada una
contenido real — no basta con que "algo, en cualquier parte" no sea blanco.
`tests/test_embed.py` además corre el mismo oráculo sobre los iconos
realmente embebidos en un `.docx` de salida, cerrando el círculo de
validación end-to-end.

## 5. Multi-objeto (`embeber_anexos`) e identificadores únicos

`embeber_anexos` embebe una lista de anexos (mezcla de Office nativo y
Package) en un mismo `.docx`, cada uno con su icono real + etiqueta, y con
**identificadores únicos por objeto**: `rId` (relación OLE + relación
imagen), `ShapeID`, `ObjectID`, y nombre de parte (`oleObjectN.*`,
`oleiconN.emf`). Esto permite que convivan varios objetos sin colisionar
entre sí ni con los `rId` que ya usa el `.docx` base (se usan rangos altos,
`rId901+`, para no chocar con los que genera cualquier herramienta que haya
creado el `.docx` base).

Cada `<w:object>` generado declara `w:dxaOrig`/`w:dyaOrig` (twips) y un
`<v:shape style="width:...pt;height:...pt">` cuyo alto se **deriva** de la
relación de aspecto real del EMF grabado (`_dimensiones_pt()` en
`oleembed/embed.py`, ver sección 3) — nunca se hardcodea un alto fijo junto
a un ancho fijo por separado, para no desincronizarse si `icons.py` cambia
sus proporciones.

## 6. Soporte de archivos no-Office (p. ej. PDF)

Un archivo no-Office (`.pdf`, `.zip`, `.txt`, ...) cae, en `embeber_anexos`,
por la vía genérica OLE "Package" (CFB + `\x01Ole10Native`) descrita en las
secciones 1-2 — no hace falta ningún camino especial adicional: basta con
que la extensión no esté en `_OFFICE_NATIVO` (`oleembed/ole.py`).

## 7. Metodología de validación (resumen)

- **Round-trip byte-perfecto**: el `oleObject.bin` que genera Python tiene
  los streams `\x01Ole10Native`, `\x01CompObj` y `\x03ObjInfo`
  **byte-idénticos** a los de un objeto Package producido por el Word real
  de producción.
- **Parser independiente** (`oletools`/`olefile`): extrae del `.bin` el
  nombre y los datos correctos, con SHA256 igual al original — ver
  `tests/test_embed.py::test_roundtrip_sha256_por_anexo`.
- **Oráculo GDI propio** (`tests/_oraculo_emf.py`): confirma que los iconos
  EMF **sí se ven** (no quedan en blanco) sin necesitar Word ni captura de
  pantalla.
- **Word COM, solo lectura** (`Documents.Open`, nunca `DoVerb`/`SaveAs`):
  confirma que Word reconoce los N objetos OLE con su ProgID correcto. Se
  evita `OLEFormat.DoVerb`/`SaveAs` porque, en algunos entornos, esas
  llamadas se cuelgan (el diálogo del Object Packager no siempre se cierra
  solo con `DisplayAlerts=0`).
