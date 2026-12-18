# oleembed

**Embed any file in a Word `.docx` as a clickable icon, without Word, COM
or third-party packages.**

[![tests](https://github.com/sebsalirrosas/oleembed/actions/workflows/tests.yml/badge.svg)](https://github.com/sebsalirrosas/oleembed/actions/workflows/tests.yml)
[![PyPI](https://img.shields.io/pypi/v/oleembed)](https://pypi.org/project/oleembed/)
![Python 3.10+](https://img.shields.io/badge/python-3.10%2B-3776AB?logo=python&logoColor=white)
![Platform: Windows](https://img.shields.io/badge/platform-Windows-0078D6)
![Runtime dependencies: none](https://img.shields.io/badge/runtime%20dependencies-none-brightgreen)
![License: MIT](https://img.shields.io/badge/license-MIT-green)

<p align="center">
  <img src="https://raw.githubusercontent.com/sebsalirrosas/oleembed/main/docs/images/before-after.png" width="760"
       alt="Left: a Word template with an OLE_AQUI placeholder paragraph. Right: the generated document, where the placeholder was replaced by three icons: Q4 sales.xlsx, Signed contract.pdf and Source code.zip.">
</p>

Write a placeholder in your `.docx` template, call `embeber_anexos()` with
the files you want to attach, and get a new `.docx` in which each file is an
embedded OLE object: Word shows it as an icon with the file name, and
double-clicking it opens the file.

The `.docx` is edited directly as the ZIP + XML package it really is, so
Word does not need to be installed or running.

## Features

- **No Word at runtime.** Works on machines without Office, such as servers
  or scheduled jobs.
- **No dependencies.** Only the Python standard library and `ctypes`.
- **Real icons.** Each file gets the icon Windows associates with its type,
  as when you insert it from Word.
- **Native Office objects.** `.xlsx`, `.docx` and `.pptx` files are embedded
  as native objects (for example `Excel.Sheet.12`), so they open in their
  Office application.
- **Any other file type.** `.pdf`, `.zip`, `.txt`, `.csv` and so on are
  embedded as OLE "Package" objects, the same kind Word creates.
- **No leaked paths.** Only the file name is stored, never its full path or
  your Windows user name. Word itself does store them.
- **Keeps existing objects.** If the template already contains embedded
  objects, for example a previous output, they are kept and never
  overwritten.

<p align="center">
  <img src="https://raw.githubusercontent.com/sebsalirrosas/oleembed/main/docs/images/icons.png" width="620"
       alt="Six embedded objects as Word renders them: Budget.xlsx, Letter.docx, Invoice.pdf, Backup.zip, Notes.txt and Data.csv, each with its own system icon.">
</p>

## Requirements

- **Windows.** The icons are read from Windows (Shell and GDI APIs through
  `ctypes`) and drawn as EMF, the image format Word uses for object icons.
  There is no equivalent on other operating systems.
- **Python 3.10 or newer.**
- **Word is not required** to generate documents. The test suite uses it
  only optionally, to check that Word opens the result.

## Installation

```powershell
pip install oleembed
```

or, with [uv](https://docs.astral.sh/uv/):

```powershell
uv add oleembed
```

### From source

To work on the library itself (tests, examples and validation tools):

```powershell
git clone https://github.com/sebsalirrosas/oleembed.git
cd oleembed
python -m pip install -e ".[dev]"
```

## Quick start

1. Create a `.docx` template in Word (or with `python-docx`) and write
   `OLE_AQUI` in an empty paragraph where the attachments should go.
2. Call `embeber_anexos()`:

```python
from oleembed import embeber_anexos

embeber_anexos(
    "template.docx",                               # your template
    ["report.xlsx", "contract.pdf", "data.zip"],   # files to embed, in order
    "output.docx",                                 # the document to create
)
```

The paragraph that contains the placeholder is replaced by one object per
file, each in its own paragraph and in the order given.

To use a different placeholder:

```python
embeber_anexos("template.docx", files, "output.docx", placeholder="ATTACHMENTS_HERE")
```

> [!TIP]
> Type the placeholder in one go and do not format only part of it. Word may
> split text into several pieces ("runs") internally, and then the
> placeholder is not found.

## API

```python
def embeber_anexos(
    docx_base: str | Path,           # template .docx
    archivos: Iterable[str | Path],  # files to embed
    salida: str | Path,              # output .docx
    *,
    placeholder: str = "OLE_AQUI",
) -> None: ...
```

- Raises `ValueError` if the template does not contain the placeholder. In
  that case the output file is not created.
- Raises the usual `OSError` if a file does not exist or a path is not
  valid.
- An empty list of files is allowed: the placeholder paragraph is simply
  removed.

`embeber_anexos` and the `PLACEHOLDER_DEFAULT` constant are the public API.
The other modules (`oleembed.ole`, `oleembed.cfb`, `oleembed.icons`) are
internal and may change.

## How it works

`embeber_anexos()` opens the template as a ZIP file, adds one embedded
object per file and writes the result. Word is never started.

```mermaid
flowchart LR
    F["Each file"] --> Q{"Office file?<br/>.xlsx .docx .pptx"}
    Q -- yes --> N["Stored as is<br/>(native OLE object)"]
    Q -- no --> P["Wrapped in an OLE Package<br/>(Compound File Binary,<br/>written in pure Python)"]
    F --> I["System icon + file name<br/>drawn as EMF with GDI"]
    N --> D["output.docx<br/>icon replaces the placeholder"]
    P --> D
    I --> D
```

| File type | How it is embedded | Double-click in Word opens it with |
|---|---|---|
| `.xlsx`, `.docx`, `.pptx` | Stored unchanged, as a native OLE object (`Excel.Sheet.12`, `Word.Document.12`, `PowerPoint.Show.12`) | Excel, Word or PowerPoint |
| Any other type (`.pdf`, `.zip`, `.txt`, ...) | Wrapped in an OLE "Package": a Compound File Binary (OLE2) container, written in pure Python, with the `\x01CompObj`, `\x01Ole10Native` and `\x03ObjInfo` streams that Word expects | The program Windows associates with the file |

In both cases the icon is the one Windows shows for that extension
(`SHGetFileInfo`), recorded together with the file name as an EMF image.

The binary layouts, the shortcuts taken in the CFB writer, the bugs found
along the way and how everything was checked against real Word are
documented in
[`docs/formato-ole-interno.md`](https://github.com/sebsalirrosas/oleembed/blob/main/docs/formato-ole-interno.md)
(in Spanish).

## Example

From a clone of the repository:

```powershell
python examples\demo_multi.py
```

The example creates its own sample files (an `.xlsx`, a `.zip` and a
`.pdf`) and writes `examples\_salida\salida_multi_demo.docx` with the three
of them embedded, without opening Word. It needs `python-docx` and
`openpyxl`, included in the `dev` extra.

## Tests

```powershell
python -m pip install -e ".[dev]"
python -m pytest tests -v
```

- `tests/test_embed.py` checks the structure of the generated `.docx`
  (objects, content types and relationships), that every embedded file is
  byte-for-byte identical to the original (SHA-256, read back with the
  independent `olefile` parser), that no absolute paths leak into the
  document, the error when the placeholder is missing, and that existing
  objects are never overwritten.
- `tests/test_icons.py` draws every generated EMF icon with GDI and checks
  that both the icon and the label are really visible, without Word or
  screenshots.
- An optional test opens the result in Word through COM (read-only) and
  checks that Word recognizes every object. It is skipped when `pywin32` or
  Word are not available, as in CI. It only closes the Word process it
  started, never your own Word windows.

The tests are skipped automatically outside Windows.

> [!NOTE]
> On machines where Office automation is restricted (for example by some
> corporate security tools), opening any document through COM can fail
> even when the document is fine. The Word test detects that case and is
> skipped instead of failing. The other tests already prove that the
> document is correct.

## Project structure

```
oleembed/            (repository root)
├─ oleembed/         the package (public API: embeber_anexos)
│  ├─ embed.py       edits the .docx; embeber_anexos
│  ├─ ole.py         OLE "Package" internals (Ole10Native, CompObj, ObjInfo)
│  ├─ cfb.py         Compound File Binary reader and writer
│  └─ icons.py       real system icons as EMF
├─ examples/         runnable, self-contained example
├─ tests/            pytest suite
└─ docs/             technical notes for maintainers, and README images
```

## Security

- **No paths from your machine.** The `Ole10Native` stream of Package
  objects stores only the file name, never its full path or the `%TEMP%`
  folder of whoever created the document. Word stores both, which reveals
  your Windows user name and folder layout.
- **Use trusted templates.** The template and the files are read fully into
  memory. A `.docx` is a ZIP file, so a malicious template could be a
  "zip bomb".
- **Every file is embedded as is, executables included** (`.exe`, `.js`,
  `.bat`, ...). Hiding executables in OLE Package objects is a known
  phishing technique: if the files come from other people, filter their
  extensions before calling `embeber_anexos`.

To report a vulnerability, see
[`SECURITY.md`](https://github.com/sebsalirrosas/oleembed/blob/main/SECURITY.md).

## License

[MIT](https://github.com/sebsalirrosas/oleembed/blob/main/LICENSE)
