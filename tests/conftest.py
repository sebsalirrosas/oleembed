"""Configuración compartida de los tests.

Sobrescribe el fixture estándar `tmp_path` de pytest: por defecto crea
directorios bajo el `%TEMP%` del sistema, pero en algunos entornos
sandboxeados ese `%TEMP%` está redirigido/aislado de forma que solo es
visible para el proceso de pytest, NO para procesos externos lanzados por
COM (como Word, en `test_word_com_reconoce_los_objetos`) -- Word falla con
"No hemos podido encontrar el archivo" pese a que el archivo sí existe y el
propio proceso de Python lo lee sin problema.

Para que la suite sea robusta también en esos entornos (y para que todo lo
que generan los tests quede autocontenido dentro de `poc_ole/`), se
reemplaza `tmp_path` por directorios efímeros dentro de `tests/_work/`
(ver `.gitignore`), limpiados al terminar cada test.
"""
from __future__ import annotations

import re
import shutil
import tempfile
from pathlib import Path

import pytest

_WORK_ROOT = Path(__file__).parent / "_work"

# Nombre de test "seguro" para usar como prefijo del directorio: solo
# ASCII/alfanumérico, sin corchetes de parametrización ni acentos (los
# nombres de archivo de muestra usados en `test_icons.py` incluyen tildes y
# son largos), y acotado en longitud para no chocar con el límite de ruta
# de Windows.
_NO_SEGURO = re.compile(r"[^A-Za-z0-9_]+")


def _prefijo_seguro(nombre: str) -> str:
    return _NO_SEGURO.sub("_", nombre)[:40] + "_"


@pytest.fixture
def tmp_path(request: pytest.FixtureRequest):
    _WORK_ROOT.mkdir(exist_ok=True)
    d = Path(tempfile.mkdtemp(dir=_WORK_ROOT, prefix=_prefijo_seguro(request.node.name)))
    try:
        yield d
    finally:
        shutil.rmtree(d, ignore_errors=True)
