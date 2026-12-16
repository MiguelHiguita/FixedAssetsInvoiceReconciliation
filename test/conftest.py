"""Utilidades de las pruebas: cargan los scripts del proyecto apuntando sus rutas (credenciales, logs, output, lock) a
una carpeta temporal, para no tocar los archivos reales del proyecto ni el lock del orquestador."""
import importlib.util
import json
import os
import re
import sys
import types
from pathlib import Path

import pytest

PROYECTO = Path(__file__).resolve().parent.parent
SRC = PROYECTO / "src"
TOOLS = PROYECTO / "tools"
ORQUESTADOR_PY = Path(os.getenv("ORCHESTRATOR_PY", r"C:\path\to\orchestrator\orquestador.py"))


def cargar_modulo(ruta, nombre):
    spec = importlib.util.spec_from_file_location(nombre, ruta)
    modulo = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(modulo)
    return modulo


def cargar_script(nombre, tmp_path, **constantes):
    """Ejecuta src/<nombre>.py como módulo reemplazando las asignaciones de las constantes indicadas (una línea cada una)."""
    ruta = SRC / f"{nombre}.py"
    fuente = ruta.read_text(encoding="utf-8")
    for constante, valor in constantes.items():
        fuente, n = re.subn(rf"^{constante} = .*$", lambda _: f"{constante} = {valor}", fuente, count=1, flags=re.M)
        assert n == 1, f"No se encontró la constante {constante} en {ruta.name}"
    modulo = types.ModuleType(f"{nombre}_prueba")
    modulo.__file__ = str(ruta)
    sys.modules[modulo.__name__] = modulo
    exec(compile(fuente, str(ruta), "exec"), modulo.__dict__)
    return modulo


@pytest.fixture
def credenciales(tmp_path):
    ruta = tmp_path / "credentials.json"
    ruta.write_text(json.dumps({"BOT": {"CASE": {"USER": "u", "PASSWORD": "p"}, "SAP": {"USER": "u", "PASSWORD": "p"}}}), encoding="utf-8")
    return ruta


@pytest.fixture
def flujo():
    return cargar_modulo(TOOLS / "flujo_programado.py", "flujo_programado")


@pytest.fixture(scope="session")
def orquestador():
    if not ORQUESTADOR_PY.is_file():
        pytest.skip("orquestador.py no disponible (ORCHESTRATOR_PY)")
    return cargar_modulo(ORQUESTADOR_PY, "orquestador_real")
