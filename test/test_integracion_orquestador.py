"""Integración con el orquestador real: una copia de orquestador.py en una carpeta temporal (con sus propias órdenes y
lock, sin tocar el orquestador de producción) toma las órdenes que crea tools/flujo_programado.py y lanza los scripts
reales del proyecto con los argumentos de producción de orquestador_config.json. A cada paso se le agregan al final las
banderas --no-... de sus pasos con efectos (SAP, el sistema de casos, archivos de output y correo), así el script arranca, recibe las
fechas, toma el camino del orquestador y devuelve su exit code sin abrir SAP, Chrome ni Outlook. Los scripts sí escriben
su log normal en logs/ del proyecto (con 'orquestador: sí')."""
import copy
import json
import os
import shutil
import subprocess
import sys
import time

import pytest

from conftest import ORQUESTADOR_PY

pytestmark = pytest.mark.skipif(not ORQUESTADOR_PY.is_file(), reason="orquestador.py no disponible (ORCHESTRATOR_PY)")

SIN_EFECTOS = {
    "Activos fijos - SAP": ["--no-download-report", "--no-process-file", "--no-format-table"],
    "Activos fijos - Facturas Case": ["--no-get-factura", "--no-export-markdown"],
    "Activos fijos - Correo": ["--no-send-mail"],
}


def ejecutar_orden(flujo, sandbox, accion):
    r = flujo.lanzar(accion, "01/10/2026", "31/10/2026", orquestador=sandbox)
    viejo = time.time() - 60  # el orquestador solo toma órdenes con más de 10 s
    os.utime(sandbox / "ordenes" / r["orden"], (viejo, viejo))
    subprocess.run([sys.executable, str(sandbox / "orquestador.py")], check=True, timeout=600)
    return flujo.esperar(r["orden"], max_minutos=0, orquestador=sandbox), r


def test_orquestador_lanza_el_flujo_de_activos_fijos(tmp_path, flujo):
    sandbox = tmp_path / "Orquestador Bots"
    (sandbox / "ordenes").mkdir(parents=True)
    shutil.copyfile(ORQUESTADOR_PY, sandbox / "orquestador.py")
    config_real = json.loads(ORQUESTADOR_PY.with_name("orquestador_config.json").read_text(encoding="utf-8-sig"))
    acciones = {nombre: copy.deepcopy(config_real["acciones"][nombre]) for nombre in flujo.ACCIONES}
    for accion in acciones.values():
        for paso in accion["pasos"]:
            paso["argumentos_fijos"] = paso.get("argumentos_fijos", []) + SIN_EFECTOS[paso["nombre"]]
    (sandbox / "orquestador_config.json").write_text(json.dumps({"equipos_autorizados": [], "python": "", "acciones": acciones}, ensure_ascii=False), encoding="utf-8")

    res, _ = ejecutar_orden(flujo, sandbox, "conciliacion_activos_fijos")
    assert (res["estado"], res["clasificacion"]) == ("TERMINADA", "EXITOSA"), res
    assert [(p["nombre"], p["exit_code"]) for p in res["pasos"]] == [("Activos fijos - SAP", 0), ("Activos fijos - Facturas Case", 0)]
    salida = open(res["salida_consola"], encoding="utf-8").read()
    assert "Rango de fechas (sin calendario): 01/10/2026 - 31/10/2026" in salida
    assert "orquestador: sí" in salida and "RESULTADO: EXITOSA | exit code 0" in salida

    res, _ = ejecutar_orden(flujo, sandbox, "correo_activos_fijos")
    assert (res["clasificacion"], res["pasos"][0]["exit_code"]) == ("EXITOSA", 0), res
    salida = open(res["salida_consola"], encoding="utf-8").read()
    assert "Envío de correo omitido (SEND_MAIL=False)" in salida and "FECHA_INICIAL=01/10/2026, FECHA_FINAL=31/10/2026" in salida

    res, _ = ejecutar_orden(flujo, sandbox, "conciliacion_activos_fijos")
    assert res["clasificacion"] == "RECHAZADA" and "duplicada" in res["mensaje"], res
