"""Pruebas de la adaptación de main.py, get_factura.py y enviar_correo.py al orquestador (argumentos, exit codes, lock,
reintentos del CAPTCHA y armado del correo). No abren SAP, Chrome ni Outlook: esas funciones se reemplazan por dobles."""
import json
import os
import platform
import sys
import time
from datetime import datetime

import pytest

from conftest import cargar_script


def rutas(tmp_path, credenciales=None, **extra):
    (tmp_path / "output").mkdir(exist_ok=True)
    (tmp_path / "input").mkdir(exist_ok=True)
    constantes = {"LOGS_FOLDER_PATH": repr(str(tmp_path / "logs")), "OUTPUT_PATH": repr(str(tmp_path / "output")),
                  "BOTS_LOCK_PATH": f"Path({str(tmp_path / 'orquestador.lock')!r})"}
    if credenciales is not None:
        constantes["CREDENTIALS_FILE_PATH"] = repr(str(credenciales))
    constantes.update(extra)
    return constantes


def leer_logs(tmp_path):
    return "\n".join(p.read_text(encoding="utf-8") for p in (tmp_path / "logs").rglob("*.log"))


def crear_xlsx(ruta, encabezados, filas):
    import openpyxl
    wb = openpyxl.Workbook()
    wb.active.append(encabezados)
    for fila in filas:
        wb.active.append(fila)
    wb.save(ruta)


# ----------------------------------------------------------------- get_factura.py: CAPTCHA

@pytest.fixture
def gf(tmp_path, credenciales, monkeypatch):
    monkeypatch.setenv("ORQUESTADOR_EN_EJECUCION", "1")
    return cargar_script("get_factura", tmp_path, **rutas(tmp_path, credenciales))


def test_captcha_reintenta_3_veces_y_luego_falla(gf, monkeypatch):
    abiertos, cerrados = [], []
    monkeypatch.setattr(gf, "open_driver", lambda url: abiertos.append(url) or object())
    monkeypatch.setattr(gf, "login_case", lambda driver: (_ for _ in ()).throw(TimeoutError("El CAPTCHA no fue resuelto en 5 minutos.")))
    monkeypatch.setattr(gf, "close_driver", lambda driver: cerrados.append(driver))
    with pytest.raises(gf.CaseLoginError, match="3 intentos"):
        gf.open_case_session()
    assert len(abiertos) == 3 and len(cerrados) == 3


def test_captcha_continua_si_un_reintento_funciona(gf, monkeypatch):
    intentos, cerrados = [], []
    def login(driver):
        intentos.append(driver)
        if len(intentos) < 3:
            raise TimeoutError("El CAPTCHA no fue resuelto en 5 minutos.")
    monkeypatch.setattr(gf, "open_driver", lambda url: object())
    monkeypatch.setattr(gf, "login_case", login)
    monkeypatch.setattr(gf, "close_driver", lambda driver: cerrados.append(driver))
    driver = gf.open_case_session()
    assert driver is intentos[-1] and len(intentos) == 3 and len(cerrados) == 2


def preparar_documentos(gf, tmp_path):
    crear_xlsx(gf.ARCHIVO_DOCUMENTOS_A_ITERAR, ["Referencia", "Documento compras", "Estado"], [["FE100", 4500000001, "OK"], ["FE200", 4500000002, "OK"]])


def test_main_termina_con_exit_code_3_si_el_captcha_falla(gf, tmp_path, monkeypatch):
    preparar_documentos(gf, tmp_path)
    monkeypatch.setattr(gf, "open_driver", lambda url: object())
    monkeypatch.setattr(gf, "login_case", lambda driver: (_ for _ in ()).throw(TimeoutError("El CAPTCHA no fue resuelto en 5 minutos.")))
    monkeypatch.setattr(gf, "close_driver", lambda driver: None)
    monkeypatch.setattr(sys, "argv", ["get_factura.py", "--get-factura", "--export-markdown", "--no-reprocess-all"])
    assert gf.main() == gf.CAPTCHA_EXIT_CODE == 3
    logs = leer_logs(tmp_path)
    assert logs.count("Falló el inicio de sesión en el sistema de casos (intento") == 3
    assert "RESULTADO: FALLIDA POR CAPTCHA | exit code 3" in logs


@pytest.mark.parametrize("falla_una, exit_esperado", [(False, 0), (True, 1)])
def test_main_exit_code_segun_facturas(gf, tmp_path, monkeypatch, falla_una, exit_esperado):
    preparar_documentos(gf, tmp_path)
    monkeypatch.setattr(gf, "abrir_sesion_case_http", lambda: None)
    def consultar(sesion, referencia, documento):
        if falla_una and referencia == "FE200":
            raise RuntimeError("El sistema de casos no respondió")
        return gf.ESTADO_OK, f"Factura {referencia}"
    monkeypatch.setattr(gf, "consultar_factura", consultar)
    monkeypatch.setattr(sys, "argv", ["get_factura.py", "--get-factura", "--export-markdown", "--no-reprocess-all"])
    assert gf.main() == exit_esperado
    assert os.path.isfile(gf.ARCHIVO_MARKDOWN)


def test_lock_compartido(tmp_path, credenciales, monkeypatch):
    monkeypatch.delenv("ORQUESTADOR_EN_EJECUCION", raising=False)
    gf = cargar_script("get_factura", tmp_path, **rutas(tmp_path, credenciales))
    lock = tmp_path / "orquestador.lock"
    lock.write_text(json.dumps({"equipo": platform.node(), "pid": os.getpid(), "inicio_ts": time.time()}), encoding="utf-8")
    assert gf.acquire_bots_lock() is False
    lock.write_text(json.dumps({"equipo": platform.node(), "pid": 999999, "inicio_ts": time.time()}), encoding="utf-8")
    assert gf.acquire_bots_lock() is True
    assert json.loads(lock.read_text(encoding="utf-8"))["pid"] == os.getpid()
    gf.release_bots_lock()
    assert not lock.exists()


# ----------------------------------------------------------------- main.py: fechas y exit codes

@pytest.fixture
def mp(tmp_path, credenciales, monkeypatch):
    monkeypatch.setenv("ORQUESTADOR_EN_EJECUCION", "1")
    return cargar_script("main", tmp_path, **rutas(tmp_path, credenciales, INPUT_PATH=repr(str(tmp_path / "input"))))


SIN_PASOS = ["--no-enter-date", "--no-download-report", "--no-process-file", "--no-format-table"]


def test_main_recibe_rango_de_fechas(mp, tmp_path, monkeypatch):
    llamadas = []
    monkeypatch.setattr(mp, "download_fagll_report", lambda inicio, fin: llamadas.append((inicio, fin)) or None)
    monkeypatch.setattr(sys, "argv", ["main.py", "--no-enter-date", "--download-report", "--process-file", "--format-table", "--fecha-inicial", "01/10/2026", "--fecha-final", "31/10/2026"])
    assert mp.main() == 1
    assert llamadas == [(datetime(2026, 10, 1), datetime(2026, 10, 31))]
    assert "Rango de fechas (sin calendario): 01/10/2026 - 31/10/2026" in leer_logs(tmp_path)


def test_main_exitoso_y_fechas_por_defecto(mp, tmp_path, monkeypatch):
    monkeypatch.setattr(sys, "argv", ["main.py", *SIN_PASOS])
    assert mp.main() == 0
    hoy = datetime.now()
    assert f"Rango de fechas (sin calendario): {hoy.replace(day=1):%d/%m/%Y} - {hoy:%d/%m/%Y}" in leer_logs(tmp_path)
    assert "RESULTADO: EXITOSA | exit code 0" in leer_logs(tmp_path)


@pytest.mark.parametrize("fechas", [["--fecha-inicial", "31/10/2026", "--fecha-final", "01/10/2026"], ["--fecha-inicial", "2026-10-01"]])
def test_main_fechas_invalidas(mp, monkeypatch, fechas):
    monkeypatch.setattr(sys, "argv", ["main.py", *SIN_PASOS, *fechas])
    assert mp.main() == 1


def test_main_falla_si_sap_no_termina(mp, tmp_path, monkeypatch):
    crear_xlsx(tmp_path / "input" / "Informe cuentas.xlsx", ["x"], [[1]])
    monkeypatch.setattr(mp, "process_file", lambda ruta: False)
    monkeypatch.setattr(sys, "argv", ["main.py", "--no-enter-date", "--no-download-report", "--process-file", "--no-format-table"])
    assert mp.main() == 1
    monkeypatch.setattr(sys, "argv", ["main.py", "--no-enter-date", "--no-download-report", "--no-process-file", "--format-table"])
    assert mp.main() == 1  # no existe el archivo de salida


# ----------------------------------------------------------------- enviar_correo.py

@pytest.fixture
def ec(tmp_path, monkeypatch):
    monkeypatch.setenv("ORQUESTADOR_EN_EJECUCION", "1")
    return cargar_script("enviar_correo", tmp_path, **rutas(tmp_path))


def test_correo_no_se_envia_sin_descripciones(ec, monkeypatch):
    crear_xlsx(ec.ARCHIVO_ADJUNTO, ["Referencia", "Texto Extraído"], [["A", "t"]])
    enviados = []
    monkeypatch.setattr(ec, "send_mail", lambda ruta: enviados.append(ruta) or True)
    monkeypatch.setattr(sys, "argv", ["enviar_correo.py", "--send-mail", "--fecha-inicial", "01/10/2026", "--fecha-final", "31/10/2026"])
    assert ec.main() == 1 and enviados == []


def test_correo_formato_destinatarios_y_adjunto(ec, monkeypatch):
    crear_xlsx(ec.ARCHIVO_ADJUNTO, ["Referencia", "Texto Extraído", "Descripción Extraída"], [["A", "t", "d"]])

    class Correo:
        def __init__(self):
            self.adjuntos, self.enviado = [], False
            self.Attachments = type("A", (), {"Add": lambda _, ruta: self.adjuntos.append(ruta)})()
        def Send(self):
            self.enviado = True

    correo = Correo()
    monkeypatch.setattr(ec, "get_outlook", lambda: type("O", (), {"CreateItem": lambda _, tipo: correo})())
    monkeypatch.setattr(sys, "argv", ["enviar_correo.py", "--send-mail", "--fecha-inicial", "01/10/2026", "--fecha-final", "31/10/2026"])
    assert ec.main() == 0
    assert correo.enviado and correo.adjuntos == [ec.ARCHIVO_ADJUNTO]
    assert (correo.To, correo.CC) == ("user@example.com", "manager@example.com")
    assert correo.Subject == "CONCILIACIÓN FACTURAS ACTIVOS FIJOS (01/10/2026 - 31/10/2026) – BOT ACTIVOS FIJOS"
    assert "para el periodo del 01/10/2026 al 31/10/2026" in correo.HTMLBody and "font-family: Calibri; font-size: 12pt;" in correo.HTMLBody
