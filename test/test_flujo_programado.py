"""Pruebas del cálculo de fechas, control de duplicados, órdenes y resultados de tools/flujo_programado.py."""
import json
import os
import subprocess
import sys
from datetime import date, datetime, timedelta, timezone

import pytest

from conftest import TOOLS

# Calendario oficial de festivos de Colombia
FESTIVOS_2026 = ["2026-01-01", "2026-01-12", "2026-03-23", "2026-04-02", "2026-04-03", "2026-05-01", "2026-05-18", "2026-06-08", "2026-06-15",
                 "2026-06-29", "2026-07-20", "2026-08-07", "2026-08-17", "2026-10-12", "2026-11-02", "2026-11-16", "2026-12-08", "2026-12-25"]
FESTIVOS_2027 = ["2027-01-01", "2027-01-11", "2027-03-22", "2027-03-25", "2027-03-26", "2027-05-01", "2027-05-10", "2027-05-31", "2027-06-07",
                 "2027-07-05", "2027-07-20", "2027-08-07", "2027-08-16", "2027-10-18", "2027-11-01", "2027-11-15", "2027-12-08", "2027-12-25"]


@pytest.mark.parametrize("anio, esperados", [(2026, FESTIVOS_2026), (2027, FESTIVOS_2027)])
def test_festivos_oficiales(flujo, anio, esperados):
    assert sorted(d.isoformat() for d in flujo.festivos_colombia(anio)) == esperados


# (hoy, ejecutar, periodo, fecha_inicial, fecha_final, por qué es un caso interesante)
CASOS = [
    ("2026-11-02", False, None, None, None, "1-nov domingo y 2-nov festivo (Todos los Santos)"),
    ("2026-11-03", True, "cierre_mes:2026-10", "01/10/2026", "31/10/2026", "primer hábil de nov = martes 3"),
    ("2026-11-20", True, "corte_20:2026-11", "01/11/2026", "20/11/2026", "20 en viernes hábil"),
    ("2026-09-20", False, None, None, None, "20-sep domingo"),
    ("2026-09-21", True, "corte_20:2026-09", "01/09/2026", "21/09/2026", "20-sep domingo -> lunes 21"),
    ("2026-06-20", False, None, None, None, "20-jun sábado"),
    ("2026-06-22", True, "corte_20:2026-06", "01/06/2026", "22/06/2026", "20-jun sábado -> lunes 22"),
    ("2026-07-20", False, None, None, None, "20-jul festivo (Independencia)"),
    ("2026-07-21", True, "corte_20:2026-07", "01/07/2026", "21/07/2026", "20-jul lunes festivo -> martes 21"),
    ("2026-12-21", True, "corte_20:2026-12", "01/12/2026", "21/12/2026", "20-dic domingo -> lunes 21"),
    ("2026-08-03", True, "cierre_mes:2026-07", "01/07/2026", "31/07/2026", "1-ago sábado -> lunes 3"),
    ("2026-05-04", True, "cierre_mes:2026-04", "01/04/2026", "30/04/2026", "1-may festivo viernes -> lunes 4"),
    ("2027-01-04", True, "cierre_mes:2026-12", "01/12/2026", "31/12/2026", "1-ene festivo viernes -> lunes 4 (cambio de año)"),
    ("2027-03-22", False, None, None, None, "20-mar sábado, 22 festivo (San José)"),
    ("2027-03-23", True, "corte_20:2027-03", "01/03/2027", "23/03/2027", "20 sáb, 21 dom, 22 festivo -> martes 23"),
    ("2027-05-03", True, "cierre_mes:2027-04", "01/04/2027", "30/04/2027", "1-may sábado festivo -> lunes 3"),
    ("2027-03-01", True, "cierre_mes:2027-02", "01/02/2027", "28/02/2027", "febrero de 28 días"),
    ("2028-03-01", True, "cierre_mes:2028-02", "01/02/2028", "29/02/2028", "febrero bisiesto"),
    ("2027-07-21", True, "corte_20:2027-07", "01/07/2027", "21/07/2027", "20-jul martes festivo -> miércoles 21"),
    ("2026-11-04", False, None, None, None, "el 3 fue el día objetivo y el último de la ventana del cierre"),
    ("2026-12-03", True, "cierre_mes:2026-11", "01/11/2026", "30/11/2026", "recuperación: el 1 no corrió (sin registro); el 3 es el último día"),
    ("2026-12-04", False, None, None, None, "fuera de la ventana del cierre (1-3)"),
    ("2026-11-23", True, "corte_20:2026-11", "01/11/2026", "23/11/2026", "recuperación: el 20 no corrió (sin registro); el 23 es el último día"),
    ("2026-11-24", False, None, None, None, "fuera de la ventana del corte (20-23)"),
    ("2026-11-17", False, None, None, None, "día hábil sin corte"),
]


@pytest.mark.parametrize("hoy, ejecutar, periodo, fi, ff, caso", CASOS, ids=[c[-1] for c in CASOS])
def test_casos_de_fechas(flujo, hoy, ejecutar, periodo, fi, ff, caso):
    r = flujo.verificar(date.fromisoformat(hoy), {})
    assert r["ejecutar"] is ejecutar, r
    if ejecutar:
        assert (r["periodo"], r["fecha_inicial"], r["fecha_final"]) == (periodo, fi, ff)


def test_barrido_24_meses(flujo):
    """Para cada mes de 2026-2027, el primer día en que verificar() dice ejecutar es el día objetivo, que es hábil, cae en
    la ventana del cron (1-4 / 20-23) y es el primer día hábil desde el 1 (cierre) o desde el 20 (corte)."""
    primer_dia = {}
    d = date(2026, 1, 1)
    while d <= date(2027, 12, 31):
        r = flujo.verificar(d, {})
        if r["ejecutar"]:
            assert flujo.es_habil(d)
            primer_dia.setdefault(r["periodo"], (d, r))
        d += timedelta(days=1)
    assert len(primer_dia) == 48
    for periodo, (d, r) in primer_dia.items():
        tipo = periodo.split(":")[0]
        inicio = date(d.year, d.month, 1 if tipo == "cierre_mes" else 20)
        assert all(not flujo.es_habil(inicio + timedelta(days=i)) for i in range((d - inicio).days)), periodo
        assert d.day in range(1, 5) or d.day in range(20, 24), periodo
        if tipo == "corte_20":
            assert (r["fecha_inicial"], r["fecha_final"]) == (d.replace(day=1).strftime("%d/%m/%Y"), d.strftime("%d/%m/%Y"))
        else:
            fin = d.replace(day=1) - timedelta(days=1)
            assert (r["fecha_inicial"], r["fecha_final"]) == (fin.replace(day=1).strftime("%d/%m/%Y"), fin.strftime("%d/%m/%Y"))


def test_ventana_del_cron_2026_2040(flujo):
    for anio in range(2026, 2041):
        for mes in range(1, 13):
            for _, periodo, objetivo, _, _ in flujo.periodos_del_mes(anio, mes):
                assert objetivo.day in range(1, 5) or objetivo.day in range(20, 24), periodo


@pytest.mark.parametrize("estado_periodo", ["COMPLETADA", "EN_CURSO"])
def test_no_repite_periodo_completado_o_en_curso(flujo, estado_periodo):
    estado = {"cierre_mes:2026-10": {"estado": estado_periodo, "fecha_inicial": "01/10/2026", "fecha_final": "31/10/2026"}}
    for hoy in ("2026-11-03",):
        r = flujo.verificar(date.fromisoformat(hoy), estado)
        assert r["ejecutar"] is False and "ya se ejecutó" in r["motivo"]
    assert flujo.verificar(date(2026, 11, 20), estado)["ejecutar"] is True


@pytest.mark.parametrize("estado_periodo", ["FALLIDA", "FALLIDA_CAPTCHA", "INTERRUMPIDA", "RECHAZADA"])
def test_reintenta_periodo_fallido_dentro_de_su_ventana(flujo, estado_periodo):
    """Como el corte_20 de noviembre de 2026: falló el 20 y el 23; se reintenta solo con el rango original (01/11 - 20/11)."""
    estado = {"corte_20:2026-11": {"estado": estado_periodo, "detalle": "get_factura falló", "tipo": "corte_20", "fecha_inicial": "01/11/2026", "fecha_final": "20/11/2026"}}
    for hoy in ("2026-11-20", "2026-11-23"):
        r = flujo.verificar(date.fromisoformat(hoy), estado)
        assert (r["ejecutar"], r["repetir"], r["periodo"], r["tipo"], r["fecha_inicial"], r["fecha_final"]) == (True, True, "corte_20:2026-11", "corte_20", "01/11/2026", "20/11/2026")
        assert f"quedó {estado_periodo} (get_factura falló)" in r["motivo"] and "se reintenta" in r["motivo"]
    # La ventana del corte_20 de noviembre va del 20 al 23; después ya solo se relanza a mano (--relanzar)
    assert flujo.verificar(date(2026, 11, 24), estado)["ejecutar"] is False
    assert flujo.verificar_relanzar(estado)["periodo"] == "corte_20:2026-11"


def test_periodo_nuevo_no_se_marca_como_repetido(flujo):
    r = flujo.verificar(date(2026, 11, 20), {"cierre_mes:2026-10": {"estado": "FALLIDA"}})
    assert (r["ejecutar"], r["repetir"], r["periodo"], r["fecha_final"]) == (True, False, "corte_20:2026-11", "20/11/2026")


def test_relanzar_toma_el_ultimo_periodo_no_completado(flujo):
    estado = {
        "corte_20:2026-10": {"estado": "COMPLETADA", "inicio": "2026-10-20T07:00:00-05:00", "tipo": "corte_20", "fecha_inicial": "01/10/2026", "fecha_final": "20/10/2026"},
        "cierre_mes:2026-10": {"estado": "FALLIDA_CAPTCHA", "inicio": "2026-11-03T07:00:00-05:00", "tipo": "cierre_mes", "fecha_inicial": "01/10/2026", "fecha_final": "31/10/2026"},
    }
    r = flujo.verificar_relanzar(estado)
    assert (r["ejecutar"], r["repetir"], r["periodo"], r["fecha_inicial"], r["fecha_final"]) == (True, True, "cierre_mes:2026-10", "01/10/2026", "31/10/2026")
    estado["cierre_mes:2026-10"]["estado"] = "COMPLETADA"
    assert flujo.verificar_relanzar(estado)["ejecutar"] is False


def test_lanzar_crea_orden_que_el_orquestador_acepta(flujo, orquestador, tmp_path):
    """La orden que crea lanzar() pasa la validación real del orquestador y produce los comandos esperados."""
    (tmp_path / "ordenes").mkdir()
    estado = tmp_path / "ejecuciones"
    r = flujo.lanzar("conciliacion_activos_fijos", "01/10/2026", "31/10/2026", periodo="cierre_mes:2026-10", orquestador=tmp_path, ruta_estado=estado, tipo="cierre_mes")
    orden = json.loads((tmp_path / "ordenes" / r["orden"]).read_text(encoding="utf-8"))
    assert set(orden) <= {"accion", "parametros", "creada", "repetir", "solicitado_por", "comentario"}
    config = orquestador.load_config()
    creada = orquestador.order_created_at(orden, 0)
    accion, comandos = orquestador.build_commands(orden, config, creada)
    assert accion == "conciliacion_activos_fijos"
    assert [c["nombre"] for c in comandos] == ["Activos fijos - SAP", "Activos fijos - Facturas Case"]
    assert comandos[0]["comando"][1].endswith(r"src\main.py")
    assert comandos[0]["comando"][2:] == ["--no-enter-date", "--download-report", "--process-file", "--format-table", "--fecha-inicial", "01/10/2026", "--fecha-final", "31/10/2026"]
    assert comandos[1]["comando"][1].endswith(r"src\get_factura.py")
    assert comandos[1]["comando"][2:] == ["--get-factura", "--export-markdown", "--no-reprocess-all"]
    registro = flujo.leer_estado(estado)["cierre_mes:2026-10"]
    assert (registro["estado"], registro["ordenes"], registro["fecha_final"]) == ("EN_CURSO", [r["orden"]], "31/10/2026")
    assert r["evento"] and os.path.isfile(r["evento"])

    r2 = flujo.lanzar("correo_activos_fijos", "01/10/2026", "31/10/2026", periodo="cierre_mes:2026-10", orquestador=tmp_path, ruta_estado=estado)
    orden2 = json.loads((tmp_path / "ordenes" / r2["orden"]).read_text(encoding="utf-8"))
    _, comandos2 = orquestador.build_commands(orden2, config, orquestador.order_created_at(orden2, 0))
    assert comandos2[0]["comando"][1].endswith(r"src\enviar_correo.py")
    assert comandos2[0]["comando"][2:] == ["--send-mail", "--fecha-inicial", "01/10/2026", "--fecha-final", "31/10/2026"]


def test_eventos_en_archivos_nuevos_sin_sobrescribir(flujo, tmp_path):
    carpeta = tmp_path / "ejecuciones"
    flujo.registrar("cierre_mes:2026-10", "EN_CURSO", "orden A", carpeta, orden="A.json", tipo="cierre_mes", fecha_inicial="01/10/2026", fecha_final="31/10/2026")
    flujo.registrar("cierre_mes:2026-10", "FALLIDA_CAPTCHA", "CAPTCHA", carpeta)
    flujo.registrar("cierre_mes:2026-10", "EN_CURSO", "orden B", carpeta, orden="B.json", fecha_inicial="05/10/2026", fecha_final="05/10/2026")
    final = flujo.registrar("cierre_mes:2026-10", "COMPLETADA", "Correo enviado", carpeta)
    assert len(list(carpeta.glob("*.json"))) == 4
    assert (final["estado"], final["ordenes"], final["fecha_inicial"], final["fecha_final"], len(final["historial"])) == ("COMPLETADA", ["A.json", "B.json"], "01/10/2026", "31/10/2026", 4)
    assert ":" not in os.path.basename(final["evento"])


def test_hora_de_colombia(flujo):
    assert flujo.ahora().endswith("-05:00")
    assert flujo.fecha_local("2026-11-03T13:00:00+00:00") == datetime(2026, 11, 3, 8, 0)
    assert flujo.fecha_local("2026-11-03T08:00:00") == datetime(2026, 11, 3, 8, 0)
    utc = datetime.now(timezone.utc).replace(tzinfo=None)
    assert abs((flujo.ahora_local() - (utc - timedelta(hours=5))).total_seconds()) < 5


def cli(*argumentos):
    r = subprocess.run([sys.executable, str(TOOLS / "flujo_programado.py"), *map(str, argumentos)], capture_output=True, text=True, encoding="utf-8", timeout=120)
    assert r.returncode == 0, r.stderr
    return json.loads(r.stdout)


def test_linea_de_comandos_sobre_copias_como_en_cowork(tmp_path):
    """El flujo de Cowork: verificar, lanzar y registrar sobre copias locales y clasificar el resultado copiado."""
    ejecuciones, orq = tmp_path / "ejecuciones", tmp_path / "orq"
    (orq / "ordenes" / "procesadas").mkdir(parents=True)
    base = ["--ejecuciones", ejecuciones, "--orquestador", orq]
    v = cli(*base, "verificar", "--hoy", "2026-11-03")
    assert (v["ejecutar"], v["periodo"], v["fecha_inicial"], v["fecha_final"]) == (True, "cierre_mes:2026-10", "01/10/2026", "31/10/2026")
    l = cli(*base, "lanzar", "--accion", "conciliacion_activos_fijos", "--periodo", v["periodo"], "--tipo", v["tipo"], "--fecha-inicial", v["fecha_inicial"], "--fecha-final", v["fecha_final"])
    assert (orq / "ordenes" / l["orden"]).is_file() and os.path.dirname(l["evento"]) == str(ejecuciones)
    assert cli(*base, "verificar", "--hoy", "2026-11-03")["ejecutar"] is False
    resultado = orq / "ordenes" / "procesadas" / f"2026_11_03_09_00_00_{l['orden'][:-5]}.resultado.json"
    resultado.write_text(json.dumps({"accion": "conciliacion_activos_fijos", "resultado": "FALLIDA", "pasos": [
        {"nombre": "Activos fijos - SAP", "resultado": "OK", "exit_code": 0}, {"nombre": "Activos fijos - Facturas Case", "resultado": "FALLÓ", "exit_code": 3}]}), encoding="utf-8")
    c = cli("clasificar", "--resultado", resultado)
    assert c["clasificacion"] == "FALLIDA_CAPTCHA" and "relanzar con intervención del usuario" in c["mensaje"]
    r = cli(*base, "registrar", "--periodo", v["periodo"], "--estado", "FALLIDA_CAPTCHA", "--detalle", "CAPTCHA")
    assert r["estado"] == "FALLIDA_CAPTCHA" and len(list(ejecuciones.glob("*.json"))) == 2
    reintento = cli(*base, "verificar", "--hoy", "2026-11-03")
    assert (reintento["ejecutar"], reintento["repetir"], reintento["fecha_inicial"], reintento["fecha_final"]) == (True, True, "01/10/2026", "31/10/2026")
    rel = cli(*base, "verificar", "--relanzar")
    assert (rel["ejecutar"], rel["repetir"], rel["periodo"]) == (True, True, "cierre_mes:2026-10")
    k = cli(*base, "esperar-cadena", "--max-minutos", "0")
    assert "libre" in k and "motivo" in k


def test_lanzar_rechaza_accion_o_fecha_invalida(flujo, tmp_path):
    (tmp_path / "ordenes").mkdir()
    with pytest.raises(ValueError):
        flujo.lanzar("causaciones", "01/10/2026", "31/10/2026", orquestador=tmp_path)
    with pytest.raises(ValueError):
        flujo.lanzar("conciliacion_activos_fijos", "2026-10-01", "31/10/2026", orquestador=tmp_path)


def resultado_simulado(tmp_path, nombre_orden, resultado, pasos, error=None):
    procesadas = tmp_path / "ordenes" / "procesadas"
    procesadas.mkdir(parents=True, exist_ok=True)
    stamp = datetime.now().strftime("%Y_%m_%d_%H_%M_%S")
    data = {"orden": nombre_orden, "accion": "conciliacion_activos_fijos", "resultado": resultado, "pasos": pasos, "error": error}
    (procesadas / f"{stamp}_{nombre_orden[:-5]}.resultado.json").write_text(json.dumps(data), encoding="utf-8")


PASO_SAP_OK = {"nombre": "Activos fijos - SAP", "resultado": "OK", "exit_code": 0, "duracion": "0:08:00", "error": None}


def test_esperar_detecta_captcha_y_arma_la_notificacion(flujo, tmp_path):
    nombre = "conciliacion_activos_fijos_20261103_070000.json"
    resultado_simulado(tmp_path, nombre, "FALLIDA", [PASO_SAP_OK, {"nombre": "Activos fijos - Facturas Case", "resultado": "FALLÓ", "exit_code": 3, "duracion": "0:16:10", "error": None}])
    r = flujo.esperar(nombre, max_minutos=0, orquestador=tmp_path)
    assert (r["estado"], r["clasificacion"]) == ("TERMINADA", "FALLIDA_CAPTCHA")
    assert "relanzar con intervención del usuario" in r["mensaje"] and "no se extrajeron las descripciones ni se envió el correo" in r["mensaje"]


@pytest.mark.parametrize("resultado, pasos, clasificacion", [
    ("EXITOSA", [PASO_SAP_OK, {**PASO_SAP_OK, "nombre": "Activos fijos - Facturas Case"}], "EXITOSA"),
    ("FALLIDA", [{**PASO_SAP_OK, "resultado": "FALLÓ", "exit_code": 1}], "FALLIDA"),
    ("FALLIDA", [PASO_SAP_OK, {"nombre": "Activos fijos - Facturas Case", "resultado": "FALLÓ", "exit_code": 1}], "FALLIDA"),
    ("RECHAZADA", [], "RECHAZADA"),
    ("INTERRUMPIDA", [], "INTERRUMPIDA"),
])
def test_esperar_clasifica_resultados(flujo, tmp_path, resultado, pasos, clasificacion):
    nombre = "conciliacion_activos_fijos_20261103_070000.json"
    resultado_simulado(tmp_path, nombre, resultado, pasos, error="motivo")
    assert flujo.esperar(nombre, max_minutos=0, orquestador=tmp_path)["clasificacion"] == clasificacion


def test_esperar_orden_pendiente_y_en_curso(flujo, tmp_path):
    (tmp_path / "ordenes" / "en_curso").mkdir(parents=True)
    nombre = "conciliacion_activos_fijos_20261103_070000.json"
    (tmp_path / "ordenes" / nombre).write_text("{}", encoding="utf-8")
    assert flujo.esperar(nombre, max_minutos=0, orquestador=tmp_path)["estado"] == "PENDIENTE"
    (tmp_path / "ordenes" / nombre).rename(tmp_path / "ordenes" / "en_curso" / f"2026_11_03_07_05_00_{nombre}")
    assert flujo.esperar(nombre, max_minutos=0, orquestador=tmp_path)["estado"] == "EN_CURSO"


def orden(accion, creada, fin=None, resultado=None):
    dia = date(2026, 11, 20)
    hora = lambda h: datetime.combine(dia, datetime.strptime(h, "%H:%M").time())
    return {"accion": accion, "creada": hora(creada), "fin": hora(fin) if fin else None, "resultado": resultado}


CADENA_NORMAL = [orden("causaciones", "08:05", "08:30", "EXITOSA"), orden("cambiar_estado", "08:40", "10:10", "EXITOSA"), orden("cierre_casos", "10:15", "11:20", "EXITOSA")]


@pytest.mark.parametrize("hora, registros, libre, texto", [
    ("08:00", [], False, "Esperando a que la tarea diaria cree la orden de causaciones"),
    ("09:30", [], True, "no hay órdenes de la cadena"),
    ("09:00", CADENA_NORMAL, False, "en curso: cambiar_estado"),
    ("08:35", CADENA_NORMAL, False, "Esperando la siguiente orden"),
    ("10:12", CADENA_NORMAL, False, "Esperando la siguiente orden"),
    ("11:21", CADENA_NORMAL, True, "terminó (cierre_casos EXITOSA a las 11:20)"),
    ("09:10", [orden("causaciones", "08:05", "08:11", "FALLIDA")], False, "Esperando la siguiente orden"),
    ("09:11", [orden("causaciones", "08:05", "08:11", "FALLIDA")], True, "se detuvo"),
    ("11:00", [orden("cierre_casos", "10:15", "10:40", "FALLIDA"), orden("cierre_casos", "10:41")], False, "en curso: cierre_casos"),
    ("14:00", [orden("cierre_casos", "13:00")], True, "Son más de las 14:00"),
])
def test_espera_de_la_cadena_de_causaciones(flujo, hora, registros, libre, texto):
    momento = datetime.combine(date(2026, 11, 20), datetime.strptime(hora, "%H:%M").time())
    r = flujo.estado_cadena(momento, registros)
    assert r["libre"] is libre and texto in r["motivo"], r


def test_ordenes_cadena_lee_procesadas_en_curso_y_pendientes(flujo, tmp_path):
    base = tmp_path / "ordenes"
    (base / "procesadas").mkdir(parents=True), (base / "en_curso").mkdir()
    (base / "procesadas" / "2026_11_20_08_06_16_causaciones_20261120_080530.resultado.json").write_text(json.dumps(
        {"accion": "causaciones", "creada": "2026-11-20T08:05:30", "fin": "2026-11-20T08:30:00", "resultado": "EXITOSA"}), encoding="utf-8")
    (base / "procesadas" / "2026_11_19_08_06_16_causaciones_20261119_080530.resultado.json").write_text(json.dumps(
        {"accion": "causaciones", "creada": "2026-11-19T08:05:30", "fin": "2026-11-19T08:30:00", "resultado": "EXITOSA"}), encoding="utf-8")
    (base / "en_curso" / "2026_11_20_08_41_16_cambiar_estado_20261120_083900.json").write_text(json.dumps(
        {"accion": "cambiar_estado", "creada": "2026-11-20T08:39:00-05:00"}), encoding="utf-8")
    (base / "conciliacion_activos_fijos_20261120_080000.json").write_text(json.dumps({"accion": "conciliacion_activos_fijos"}), encoding="utf-8")
    regs = flujo.ordenes_cadena(date(2026, 11, 20), tmp_path)
    assert sorted((r["accion"], r["fin"] is None) for r in regs) == [("cambiar_estado", True), ("causaciones", False)]
    assert flujo.estado_cadena(datetime(2026, 11, 20, 9, 0), regs)["libre"] is False


def crear_xlsx(ruta, encabezados, filas):
    import openpyxl
    wb = openpyxl.Workbook()
    wb.active.append(encabezados)
    for fila in filas:
        wb.active.append(fila)
    wb.save(ruta)


def test_publicar_descripciones(flujo, tmp_path):
    output, salida = tmp_path / "output", tmp_path / "salida"
    output.mkdir(), salida.mkdir()
    crear_xlsx(output / "documentos_procesados.xlsx", ["Referencia", "Texto Extraído"], [["A", "t1"], ["B", "t2"]])
    (output / "documentos_procesados.md").write_text("| Referencia | Texto Extraído |", encoding="utf-8")
    crear_xlsx(salida / "documentos_procesados.xlsx", ["Referencia", "Texto Extraído", "Descripción Extraída"], [["A", "t1", "d1"], ["B", "t2", "d2"]])
    (salida / "documentos_procesados.md").write_text("| Referencia | Texto Extraído | Descripción Extraída |", encoding="utf-8")
    assert flujo.publicar(salida, output)["filas"] == 2
    assert "Descripción Extraída" in (output / "documentos_procesados.md").read_text(encoding="utf-8")

    crear_xlsx(salida / "documentos_procesados.xlsx", ["Referencia", "Texto Extraído", "Descripción Extraída"], [["A", "t1", "d1"]])
    with pytest.raises(ValueError, match="filas"):
        flujo.publicar(salida, output)
