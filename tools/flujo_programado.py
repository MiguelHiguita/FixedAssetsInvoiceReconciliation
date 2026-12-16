#!/usr/bin/env python3
"""Flujo programado de la conciliación de facturas de activos fijos (lo usa la tarea programada de Claude).

Opciones globales (van antes del comando; sirven para trabajar sobre copias, p. ej. desde Cowork):
  --ejecuciones <carpeta>  eventos de los periodos (por defecto logs/programacion/ejecuciones del proyecto)
  --orquestador <carpeta>  carpeta del orquestador (por defecto la de red)
  --output <carpeta>       carpeta output del proyecto (solo para publicar)

Uso:
  python flujo_programado.py verificar [--hoy AAAA-MM-DD] [--relanzar]
      -> JSON: si hoy corresponde ejecutar, tipo de corte, periodo y rango de fechas (dd/mm/aaaa)
  python flujo_programado.py lanzar --accion conciliacion_activos_fijos|correo_activos_fijos --periodo P
                                    --fecha-inicial dd/mm/aaaa --fecha-final dd/mm/aaaa [--repetir]
      -> crea la orden en la carpeta ordenes del orquestador y la registra en el periodo
  python flujo_programado.py esperar-cadena [--max-minutos 9]
      -> espera a que termine la cadena diaria de causaciones (causaciones -> cambiar_estado -> cierre) para no
         intercalar órdenes con ella; "libre": true cuando terminó, no hubo cadena hoy o se llegó a LIMITE_CADENA
  python flujo_programado.py esperar --orden <archivo.json> [--max-minutos 9]
      -> sigue la orden hasta su .resultado.json (estado PENDIENTE / EN_CURSO / TERMINADA y su clasificación)
  python flujo_programado.py clasificar --resultado <archivo.resultado.json>
      -> clasificación y mensaje de un resultado ya copiado (lo mismo que 'esperar' cuando la orden terminó)
  python flujo_programado.py publicar --origen <carpeta>
      -> copia el .md y el .xlsx con 'Descripción Extraída' (salida de la skill) sobre los de la carpeta output
  python flujo_programado.py registrar --periodo P --estado ESTADO [--detalle "..."]
  python flujo_programado.py calendario --anio AAAA
      -> festivos de Colombia y días de ejecución del año (para revisión)

Reglas de fechas (solo días hábiles: sin sábados, domingos ni festivos de Colombia):
  - corte_20:   día 20 del mes o el siguiente día hábil; rango = 1.º del mes actual -> día de ejecución
  - cierre_mes: primer día hábil del mes; rango = 1.º -> último día del mes anterior
Cada periodo queda registrado en logs/programacion/ejecuciones (un archivo nuevo por cada cambio de estado, nunca se
reescribe uno existente). Si el PC o la app estuvieron apagados el día exacto, se ejecuta el siguiente día hábil (hasta
el día DIA_LIMITE del mes: 3 en cierre_mes y 23 en corte_20, o el día objetivo si cae después). Un periodo COMPLETADA o
EN_CURSO no se repite; uno que terminó FALLIDA, FALLIDA_CAPTCHA, INTERRUMPIDA o RECHAZADA se reintenta solo en la
siguiente ejecución que caiga en su ventana, con el mismo rango de fechas y "repetir". Fuera de la ventana, o para relanzarlo de inmediato, se usa --relanzar (tarea "Relanzar conciliación activos fijos").
Todas las fechas y horas son de Colombia (UTC-5), aunque el equipo donde corra el script esté en otra zona horaria.
"""
import argparse
import glob
import json
import os
import shutil
import sys
import time
from datetime import date, datetime, timedelta, timezone
from pathlib import Path

if sys.stdout is not None and hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")

PROYECTO_PATH = Path(__file__).resolve().parent.parent
OUTPUT_PATH = PROYECTO_PATH / "output"
LOGS_PATH = PROYECTO_PATH / "logs"
ESTADO_PATH = LOGS_PATH / "programacion" / "ejecuciones"
ORQUESTADOR_PATH = Path(os.getenv("ORCHESTRATOR_PATH", r"C:\path\to\orchestrator"))

ZONA_COLOMBIA = timezone(timedelta(hours=-5))  # Colombia no tiene horario de verano
ACCIONES = ("conciliacion_activos_fijos", "correo_activos_fijos")
COL_DESC = "Descripción Extraída"
ARCHIVOS_SALIDA = ("documentos_procesados.md", "documentos_procesados.xlsx")
CAPTCHA_EXIT_CODE = 3           # exit code de get_factura.py cuando el CAPTCHA falla en los 3 intentos
DIA_LIMITE = {"cierre_mes": 3, "corte_20": 23}
# Estados en que un periodo se reintenta solo mientras siga en su ventana. COMPLETADA no se repite (evita un segundo
# correo) y EN_CURSO tampoco (la orden puede seguir corriendo, o el correo pudo salir sin alcanzar a registrarse).
ESTADOS_REINTENTO = ("FALLIDA", "FALLIDA_CAPTCHA", "INTERRUMPIDA", "RECHAZADA")
LOGS_BOTS = {"Activos fijos - SAP": "extraccion_sap", "Activos fijos - Facturas Case": "facturas_case", "Activos fijos - Correo": "correo"}

# Cadena diaria de causaciones (la lanza otra tarea programada entre 8:00 y 8:45): activos fijos espera a que termine
CADENA_CAUSACIONES = ("causaciones", "cambiar_estado", "cierre_casos", "cambiar_y_cerrar", "causacion_completa")
CIERRES_CADENA = ("cierre_casos", "cambiar_y_cerrar", "causacion_completa")
SIN_CADENA_HASTA = "09:30"      # si a esta hora no hay órdenes de la cadena creadas hoy, hoy no hay cadena
PAUSA_FIN_CADENA = 60           # minutos sin una nueva orden de la cadena después de la última = la cadena terminó o se detuvo
LIMITE_CADENA = "14:00"         # a esta hora se lanza activos fijos aunque la cadena siga


# ----------------------------------------------------------------- calendario
def pascua(anio):
    """Domingo de Pascua (algoritmo gregoriano anónimo)."""
    a, b, c = anio % 19, anio // 100, anio % 100
    d, e = b // 4, b % 4
    f = (b + 8) // 25
    g = (b - f + 1) // 3
    h = (19 * a + b - d - g + 15) % 30
    i, k = c // 4, c % 4
    l = (32 + 2 * e + 2 * i - h - k) % 7
    m = (a + 11 * h + 22 * l) // 451
    mes = (h + l - 7 * m + 114) // 31
    dia = (h + l - 7 * m + 114) % 31 + 1
    return date(anio, mes, dia)


def siguiente_lunes(d):
    return d + timedelta(days=(7 - d.weekday()) % 7)


def festivos_colombia(anio):
    """{fecha: nombre} de los 18 festivos de Colombia (Ley 51 de 1983 'Emiliani' y Semana Santa)."""
    p = pascua(anio)
    festivos = {
        date(anio, 1, 1): "Año Nuevo",
        siguiente_lunes(date(anio, 1, 6)): "Reyes Magos",
        siguiente_lunes(date(anio, 3, 19)): "San José",
        p - timedelta(days=3): "Jueves Santo",
        p - timedelta(days=2): "Viernes Santo",
        date(anio, 5, 1): "Día del Trabajo",
        p + timedelta(days=43): "Ascensión del Señor",
        p + timedelta(days=64): "Corpus Christi",
        p + timedelta(days=71): "Sagrado Corazón",
        siguiente_lunes(date(anio, 6, 29)): "San Pedro y San Pablo",
        date(anio, 7, 20): "Independencia",
        date(anio, 8, 7): "Batalla de Boyacá",
        siguiente_lunes(date(anio, 8, 15)): "Asunción de la Virgen",
        siguiente_lunes(date(anio, 10, 12)): "Día de la Raza",
        siguiente_lunes(date(anio, 11, 1)): "Todos los Santos",
        siguiente_lunes(date(anio, 11, 11)): "Independencia de Cartagena",
        date(anio, 12, 8): "Inmaculada Concepción",
        date(anio, 12, 25): "Navidad",
    }
    return festivos


def motivo_no_habil(d):
    """None si d es día hábil; si no, el motivo (sábado, domingo o el nombre del festivo)."""
    if d.weekday() == 5:
        return "sábado"
    if d.weekday() == 6:
        return "domingo"
    festivo = festivos_colombia(d.year).get(d)
    return f"festivo ({festivo})" if festivo else None


def es_habil(d):
    return motivo_no_habil(d) is None


def primer_habil_desde(d):
    while not es_habil(d):
        d += timedelta(days=1)
    return d


def fmt(d):
    return d.strftime("%d/%m/%Y")


def periodos_del_mes(anio, mes):
    """Los dos cortes que se ejecutan en el mes (anio, mes): (tipo, periodo, día objetivo, fecha inicial, fecha final o
    None si es el día de ejecución)."""
    primero = date(anio, mes, 1)
    fin_anterior = primero - timedelta(days=1)
    return [
        ("cierre_mes", f"cierre_mes:{fin_anterior:%Y-%m}", primer_habil_desde(primero), fin_anterior.replace(day=1), fin_anterior),
        ("corte_20", f"corte_20:{primero:%Y-%m}", primer_habil_desde(date(anio, mes, 20)), primero, None),
    ]


# ----------------------------------------------------------------- hora de Colombia
def ahora_local():
    """Fecha y hora actual de Colombia, sin zona (como las que escribe el orquestador)."""
    return datetime.now(ZONA_COLOMBIA).replace(tzinfo=None)


def ahora():
    return datetime.now(ZONA_COLOMBIA).isoformat(timespec="seconds")


# ----------------------------------------------------------------- estado (control de duplicados)
def leer_estado(ruta=None):
    """{periodo: {estado, tipo, fecha_inicial, fecha_final, inicio, actualizado, ordenes, historial}} a partir de los
    eventos de la carpeta (uno por archivo, en el orden de su nombre)."""
    carpeta = Path(ruta or ESTADO_PATH)
    estado = {}
    for archivo in sorted(carpeta.glob("*.json")) if carpeta.is_dir() else []:
        try:
            with open(archivo, encoding="utf-8-sig") as f:
                evento = json.load(f)
        except (OSError, ValueError):
            continue
        registro = estado.setdefault(evento["periodo"], {"inicio": evento.get("momento"), "ordenes": [], "historial": []})
        for clave in ("tipo", "fecha_inicial", "fecha_final"):
            if evento.get(clave) and not registro.get(clave):
                registro[clave] = evento[clave]
        if evento.get("orden"):
            registro["ordenes"].append(evento["orden"])
        if evento.get("detalle"):
            registro["detalle"] = evento["detalle"]
        registro["estado"] = evento.get("estado")
        registro["actualizado"] = evento.get("momento")
        registro["historial"].append(f"{evento.get('momento')} {evento.get('estado')}" + (f": {evento['detalle']}" if evento.get("detalle") else ""))
    return estado


def registrar(periodo, estado_periodo, detalle=None, ruta=None, orden=None, **datos):
    """Registra un cambio de estado del periodo en un archivo NUEVO (así nunca se sobrescribe un archivo existente, lo que
    falla a veces al guardar desde Cowork). Retorna el registro del periodo y la ruta del archivo del evento."""
    carpeta = Path(ruta or ESTADO_PATH)
    carpeta.mkdir(parents=True, exist_ok=True)
    evento = {"periodo": periodo, "estado": estado_periodo, "momento": ahora(), "detalle": detalle, "orden": orden, **{k: v for k, v in datos.items() if v}}
    archivo = carpeta / f"{periodo.replace(':', '_')}__{ahora_local():%Y%m%d_%H%M%S_%f}__{estado_periodo}.json"
    with open(archivo, "x", encoding="utf-8") as f:
        json.dump(evento, f, ensure_ascii=False, indent=1)
    return {"evento": str(archivo), **leer_estado(carpeta)[periodo]}


# ----------------------------------------------------------------- verificar
def verificar(hoy, estado):
    """Decide si hoy corresponde ejecutar el flujo. Retorna un dict listo para imprimir como JSON."""
    base = {"hoy": hoy.isoformat(), "ejecutar": False}
    no_habil = motivo_no_habil(hoy)
    if no_habil:
        return {**base, "motivo": f"Hoy no es día hábil: {no_habil}."}
    for tipo, periodo, objetivo, inicial, final in periodos_del_mes(hoy.year, hoy.month):
        if not (objetivo <= hoy <= max(objetivo, objetivo.replace(day=DIA_LIMITE[tipo]))):
            continue
        datos = {**base, "tipo": tipo, "periodo": periodo, "dia_objetivo": objetivo.isoformat(), "fecha_inicial": fmt(inicial), "fecha_final": fmt(final or hoy)}
        if periodo in estado:
            registro = estado[periodo]
            if registro.get("estado") in ESTADOS_REINTENTO:
                detalle = f" ({registro['detalle']})" if registro.get("detalle") else ""
                return {**datos, "ejecutar": True, "repetir": True,
                        "fecha_inicial": registro.get("fecha_inicial") or datos["fecha_inicial"],
                        "fecha_final": registro.get("fecha_final") or datos["fecha_final"],
                        "motivo": f"El periodo {periodo} quedó {registro.get('estado')}{detalle}; se reintenta con el mismo rango de fechas."}
            return {**datos, "motivo": f"El periodo {periodo} ya se ejecutó (estado {registro.get('estado')}); no se repite. Para relanzarlo usar --relanzar."}
        motivo = "Hoy es el día objetivo." if objetivo == hoy else f"El día objetivo ({fmt(objetivo)}) no se ejecutó; se ejecuta hoy."
        return {**datos, "ejecutar": True, "repetir": False, "motivo": motivo}
    return {**base, "motivo": "Hoy no corresponde ningún corte (ni el día 20/siguiente hábil ni el primer día hábil del mes)."}


def verificar_relanzar(estado):
    """El periodo más reciente que no terminó COMPLETADA, con el mismo rango de su ejecución original."""
    pendientes = [(r.get("inicio", ""), p, r) for p, r in estado.items() if r.get("estado") != "COMPLETADA"]
    if not pendientes:
        return {"ejecutar": False, "motivo": "No hay periodos fallidos o sin terminar para relanzar."}
    _, periodo, r = max(pendientes)
    return {"ejecutar": True, "repetir": True, "tipo": r.get("tipo"), "periodo": periodo, "fecha_inicial": r.get("fecha_inicial"), "fecha_final": r.get("fecha_final"),
            "motivo": f"Relanzamiento manual del periodo {periodo} (último estado: {r.get('estado')})."}


# ----------------------------------------------------------------- órdenes del orquestador
def validar_fecha(valor):
    datetime.strptime(valor, "%d/%m/%Y")
    if len(valor) != 10:
        raise ValueError(valor)
    return valor


def lanzar(accion, fecha_inicial, fecha_final, periodo=None, repetir=False, orquestador=None, ruta_estado=None, tipo=None):
    if accion not in ACCIONES:
        raise ValueError(f"Acción no permitida: {accion}")
    validar_fecha(fecha_inicial)
    validar_fecha(fecha_final)
    carpeta = Path(orquestador or ORQUESTADOR_PATH) / "ordenes"
    if not carpeta.is_dir():
        raise FileNotFoundError(f"No existe la carpeta de órdenes del orquestador: {carpeta}")
    orden = {"accion": accion, "parametros": {"fecha_inicial": fecha_inicial, "fecha_final": fecha_final}, "creada": ahora(),
             "solicitado_por": "Tarea programada Claude (conciliación activos fijos)", "comentario": periodo or "manual"}
    if repetir:
        orden["repetir"] = True
    nombre = f"{accion}_{ahora_local():%Y%m%d_%H%M%S}.json"
    while (carpeta / nombre).exists():
        time.sleep(1)
        nombre = f"{accion}_{ahora_local():%Y%m%d_%H%M%S}.json"
    temp = carpeta / (nombre + ".tmp")
    with open(temp, "w", encoding="utf-8") as f:
        json.dump(orden, f, ensure_ascii=False)
    os.replace(temp, carpeta / nombre)
    evento = None
    if periodo:
        registro = leer_estado(ruta_estado).get(periodo, {})
        evento = registrar(periodo, "EN_CURSO", f"orden {nombre}", ruta_estado, orden=nombre, tipo=tipo or registro.get("tipo") or periodo.split(":")[0],
                           fecha_inicial=registro.get("fecha_inicial") or fecha_inicial, fecha_final=registro.get("fecha_final") or fecha_final)["evento"]
    pausado = (Path(orquestador or ORQUESTADOR_PATH) / "PAUSADO").exists()
    return {"orden": nombre, "ruta": str(carpeta / nombre), "evento": evento, "contenido": orden, "orquestador_pausado": pausado,
            "nota": "El orquestador la toma en la próxima revisión (máx. ~5 min)." + (" OJO: existe el archivo PAUSADO, no se ejecutará hasta reanudarlo." if pausado else "")}


def ultimo_log(subcarpeta, tipo="execution_errors"):
    archivos = glob.glob(str(LOGS_PATH / subcarpeta / tipo / "*.log"))
    return max(archivos, key=os.path.getmtime) if archivos else None


def clasificar(resultado):
    """EXITOSA, FALLIDA_CAPTCHA (get_factura terminó con exit code 3), FALLIDA, RECHAZADA o INTERRUMPIDA."""
    estado = resultado.get("resultado")
    if estado == "FALLIDA" and any(p.get("exit_code") == CAPTCHA_EXIT_CODE and "Case" in (p.get("nombre") or "") for p in resultado.get("pasos", [])):
        return "FALLIDA_CAPTCHA"
    return estado or "DESCONOCIDO"


def mensaje(clasificacion, resultado):
    """Texto para el chat de la tarea programada."""
    accion = resultado.get("accion") or (resultado.get("contenido") or {}).get("accion")
    pasos = resultado.get("pasos", [])
    detalle = "; ".join(f"{p.get('nombre')}: {p.get('resultado')} (exit code {p.get('exit_code')}, {p.get('duracion')})" + (f" – {p['error']}" if p.get("error") else "") for p in pasos)
    if clasificacion == "EXITOSA":
        return f"La orden {accion} terminó EXITOSA. {detalle}"
    if clasificacion == "FALLIDA_CAPTCHA":
        return ("ATENCIÓN: el CAPTCHA del sistema de casos falló en los 3 intentos (paso 'Activos fijos - Facturas Case', exit code 3). "
                "El flujo se detuvo: no se extrajeron las descripciones ni se envió el correo. "
                "Se debe relanzar con intervención del usuario: estando frente al PC, ejecutar la tarea 'Relanzar conciliación activos fijos' "
                "(Ejecutar ahora) y resolver el CAPTCHA si aparece. Si no, la tarea programada lo reintenta sola en su siguiente "
                "ejecución dentro de la ventana del periodo.")
    if clasificacion == "RECHAZADA":
        return f"La orden {accion} fue RECHAZADA por el orquestador y no se ejecutó: {resultado.get('error')}"
    if clasificacion == "INTERRUMPIDA":
        return f"La orden {accion} quedó INTERRUMPIDA (apagón, reinicio o proceso terminado): {resultado.get('error')} Revisar el log del bot antes de relanzar."
    return f"La orden {accion} terminó {resultado.get('resultado')}: {detalle or resultado.get('error')}"


def buscar_orden(nombre, orquestador=None):
    """(estado, datos): PENDIENTE (sigue en ordenes), EN_CURSO, TERMINADA (con su resultado) o NO_ENCONTRADA."""
    base = Path(orquestador or ORQUESTADOR_PATH) / "ordenes"
    stem = Path(nombre).stem
    resultados = sorted(glob.glob(str(base / "procesadas" / f"*_{stem}.resultado.json")))
    if resultados:
        with open(resultados[-1], encoding="utf-8-sig") as f:
            return "TERMINADA", json.load(f)
    if (base / nombre).exists():
        return "PENDIENTE", None
    if glob.glob(str(base / "en_curso" / f"*_{nombre}")):
        return "EN_CURSO", None
    return "NO_ENCONTRADA", None


def resumen_resultado(nombre, resultado):
    """Clasificación, pasos y mensaje para el chat de un .resultado.json del orquestador."""
    clasificacion = clasificar(resultado)
    fallido = next((p for p in resultado.get("pasos", []) if p.get("resultado") != "OK"), None)
    return {"orden": nombre, "estado": "TERMINADA", "clasificacion": clasificacion, "resultado": resultado.get("resultado"),
            "pasos": [{k: p.get(k) for k in ("nombre", "resultado", "exit_code", "duracion", "error")} for p in resultado.get("pasos", [])],
            "error": resultado.get("error"), "salida_consola": resultado.get("salida_consola"),
            "log_errores_bot": ultimo_log(LOGS_BOTS[fallido["nombre"]]) if fallido and fallido.get("nombre") in LOGS_BOTS else None,
            "mensaje": mensaje(clasificacion, resultado)}


def esperar(nombre, max_minutos=9, intervalo=15, orquestador=None):
    limite = time.monotonic() + max_minutos * 60
    no_encontrada = 0
    while True:
        estado, resultado = buscar_orden(nombre, orquestador)
        no_encontrada = no_encontrada + 1 if estado == "NO_ENCONTRADA" else 0
        if estado == "TERMINADA":
            return resumen_resultado(nombre, resultado)
        if no_encontrada >= 3 or time.monotonic() >= limite:
            base = Path(orquestador or ORQUESTADOR_PATH)
            lock = base / "orquestador.lock"
            return {"orden": nombre, "estado": estado, "orquestador_pausado": (base / "PAUSADO").exists(),
                    "lock": lock.read_text(encoding="utf-8-sig") if lock.exists() else None,
                    "mensaje": "La orden no aparece en ordenes, en_curso ni procesadas." if estado == "NO_ENCONTRADA" else f"La orden sigue {estado}; volver a ejecutar 'esperar'."}
        time.sleep(intervalo)


# ----------------------------------------------------------------- cadena de causaciones
def fecha_local(valor):
    """datetime de Colombia sin zona a partir de un texto ISO (con o sin offset; sin offset ya es hora de Colombia, como
    las que escribe el orquestador); None si no se puede leer."""
    try:
        d = datetime.fromisoformat(valor)
    except (TypeError, ValueError):
        return None
    return d.astimezone(ZONA_COLOMBIA).replace(tzinfo=None) if d.tzinfo else d


def ordenes_cadena(hoy, orquestador=None):
    """Órdenes de la cadena de causaciones del día: [{accion, creada, fin, resultado}] (fin None si sigue pendiente o en
    curso). Lee los resultados de procesadas tomados ese día y las órdenes de ordenes y en_curso."""
    base = Path(orquestador or ORQUESTADOR_PATH) / "ordenes"
    registros = []
    for ruta in glob.glob(str(base / "procesadas" / f"{hoy:%Y_%m_%d}_*.resultado.json")):
        try:
            with open(ruta, encoding="utf-8-sig") as f:
                d = json.load(f)
        except (OSError, ValueError):
            continue
        contenido = d.get("contenido") or {}
        registros.append({"accion": d.get("accion") or contenido.get("accion"), "creada": fecha_local(d.get("creada") or contenido.get("creada") or d.get("inicio")),
                          "fin": fecha_local(d.get("fin")), "resultado": d.get("resultado")})
    for ruta in glob.glob(str(base / "en_curso" / "*.json")) + glob.glob(str(base / "*.json")):
        try:
            with open(ruta, encoding="utf-8-sig") as f:
                d = json.load(f)
            creada = fecha_local(d.get("creada")) or datetime.fromtimestamp(os.path.getmtime(ruta), ZONA_COLOMBIA).replace(tzinfo=None)
        except (OSError, ValueError, AttributeError):
            continue
        registros.append({"accion": d.get("accion"), "creada": creada, "fin": None, "resultado": None})
    return [r for r in registros if r["accion"] in CADENA_CAUSACIONES and r["creada"] is not None]


def estado_cadena(momento, registros):
    """¿Activos fijos puede lanzar sus órdenes en `momento` sin intercalarse con la cadena diaria de causaciones?
    `registros` como los de ordenes_cadena (solo se tiene en cuenta lo que ya existía en `momento`)."""
    hora = momento.strftime("%H:%M")
    del_dia = [r for r in registros if r["creada"].date() == momento.date() and r["creada"] <= momento]
    activas = [r for r in del_dia if r["fin"] is None or r["fin"] > momento]
    terminadas = [r for r in del_dia if r["fin"] is not None and r["fin"] <= momento]
    if hora >= LIMITE_CADENA:
        return {"libre": True, "motivo": f"Son más de las {LIMITE_CADENA}: se lanza aunque la cadena de causaciones siga ({len(activas)} orden(es) activas)."}
    if activas:
        return {"libre": False, "motivo": f"Cadena de causaciones en curso: {', '.join(r['accion'] for r in activas)}."}
    if not terminadas:
        if hora >= SIN_CADENA_HASTA:
            return {"libre": True, "motivo": f"A las {SIN_CADENA_HASTA} no hay órdenes de la cadena de causaciones hoy."}
        return {"libre": False, "motivo": f"Esperando a que la tarea diaria cree la orden de causaciones (hasta las {SIN_CADENA_HASTA})."}
    ultima = max(terminadas, key=lambda r: r["fin"])
    minutos = (momento - ultima["fin"]).total_seconds() / 60
    if ultima["accion"] in CIERRES_CADENA and ultima["resultado"] == "EXITOSA":
        return {"libre": True, "motivo": f"La cadena de causaciones terminó ({ultima['accion']} EXITOSA a las {ultima['fin']:%H:%M})."}
    if minutos >= PAUSA_FIN_CADENA:
        return {"libre": True, "motivo": f"La cadena de causaciones se detuvo: la última orden ({ultima['accion']} {ultima['resultado']}, {ultima['fin']:%H:%M}) no tuvo continuación en {PAUSA_FIN_CADENA} min."}
    return {"libre": False, "motivo": f"Esperando la siguiente orden de la cadena: {ultima['accion']} terminó {ultima['resultado']} a las {ultima['fin']:%H:%M} (hace {minutos:.0f} min)."}


def esperar_cadena(max_minutos=9, intervalo=60, orquestador=None):
    limite = time.monotonic() + max_minutos * 60
    while True:
        momento = ahora_local()
        estado = estado_cadena(momento, ordenes_cadena(momento.date(), orquestador))
        if estado["libre"] or time.monotonic() >= limite:
            return {"hora": momento.strftime("%H:%M"), **estado}
        time.sleep(intervalo)


# ----------------------------------------------------------------- publicar descripciones
def columnas_xlsx(ruta):
    import openpyxl
    wb = openpyxl.load_workbook(ruta, read_only=True)
    try:
        ws = wb.worksheets[0]
        encabezados = [c.value for c in next(ws.iter_rows(min_row=1, max_row=1))]
        filas = sum(1 for fila in ws.iter_rows(min_row=2, values_only=True) if any(v not in (None, "") for v in fila))
        return encabezados, filas
    finally:
        wb.close()


def publicar(origen, destino=None):
    """Copia el .md y el .xlsx generados por 'extraer_descripciones.py aplicar' sobre los de output, después de verificar
    que tengan la columna 'Descripción Extraída' y la misma cantidad de filas que los originales."""
    origen, destino = Path(origen), Path(destino or OUTPUT_PATH)
    for nombre in ARCHIVOS_SALIDA:
        if not (origen / nombre).is_file():
            raise FileNotFoundError(f"No existe {origen / nombre}")
    enc_nuevo, filas_nuevo = columnas_xlsx(origen / "documentos_procesados.xlsx")
    _, filas_original = columnas_xlsx(destino / "documentos_procesados.xlsx")
    if COL_DESC not in enc_nuevo:
        raise ValueError(f"El .xlsx de {origen} no tiene la columna '{COL_DESC}'")
    if filas_nuevo != filas_original:
        raise ValueError(f"El .xlsx nuevo tiene {filas_nuevo} filas y el de output {filas_original}; no se publica")
    with open(origen / "documentos_procesados.md", encoding="utf-8") as f:
        if COL_DESC not in f.read():
            raise ValueError(f"El .md de {origen} no tiene la columna '{COL_DESC}'")
    for nombre in ARCHIVOS_SALIDA:
        temp = destino / (nombre + ".tmp")
        shutil.copyfile(origen / nombre, temp)
        os.replace(temp, destino / nombre)
    return {"publicado": [str(destino / n) for n in ARCHIVOS_SALIDA], "filas": filas_nuevo}


# ----------------------------------------------------------------- calendario (revisión)
def calendario(anio):
    festivos = festivos_colombia(anio)
    ejecuciones = []
    for mes in range(1, 13):
        for tipo, periodo, objetivo, inicial, final in periodos_del_mes(anio, mes):
            ejecuciones.append({"tipo": tipo, "periodo": periodo, "dia": objetivo.isoformat(), "fecha_inicial": fmt(inicial), "fecha_final": fmt(final or objetivo)})
    return {"anio": anio, "festivos": {d.isoformat(): n for d, n in sorted(festivos.items())}, "ejecuciones": ejecuciones}


def imprimir(datos):
    print(json.dumps(datos, ensure_ascii=False, indent=1))


def main():
    p = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    p.add_argument("--ejecuciones", help="carpeta de eventos de los periodos")
    p.add_argument("--orquestador", help="carpeta del orquestador")
    p.add_argument("--output", help="carpeta output del proyecto")
    s = p.add_subparsers(dest="cmd", required=True)
    pv = s.add_parser("verificar")
    pv.add_argument("--hoy", help="AAAA-MM-DD (solo para pruebas)")
    pv.add_argument("--relanzar", action="store_true")
    pl = s.add_parser("lanzar")
    pl.add_argument("--accion", required=True, choices=ACCIONES)
    pl.add_argument("--periodo")
    pl.add_argument("--tipo")
    pl.add_argument("--fecha-inicial", required=True)
    pl.add_argument("--fecha-final", required=True)
    pl.add_argument("--repetir", action="store_true")
    pe = s.add_parser("esperar")
    pe.add_argument("--orden", required=True)
    pe.add_argument("--max-minutos", type=float, default=9)
    pk = s.add_parser("esperar-cadena")
    pk.add_argument("--max-minutos", type=float, default=9)
    pq = s.add_parser("clasificar")
    pq.add_argument("--resultado", required=True)
    pp = s.add_parser("publicar")
    pp.add_argument("--origen", required=True)
    pr = s.add_parser("registrar")
    pr.add_argument("--periodo", required=True)
    pr.add_argument("--estado", required=True, choices=("EN_CURSO", "COMPLETADA", "FALLIDA", "FALLIDA_CAPTCHA", "RECHAZADA", "INTERRUMPIDA"))
    pr.add_argument("--detalle")
    pc = s.add_parser("calendario")
    pc.add_argument("--anio", type=int, default=ahora_local().year)
    a = p.parse_args()
    if a.cmd == "verificar":
        estado = leer_estado(a.ejecuciones)
        imprimir(verificar_relanzar(estado) if a.relanzar else verificar(date.fromisoformat(a.hoy) if a.hoy else ahora_local().date(), estado))
    elif a.cmd == "lanzar":
        imprimir(lanzar(a.accion, a.fecha_inicial, a.fecha_final, a.periodo, a.repetir, orquestador=a.orquestador, ruta_estado=a.ejecuciones, tipo=a.tipo))
    elif a.cmd == "esperar":
        imprimir(esperar(a.orden, a.max_minutos, orquestador=a.orquestador))
    elif a.cmd == "esperar-cadena":
        imprimir(esperar_cadena(a.max_minutos, orquestador=a.orquestador))
    elif a.cmd == "clasificar":
        with open(a.resultado, encoding="utf-8-sig") as f:
            imprimir(resumen_resultado(Path(a.resultado).name, json.load(f)))
    elif a.cmd == "publicar":
        imprimir(publicar(a.origen, a.output))
    elif a.cmd == "registrar":
        imprimir(registrar(a.periodo, a.estado, a.detalle, a.ejecuciones))
    elif a.cmd == "calendario":
        imprimir(calendario(a.anio))


if __name__ == "__main__":
    main()
