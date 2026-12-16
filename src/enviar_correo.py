# ---IMPORTACIONES-----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------

import os
import sys
import logging
import getpass
from datetime import datetime
from pathlib import Path

# ---CONFIGURACIONES---------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------

if sys.stdout is not None:
    sys.stdout.reconfigure(encoding='utf-8')
SEND_MAIL = True
FECHA_INICIAL = None  # dd/mm/aaaa: periodo de la conciliación (solo para el asunto y el cuerpo del correo)
FECHA_FINAL = None    # dd/mm/aaaa

MAIL_TO = 'user@example.com'
MAIL_CC = 'manager@example.com'
# MAIL_TO = 'manager@example.com'
# MAIL_CC = 'manager@example.com'

OUTLOOK_TIMEOUT = 60
COLUMNA_DESCRIPCION = "Descripción Extraída"

# ---RUTAS-------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------

LOGS_FOLDER_PATH = str(Path(__file__).resolve().parent.parent / "logs")
LOGS_SUBFOLDER = "correo"
OUTPUT_PATH = str(Path(__file__).resolve().parent.parent / "output")
# Archivo final: lo genera main.py, get_factura.py le agrega el texto del sistema de casos y la skill de extracción la descripción
ARCHIVO_ADJUNTO = os.path.join(OUTPUT_PATH, "documentos_procesados.xlsx")

BOTS_LOCK_PATH = Path(os.getenv("BOTS_LOCK_PATH", r"C:\path\to\orchestrator\orquestador.lock"))

# ---CLASES/FUNCIONES--------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------

class InfoFilter(logging.Filter):
    def filter(self, record):
        return record.levelno < logging.ERROR

class UserFilter(logging.Filter):
    def __init__(self):
        super().__init__()
        try:
            self.username = getpass.getuser()
        except Exception:
            self.username = os.environ.get("USERNAME", "system")
    def filter(self, record):
        record.username = self.username
        return True

def clean_old_logs(logs_path, days=30):
    now = datetime.now()
    for subfolder in ("execution_info", "execution_errors"):
        folder = os.path.join(logs_path, subfolder)
        if not os.path.isdir(folder):
            continue
        for filename in os.listdir(folder):
            filepath = os.path.join(folder, filename)
            if not os.path.isfile(filepath):
                continue
            try:
                modified_time = datetime.fromtimestamp(os.path.getmtime(filepath))
                age_days = (now - modified_time).days
                if age_days > days:
                    os.remove(filepath)
            except OSError:
                continue

def setup_logging(logs_path, name="app"):
    logging.raiseExceptions = False
    LOG_DIR_INFO = os.path.join(logs_path, "execution_info")
    LOG_DIR_ERROR = os.path.join(logs_path, "execution_errors")
    os.makedirs(LOG_DIR_INFO, exist_ok=True)
    os.makedirs(LOG_DIR_ERROR, exist_ok=True)
    clean_old_logs(logs_path, days=30)
    timestamp = datetime.now().strftime("%d_%m_%Y_%H_%M_%S")
    logger = logging.getLogger(name)
    logger.propagate = False
    logger.setLevel(logging.INFO)
    if logger.hasHandlers():
        logger.handlers.clear()
    formatter = logging.Formatter(
        "%(asctime)s | %(levelname)-8s | USER = %(username)s | SYS = %(name)s | MOD = %(module)s | FUNC = %(funcName)s | LN = %(lineno)d | MSG = %(message)s",
        datefmt="%Y-%m-%d %H:%M:%S"
    )
    user_filter = UserFilter()
    info_handler = logging.FileHandler(
        os.path.join(LOG_DIR_INFO, f"log_info_{timestamp}.log"),
        encoding="utf-8"
    )
    info_handler.setLevel(logging.INFO)
    info_handler.setFormatter(formatter)
    info_handler.addFilter(InfoFilter())
    info_handler.addFilter(user_filter)
    # delay=True: el archivo de errores solo se crea si de verdad ocurre un error
    error_handler = logging.FileHandler(
        os.path.join(LOG_DIR_ERROR, f"log_errores_{timestamp}.log"),
        encoding="utf-8",
        delay=True
    )
    error_handler.setLevel(logging.ERROR)
    error_handler.setFormatter(formatter)
    error_handler.addFilter(user_filter)
    console_handler = logging.StreamHandler(sys.stdout)
    console_handler.setLevel(logging.INFO)
    console_handler.setFormatter(formatter)
    console_handler.addFilter(user_filter)
    logger.addHandler(info_handler)
    logger.addHandler(error_handler)
    logger.addHandler(console_handler)
    return logger

def process_alive(pid, started_at=None):
    '''
    True si el proceso `pid` de este PC sigue vivo (y no es otro proceso que reutilizó el mismo PID después de
    `started_at`). Ante cualquier duda retorna True, para no liberar un lock que sí está en uso.
    '''
    import ctypes
    from ctypes import wintypes
    try:
        kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
        handle = kernel32.OpenProcess(0x1000, False, int(pid))
        if not handle:
            return ctypes.get_last_error() != 87
        try:
            exit_code = wintypes.DWORD()
            if kernel32.GetExitCodeProcess(handle, ctypes.byref(exit_code)) and exit_code.value != 259:
                return False
            times = [wintypes.FILETIME() for _ in range(4)]
            if started_at and kernel32.GetProcessTimes(handle, *[ctypes.byref(t) for t in times]):
                created = ((times[0].dwHighDateTime << 32) + times[0].dwLowDateTime) / 1e7 - 11644473600
                if created > float(started_at) + 5:
                    return False
            return True
        finally:
            kernel32.CloseHandle(handle)
    except Exception:
        return True

def acquire_bots_lock():
    '''
    Evita que este bot corra al mismo tiempo que una orden del orquestador u otro bot ejecutado a mano (comparten Chrome,
    SAP y Outlook): toma el mismo lock del orquestador. Si lo lanzó el orquestador (variable ORQUESTADOR_EN_EJECUCION)
    no hace nada, porque el orquestador ya tiene el lock. Un lock de este equipo creado antes del último arranque de
    Windows o cuyo proceso ya no existe se aparta y se descarta. Retorna False si otra ejecución tiene el lock; si no se
    puede acceder a la carpeta del orquestador deja una advertencia y continúa.
    '''
    import json
    import time
    import ctypes
    import getpass
    import platform
    from datetime import datetime
    if os.environ.get("ORQUESTADOR_EN_EJECUCION"):
        return True
    info = {"equipo": platform.node(), "usuario": getpass.getuser(), "pid": os.getpid(), "inicio": datetime.now().isoformat(timespec="seconds"), "inicio_ts": time.time(), "origen": f"manual: {logger.name}"}
    try:
        for _ in range(2):
            try:
                fd = os.open(BOTS_LOCK_PATH, os.O_CREAT | os.O_EXCL | os.O_WRONLY)
                with os.fdopen(fd, "w", encoding="utf-8") as file:
                    json.dump(info, file)
                return True
            except FileExistsError:
                try:
                    text = BOTS_LOCK_PATH.read_text(encoding="utf-8-sig")
                except FileNotFoundError:
                    continue
                try:
                    holder = json.loads(text)
                except json.JSONDecodeError:
                    holder = {}
                stale = False
                if holder.get("equipo") == platform.node():
                    try:
                        ctypes.windll.kernel32.GetTickCount64.restype = ctypes.c_ulonglong
                        boot_time = time.time() - ctypes.windll.kernel32.GetTickCount64() / 1000
                    except Exception:
                        boot_time = None
                    started_at = holder.get("inicio_ts")
                    if boot_time and (not isinstance(started_at, (int, float)) or started_at < boot_time):
                        stale = True
                    elif holder.get("pid"):
                        stale = not process_alive(holder["pid"], started_at)
                if not stale:
                    logger.error(f"Hay otra ejecución en curso (orquestador u otro bot): {holder or 'sin datos'}. No se ejecuta este bot para no chocar en Chrome, SAP u Outlook. Si no hay nada corriendo, borra el archivo {BOTS_LOCK_PATH}.")
                    return False
                aside_path = BOTS_LOCK_PATH.with_name(f"orquestador.lock.abandonado_{os.getpid()}")
                try:
                    os.replace(BOTS_LOCK_PATH, aside_path)
                except FileNotFoundError:
                    continue
                if aside_path.read_text(encoding="utf-8-sig") != text:
                    try:
                        os.rename(aside_path, BOTS_LOCK_PATH)
                    except OSError:
                        pass
                    logger.error("Otra ejecución tomó el lock en este momento; no se ejecuta este bot.")
                    return False
                logger.warning(f"Lock de bots abandonado descartado: {text}")
                aside_path.unlink(missing_ok=True)
    except OSError as e:
        logger.warning(f"No fue posible verificar el lock de bots en {BOTS_LOCK_PATH} ({e}); se continúa sin él.")
        return True
    return False

def release_bots_lock():
    '''
    Libera el lock de bots solo si lo tomó este proceso (ejecución manual).
    '''
    import json
    if os.environ.get("ORQUESTADOR_EN_EJECUCION"):
        return
    try:
        if json.loads(BOTS_LOCK_PATH.read_text(encoding="utf-8-sig")).get("pid") == os.getpid():
            BOTS_LOCK_PATH.unlink(missing_ok=True)
    except Exception:
        pass

def start_execution():
    try:
        start_date = datetime.now()
        logger.info(f"Inicio de la ejecución: {start_date.strftime('%d/%m/%Y %I:%M %p')}")
        logger.info(f"Configuración: SEND_MAIL={SEND_MAIL}, FECHA_INICIAL={FECHA_INICIAL}, FECHA_FINAL={FECHA_FINAL} | orquestador: {'sí' if os.environ.get('ORQUESTADOR_EN_EJECUCION') else 'no'}")
        return start_date
    except Exception as e:
        logger.error(f"Ocurrió un error al registrar la hora de inicio de la ejecución del script:\n\n {str(e)} \n\n", exc_info=True)

def end_execution(start, exit_code=None):
    try:
        end = datetime.now()
        duration = end - start
        h, r = divmod(duration.total_seconds(), 3600)
        m, s = divmod(r, 60)
        end_date_hour = end.strftime("%d/%m/%Y %I:%M %p")
        duration_str = f"{int(h):02}:{int(m):02}:{int(s):02}"
        logger.info(f"Fin de ejecución: {end_date_hour}")
        logger.info(f"Duración total: {duration_str}")
        if exit_code == 0:
            logger.info(f"RESULTADO: EXITOSA | exit code {exit_code}")
        elif exit_code is not None:
            logger.error(f"RESULTADO: FALLIDA | exit code {exit_code}")
    except Exception as e:
        logger.error(msg=f"Ocurrió un error al registrar la hora de finalización de la ejecución del script:\n\n {str(e)} \n\n", exc_info=True)

def kill_process(process):
    """Termina los procesos cuyo nombre sea EXACTAMENTE `process`."""
    import psutil
    found = False
    target = process.lower()
    for proc in psutil.process_iter(['pid', 'name']):
        try:
            name = proc.info.get('name') or ''
            if name.lower() == target:
                logger.info(f"Cerrando proceso: {name} (PID: {proc.pid})")
                proc.terminate()
                try:
                    proc.wait(timeout=3)
                except psutil.TimeoutExpired:
                    proc.kill()
                found = True
        except (psutil.NoSuchProcess, psutil.AccessDenied, psutil.ZombieProcess):
            continue
    return found

def verify_process_running(process_name):
    import psutil
    for process in psutil.process_iter(['name']):
        if process.info['name'] and process.info['name'].lower() == process_name.lower():
            return True
    return False

def get_window_by_title(window_title, exact_match=False, print_available_windows=True):
    import win32gui, win32con
    found_windows = []
    total_windows = []
    def enum_windows(window, _):
        title = win32gui.GetWindowText(window)
        total_windows.append((window, title))
        if exact_match:
            if title == window_title:
                found_windows.append((window, title))
        else:
            if window_title.lower() in title.lower():
                found_windows.append((window, title))
    win32gui.EnumWindows(enum_windows, None)
    if found_windows:
        print("Found windows:")
        for _, title in found_windows:
            print(f"{title}")
        window_handler = found_windows[0][0]
        title_text = found_windows[0][1]
        try:
            win32gui.ShowWindow(window_handler, win32con.SW_RESTORE)
            win32gui.MoveWindow(window_handler, 0, 0, 500, 500, True)
            win32gui.ShowWindow(window_handler, win32con.SW_MAXIMIZE)
        except Exception as e:
            logger.warning(f"No se pudo maximizar la ventana '{title_text}': {e}")
        return window_handler, title_text
    print(f"No window found with title: {window_title}")
    if print_available_windows:
        try:
            print("\nAvailable windows:")
            for _, title in total_windows:
                print(f"- {title}")
        except UnicodeEncodeError:
            print("Some window titles contain special characters")
    return None

def wait_for_window(window_title, timeout, exact_match=False):
    import time
    deadline = time.monotonic() + timeout
    while True:
        found = get_window_by_title(window_title, exact_match=exact_match, print_available_windows=False)
        if found:
            return found
        if time.monotonic() >= deadline:
            return None
        print("la ventana aún no ha sido encontrada, reintentando...")
        time.sleep(1)

def open_app(exe_paths, subprocess_exe, window_title=None, maximize=True, timeout=10):
    import time
    import subprocess
    for exe_path in exe_paths:
        if not os.path.isfile(exe_path):
            continue
        try:
            print(f"Intentando abrir la aplicación desde: {exe_path}")
            subprocess.Popen([exe_path])
            start_time = time.time()
            while not verify_process_running(subprocess_exe):
                if time.time() - start_time >= timeout:
                    raise TimeoutError(f"La aplicación no inició en {timeout} segundos.")
                print("Waiting for the app to open...")
                time.sleep(0.5)
            logger.info(f"Aplicación iniciada correctamente: {exe_path}")
            if maximize and window_title:
                wait_for_window(window_title, timeout=timeout)
            return True
        except Exception as e:
            logger.warning(f"No se pudo iniciar la aplicación desde: {exe_path}: {e}")
    logger.error("No fue posible iniciar la aplicación con ninguna de las rutas.")
    return False

def get_outlook():
    import time
    import win32com.client
    OUTLOOK_PATHS = [
        r"C:\Program Files\Microsoft Office\root\Office16\OUTLOOK.EXE",
        r"C:\Program Files (x86)\Microsoft Office\root\Office16\OUTLOOK.EXE"
    ]
    if verify_process_running("OUTLOOK.EXE"):
        try:
            outlook = win32com.client.Dispatch("Outlook.Application")
            outlook.GetNamespace("MAPI")
            logger.info("Outlook ya estaba abierto y responde; se usa esa instancia (no se reinicia).")
            return outlook
        except Exception as e:
            logger.warning(f"Outlook está abierto pero no responde por COM ({e}); se reinicia.")
    kill_process("OUTLOOK.EXE")
    open_app(OUTLOOK_PATHS, "OUTLOOK.EXE", "Bandeja de entrada", timeout=30)
    deadline = time.monotonic() + OUTLOOK_TIMEOUT
    while True:
        try:
            outlook = win32com.client.Dispatch("Outlook.Application")
            namespace = outlook.GetNamespace("MAPI")
            namespace.GetDefaultFolder(6)
            if outlook.ActiveExplorer() is None:
                raise RuntimeError("La ventana principal de Outlook aún no está cargada.")
            logger.info("Outlook completamente desplegado y disponible por COM.")
            return outlook
        except Exception as e:
            if time.monotonic() >= deadline:
                raise TimeoutError(f"Outlook no quedó completamente desplegado en {OUTLOOK_TIMEOUT}s.") from e
            time.sleep(2)

def validate_attachment(file_path):
    '''
    Verifica que el archivo a enviar exista y ya tenga la columna de la skill de extracción de descripciones: así nunca
    se envía un archivo al que le falte el último paso del flujo. Retorna True si se puede enviar.
    '''
    from openpyxl import load_workbook
    wb = None
    try:
        if not os.path.isfile(file_path):
            logger.error(f"No existe el archivo a enviar: {file_path}")
            return False
        wb = load_workbook(file_path, read_only=True)
        ws = wb.worksheets[0]
        encabezados = [cell.value for cell in next(ws.iter_rows(min_row=1, max_row=1))]
        if COLUMNA_DESCRIPCION not in encabezados:
            logger.error(f"El archivo {os.path.basename(file_path)} no tiene la columna '{COLUMNA_DESCRIPCION}' (falta ejecutar la skill de extracción de descripciones); no se envía el correo.")
            return False
        modificado = datetime.fromtimestamp(os.path.getmtime(file_path)).strftime('%d/%m/%Y %I:%M %p')
        logger.info(f"Archivo a enviar: {file_path} | {ws.max_row - 1} fila(s) | modificado {modificado}")
        return True
    except Exception as e:
        logger.error(f"Ocurrió un error al validar el archivo a enviar:\n\n {str(e)} \n\n", exc_info=True)
        return False
    finally:
        if wb is not None:
            wb.close()

def send_mail(file_path):
    try:
        logger.info("Enviando correo...")
        if not os.path.isfile(file_path):
            raise FileNotFoundError(f"No existe el adjunto: {file_path}")
        periodo = f" ({FECHA_INICIAL} - {FECHA_FINAL})" if FECHA_INICIAL and FECHA_FINAL else ""
        periodo_texto = f" para el periodo del {FECHA_INICIAL} al {FECHA_FINAL}" if FECHA_INICIAL and FECHA_FINAL else ""
        outlook = get_outlook()
        mail = outlook.CreateItem(0)
        mail.Attachments.Add(str(file_path))
        mail.Subject = f"CONCILIACIÓN FACTURAS ACTIVOS FIJOS{periodo} – BOT ACTIVOS FIJOS"
        mail.HTMLBody = f"""
            <html>
                <body style="font-family: Calibri; font-size: 12pt;">
                    <p> Buen día, </p>
                    <p> Adjunto encontrarán el reporte de conciliación de facturas de activos fijos generado automáticamente por el Bot de Activos Fijos{periodo_texto}. </p>
                    <p> El archivo contiene el detalle de los documentos consultados en SAP y en el sistema de casos, con la descripción extraída de cada factura, para su validación. </p>
                    <p> Por favor revisar la información y, en caso de requerir ajustes o correcciones, informar a la mayor brevedad posible para su gestión. </p>
                    <p> Este correo fue generado y enviado de manera automática por el Bot de Activos Fijos. </p>
                    <p> Quedo atento ante cualquier inquietud. </p>
                    <p> <strong>Analyst</strong><br> Analytics team </p>
                </body>
            </html>
        """
        mail.To = MAIL_TO
        mail.CC = MAIL_CC
        mail.Send()
        logger.info(f"Correo enviado | Para: {MAIL_TO} | CC: {MAIL_CC} | Adjunto: {os.path.basename(file_path)}")
        return True
    except Exception as e:
        logger.error(f"Ocurrió un error al enviar el correo:\n\n {str(e)} \n\n", exc_info=True)
        return False

def apply_arguments():
    '''
    Permite sobrescribir las configuraciones desde la línea de comandos, como lo hace el orquestador de bots
    (p. ej. --send-mail --fecha-inicial 01/11/2026 --fecha-final 20/11/2026).
    Sin argumentos se usan los valores definidos en CONFIGURACIONES.
    '''
    import argparse
    parser = argparse.ArgumentParser()
    for name in ("SEND_MAIL",):
        parser.add_argument(f"--{name.lower().replace('_', '-')}", dest=name, action=argparse.BooleanOptionalAction, default=globals()[name])
    parser.add_argument("--fecha-inicial", dest="FECHA_INICIAL", default=FECHA_INICIAL, help="dd/mm/aaaa")
    parser.add_argument("--fecha-final", dest="FECHA_FINAL", default=FECHA_FINAL, help="dd/mm/aaaa")
    globals().update(vars(parser.parse_args()))

# ---LOGGER------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------

try:
    logger = setup_logging(os.path.join(LOGS_FOLDER_PATH, LOGS_SUBFOLDER), name="Conciliación facturas activos fijos - Correo")
except Exception as e:
    print(f"Ocurrió un error al inicializar el logger: {e}")
    logging.basicConfig(level=logging.INFO)
    logger = logging.getLogger("fallback")
    logger.warning(f"Usando logger de respaldo (consola únicamente): {e}")

# ---FLUJO PRINCIPAL---------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------

def main():
    exit_code = 0
    apply_arguments()
    start = None
    try:
        start = start_execution()
        if not acquire_bots_lock():
            exit_code = 1
            return exit_code

        if not validate_attachment(ARCHIVO_ADJUNTO):
            exit_code = 1
            return exit_code

        if SEND_MAIL:
            if not send_mail(ARCHIVO_ADJUNTO):
                exit_code = 1
        else:
            logger.info("Envío de correo omitido (SEND_MAIL=False).")

    except KeyboardInterrupt:
        logger.critical("Ejecución interrumpida manualmente (Ctrl+C).")
        exit_code = 1
    except Exception as e:
        logger.error(f"Ocurrió un error en el flujo principal:\n\n {str(e)} \n\n", exc_info=True)
        exit_code = 1
    finally:
        release_bots_lock()
        if start is not None:
            end_execution(start, exit_code)
    return exit_code

if __name__ == "__main__":
    sys.exit(main())
