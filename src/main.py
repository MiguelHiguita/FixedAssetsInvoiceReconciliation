import os
import sys
import json
import logging
import getpass
from datetime import datetime
from pathlib import Path
from tkinter import simpledialog

# ---CONFIGURACIONES---------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------

if sys.stdout is not None:
    sys.stdout.reconfigure(encoding='utf-8')

ENTER_DATE = True
DOWNLOAD_REPORT = True
PROCESS_FILE = True
FORMAT_TABLE = True
FECHA_INICIAL = None  # dd/mm/aaaa, solo con ENTER_DATE = False (sin fecha: primer día del mes actual)
FECHA_FINAL = None    # dd/mm/aaaa, solo con ENTER_DATE = False (sin fecha: hoy)
RESUME = False

# ---RUTAS-------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------

CREDENTIALS_FILE_PATH = str(Path(__file__).resolve().parent.parent / "config.json")
LOGS_FOLDER_PATH = str(Path(__file__).resolve().parent.parent / "logs")
LOGS_SUBFOLDER = "extraccion_sap"
INPUT_PATH = str(Path(__file__).resolve().parent.parent / "input")
OUTPUT_PATH = str(Path(__file__).resolve().parent.parent / "output")
OUTPUT_FILE_PATH = os.path.join(OUTPUT_PATH, "documentos_procesados.xlsx")
RESUME_FLAG_PATH = os.path.normpath(os.path.join(OUTPUT_PATH, "..", "REANUDAR"))

BOTS_LOCK_PATH = Path(os.getenv("BOTS_LOCK_PATH", r"C:\path\to\orchestrator\orquestador.lock"))

# El informe de SAP trae el encabezado en la fila 1 y una fila de totales en la fila 2 (se omite con skiprows=[1]),
# así que el registro con índice 0 del DataFrame corresponde a la fila 3 del Excel.
REPORT_FIRST_DATA_ROW = 3
SAP_START_TIMEOUT = 120
REPORT_WINDOW_TIMEOUT = 120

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

class Interface(simpledialog.Dialog):
    def __init__(self, parent):
        simpledialog.Dialog.__init__(self, parent, "Seleccione un rango de fechas")

    def body(self, master):
        from tkinter import ttk
        from tkcalendar import DateEntry
        style = ttk.Style()
        style.configure("TLabel", font=("Segoe UI", 11))
        style.configure("TCheckbutton", font=("Segoe UI", 11))
        style.configure("TButton", font=("Segoe UI", 11, "bold"))
        style.configure("TLabelframe.Label", font=("Segoe UI", 12, "bold"))
        master.configure(padx=15, pady=15, bg="#b1c2ff")
        dates_frame = ttk.LabelFrame(master, text='Rango de fechas', padding=(10, 5))
        dates_frame.grid(row=0, column=0, columnspan=2, padx=10, pady=10, sticky='nsew')
        ttk.Label(dates_frame, text='Fecha inicial:').grid(row=0, column=0, padx=5, pady=5, sticky='w')
        self.start_date_input = DateEntry(dates_frame, date_pattern='dd/mm/yyyy')
        self.start_date_input.grid(row=0, column=1, padx=10, pady=5, sticky="w")
        ttk.Label(dates_frame, text='Fecha final:').grid(row=1, column=0, padx=5, pady=5, sticky='w')
        self.end_date_input = DateEntry(dates_frame, date_pattern='dd/mm/yyyy')
        self.end_date_input.grid(row=1, column=1, padx=10, pady=5, sticky="w")

    def apply(self):
        self.start_date = self.start_date_input.get_date().strftime("%d/%m/%Y")
        self.end_date = self.end_date_input.get_date().strftime("%d/%m/%Y")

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
    # delay=True: el archivo de errores solo se crea si de verdad ocurre un error (antes quedaba un .log vacío por ejecución)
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
        logger.info(f"Configuración: ENTER_DATE={ENTER_DATE}, DOWNLOAD_REPORT={DOWNLOAD_REPORT}, PROCESS_FILE={PROCESS_FILE}, FORMAT_TABLE={FORMAT_TABLE}, FECHA_INICIAL={FECHA_INICIAL}, FECHA_FINAL={FECHA_FINAL} | orquestador: {'sí' if os.environ.get('ORQUESTADOR_EN_EJECUCION') else 'no'}")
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

def report_row(idx):
    """Número de fila del Excel del informe de SAP que corresponde al índice del DataFrame (para los logs)."""
    return idx + REPORT_FIRST_DATA_ROW

def show_calendar():
    import tkinter as tk
    root = None
    try:
        logger.info("Generando interfaz gráfica...")
        root = tk.Tk()
        root.withdraw()
        data = Interface(root)
        if not hasattr(data, "start_date"):
            logger.warning("El usuario cerró la ventana de fechas sin aceptar; no se continúa con el proceso.")
            return None
        start_date = datetime.strptime(data.start_date, "%d/%m/%Y")
        end_date = datetime.strptime(data.end_date, "%d/%m/%Y")
        if start_date > end_date:
            logger.error(f"La fecha inicial ({data.start_date}) es posterior a la fecha final ({data.end_date}).")
            return None
        logger.info(f"Rango de fechas seleccionado: {data.start_date} - {data.end_date}")
        return start_date, end_date
    except Exception as e:
        logger.error(f"Ocurrió un error al generar la interfaz:\n\n {str(e)} \n\n", exc_info=True)
    finally:
        if root is not None:
            try:
                root.destroy()
            except Exception:
                pass

def dates_from_arguments():
    '''
    Rango de fechas sin calendario (ENTER_DATE = False), para ejecuciones desatendidas como las del orquestador: usa
    FECHA_INICIAL y FECHA_FINAL (dd/mm/aaaa); la que falte se completa con el primer día del mes actual o con hoy.
    Retorna (fecha_inicial, fecha_final), o None si las fechas no son válidas.
    '''
    try:
        start_date = datetime.strptime(FECHA_INICIAL, "%d/%m/%Y") if FECHA_INICIAL else datetime.now().replace(day=1)
        end_date = datetime.strptime(FECHA_FINAL, "%d/%m/%Y") if FECHA_FINAL else datetime.now()
    except ValueError:
        logger.error(f"Fechas inválidas: FECHA_INICIAL={FECHA_INICIAL}, FECHA_FINAL={FECHA_FINAL} (formato dd/mm/aaaa).")
        return None
    if start_date > end_date:
        logger.error(f"La fecha inicial ({start_date.strftime('%d/%m/%Y')}) es posterior a la fecha final ({end_date.strftime('%d/%m/%Y')}).")
        return None
    logger.info(f"Rango de fechas (sin calendario): {start_date.strftime('%d/%m/%Y')} - {end_date.strftime('%d/%m/%Y')}")
    return start_date, end_date

def clean_folder(folder_path):
    try:
        files = [file for file in os.listdir(folder_path) if os.path.isfile(os.path.join(folder_path, file))]
        if files:
            logger.info(f"Limpiando la carpeta {os.path.basename(folder_path)} ({len(files)} archivo(s))...")
            for file in files:
                os.remove(os.path.join(folder_path, file))
        else:
            logger.info(f"La carpeta {os.path.basename(folder_path)} ya está vacía.")
    except Exception as e:
        logger.error(f"Ocurrió un error al limpiar la carpeta:\n\n {str(e)} \n\n", exc_info=True)

def get_input_file():
    """Retorna el informe más reciente de la carpeta input (ignora los archivos temporales '~$' que crea Excel al abrirlo)."""
    files = [
        os.path.join(INPUT_PATH, file) for file in os.listdir(INPUT_PATH)
        if file.lower().endswith(".xlsx") and not file.startswith("~$") and os.path.isfile(os.path.join(INPUT_PATH, file))
    ]
    if not files:
        raise FileNotFoundError(f"No se encontró ningún informe .xlsx en la carpeta {INPUT_PATH}")
    return max(files, key=os.path.getmtime)

def stablish_sap_connection():
    import os, time, win32com.client
    try:
        logger.info(f"Iniciando conexión con SAP...")
        SAP_LOGON_PATH = r"C:\Program Files\SAP\FrontEnd\SAPGUI\saplogon.exe"
        CONNECTION_NAMES = [
            "S4H-PRD",
            "S4P-PRD",
            "Sap – Productivo",
            "PRODUCTIVO",
            "Grupo de balanceo servidores APP",
            "Grupo de balanceo servidores App",
        ]
        # CONNECTION_NAMES = [
        #     "SAP CALIDAD"
        # ]
        os.startfile(SAP_LOGON_PATH)
        app = None
        deadline = time.monotonic() + SAP_START_TIMEOUT
        while app is None:
            try:
                sapgui = win32com.client.GetObject("SAPGUI")
                app = sapgui.GetScriptingEngine
            except Exception:
                if time.monotonic() > deadline:
                    raise TimeoutError(f"SAP Logon no respondió en {SAP_START_TIMEOUT} segundos.")
                time.sleep(1)
        connection = None
        for name in CONNECTION_NAMES:
            try:
                connection = app.OpenConnection(name, True)
                if connection is not None:
                    logger.info(f"Conexión establecida correctamente con: {name}.")
                    break
            except Exception as e:
                logger.warning(f"No fue posible conectar con {name}: {e}")
        if connection is None:
            raise ConnectionError(f"No fue posible conectar con ninguna de las conexiones configuradas: {CONNECTION_NAMES}")
        session = connection.Children(0)
        return session
    except Exception as e:
        logger.error(f"Ocurrió un error al intentar establecer la conexión con SAP:\n\n {str(e)} \n\n", exc_info=True)

def sap_status(session):
    '''
    Retorna la ventana activa y la barra de estado de SAP (tipo y mensaje) para dejar en el log el punto exacto donde quedó SAP.
    '''
    try:
        sbar = session.findById("wnd[0]/sbar")
        return f"ventana activa='{session.ActiveWindow.Text}' | barra de estado [{sbar.MessageType or '-'}]: '{sbar.Text}'"
    except Exception as e:
        return f"no fue posible leer el estado de SAP ({e})"

def verify_sap_login(session):
    '''
    Confirma el inicio de sesión en SAP: si SAP responde con error (clave incorrecta, usuario bloqueado...) lanza el error
    con el mensaje de SAP. Si aparece el aviso de inicio de sesión múltiple, continúa con una sesión nueva sin cerrar las
    demás (el usuario lo usan varias personas en otros equipos); cualquier otra ventana emergente la deja en el log.
    '''
    sbar = session.findById("wnd[0]/sbar")
    if sbar.MessageType in ("E", "A"):
        raise PermissionError(f"SAP rechazó el inicio de sesión: [{sbar.MessageType}] {sbar.Text}")
    try:
        popup = session.findById("wnd[1]", False)
        if popup is not None:
            multi_logon = session.findById("wnd[1]/usr/radMULTI_LOGON_OPT2", False)
            if multi_logon is not None:
                logger.info("SAP avisó que el usuario ya tiene otras sesiones abiertas (inicio de sesión múltiple); se continúa con una sesión nueva sin cerrar las demás.")
                multi_logon.Select()
                session.findById("wnd[1]").sendVKey(0)
            else:
                logger.warning(f"SAP mostró una ventana emergente después del inicio de sesión: '{popup.Text}'")
        info = session.Info
        if info.User:
            logger.info(f"Sesión SAP iniciada | usuario {info.User} | sistema {info.SystemName} | mandante {info.Client}")
        else:
            logger.warning(f"No se pudo confirmar el inicio de sesión en SAP | {sap_status(session)}")
    except Exception as e:
        logger.warning(f"No fue posible leer la información de la sesión SAP: {e}")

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
        win32gui.ShowWindow(window_handler, win32con.SW_RESTORE)
        win32gui.MoveWindow(window_handler, 0, 0, 500, 500, True)
        win32gui.ShowWindow(window_handler, win32con.SW_MAXIMIZE)
        return window_handler, title_text
    else:
        print(f"No window found with title: {window_title}")
        try:
            if print_available_windows:
                print(f"\nAvailable windows:")
                for _, title in total_windows:
                    print(f"- {title}")
            raise Exception
        except UnicodeEncodeError:
            print("Some window titles contain special characters")
        return None

def download_fagll_report(start_date, end_date):
    """Descarga el informe de la FAGLL03H en la carpeta input. Retorna la ruta del informe, o None si falló."""
    import time
    import win32gui, win32con
    timestamp = datetime.now().strftime("%d_%m_%Y_%H_%M_%S")
    try:
        logger.info(f"Iniciando descarga del informe de SAP...")
        session = stablish_sap_connection()
        if session is None:
            raise ConnectionError("No hay sesión de SAP disponible.")
        clean_folder(INPUT_PATH)
        session.findById("wnd[0]").Maximize()
        session.findById("wnd[0]/usr/txtRSYST-BNAME").Text = config['BOT']['SAP']['USER']
        session.findById("wnd[0]/usr/pwdRSYST-BCODE").Text = config['BOT']['SAP']['PASSWORD']
        session.findById("wnd[0]").SendVKey(0)
        verify_sap_login(session)
        session.findById("wnd[0]/tbar[0]/okcd").Text = "FAGLL03H"
        session.findById("wnd[0]").SendVKey(0)
        session.findById("wnd[0]/usr/ctxtS_CCODE-LOW").Text = "1000"
        session.findById("wnd[0]/usr/ctxtS_RACCT-LOW").Text = "51800*"
        session.findById("wnd[0]/usr/radP_AI").Select()
        session.findById("wnd[0]/usr/ctxtS_PDATE-LOW").Text = start_date.strftime("%d.%m.%Y")
        session.findById("wnd[0]/usr/ctxtS_PDATE-HIGH").Text = end_date.strftime("%d.%m.%Y")
        # session.findById("wnd[0]/usr/ctxtP_LAYOUT").Text = "/CONSULTA AF"
        # session.findById("wnd[0]/usr/ctxtP_LAYOUT").Text = "/CONCISAP1.1"
        session.findById("wnd[0]/usr/ctxtP_LAYOUT").Text = "/AFAUTOMATI"
        session.findById("wnd[0]/tbar[1]/btn[8]").Press()
        session.findById("wnd[0]/shellcont/shell").contextMenu()
        session.findById("wnd[0]/shellcont/shell").selectContextMenuItem("&XXL")
        session.findById("wnd[1]/usr/ssubSUB_CONFIGURATION:SAPLSALV_GUI_CUL_EXPORT_AS:0512/txtGS_EXPORT-FILE_NAME").Text = f"Informe cuentas {timestamp}"
        session.findById("wnd[1]/tbar[0]/btn[20]").Press()
        session.findById("wnd[1]/usr/ctxtDY_PATH").Text = INPUT_PATH
        session.findById("wnd[1]/tbar[0]/btn[11]").Press()
        final_path = os.path.join(INPUT_PATH, f"Informe cuentas {timestamp}.xlsx")
        window_name, _ = os.path.splitext(final_path)
        handler = None
        deadline = time.monotonic() + REPORT_WINDOW_TIMEOUT
        while handler is None and time.monotonic() < deadline:
            try:
                handler, _ = get_window_by_title(os.path.basename(window_name), exact_match=False, print_available_windows=False)
            except Exception:
                print("la ventana aún no ha sido encontrada, reintentando...")
                time.sleep(1)
        if handler is None:
            logger.warning(f"No se encontró la ventana de Excel del informe en {REPORT_WINDOW_TIMEOUT} segundos; se continúa sin cerrarla.")
        else:
            try:
                win32gui.PostMessage(handler, win32con.WM_CLOSE, 0, 0)
                logger.info("Informe cerrado exitosamente.")
            except Exception as e:
                logger.error(f"Ocurrió un error al cerrar el informe descargado:\n\n {str(e)} \n\n", exc_info=True)
        session.findById("wnd[0]/tbar[0]/okcd").Text = "/nex"
        session.findById("wnd[0]").SendVKey(0)
        if not os.path.isfile(final_path):
            raise FileNotFoundError(f"SAP no generó el informe esperado: {final_path}")
        logger.info(f"Informe descargado: {final_path}")
        return final_path
    except Exception as e:
        logger.error(f"Ocurrió un error al descargar el informe de SAP:\n\n {str(e)} \n\n", exc_info=True)
        return None

def click_grid_cell(grid, row, column):
    grid.SetCurrentCell(row, column)
    grid.ClickCurrentCell()

def double_click_grid_cell(grid, row, column):
    grid.SetCurrentCell(row, column)
    grid.DoubleClickCurrentCell()

def find_all_rows(grid, searched_col, searched_value, target_value_col=None):
    found_rows = []
    values = []
    for row in range(grid.RowCount):
        if grid.GetCellValue(row, searched_col) == searched_value:
            found_rows.append(row)
            if target_value_col:
                values.append(grid.GetCellValue(row, target_value_col))
    return found_rows, values

def get_column_pairs(grid, key_col, value_col):
    pairs = {}
    for row in range(grid.RowCount):
        key = grid.GetCellValue(row, key_col).strip()
        if not key or key == "**":
            continue
        pairs.setdefault(key, []).append(grid.GetCellValue(row, value_col).strip())
    return pairs

def close_sap_popups(session):
    """Cierra las ventanas emergentes (wnd[1], wnd[2]...) que hayan quedado abiertas después de un error."""
    for level in (3, 2, 1):
        try:
            popup = session.findById(f"wnd[{level}]", False)
            if popup is not None:
                popup.Close()
        except Exception:
            pass

def save_row(df, idx, updates: dict):
    import time
    import pandas as pd
    from openpyxl import Workbook, load_workbook
    try:
        row = df.loc[idx].copy()
        for column, value in updates.items():
            row[column] = value
        values = [None if pd.isna(v) else v for v in row]
        # Se guarda en un temporal y luego se reemplaza: si el proceso se detiene a mitad del guardado, el archivo
        # anterior queda intacto en vez de corrupto
        temp_path = OUTPUT_FILE_PATH + ".tmp"
        for attempt in range(1, 6):
            try:
                if os.path.exists(OUTPUT_FILE_PATH):
                    wb = load_workbook(OUTPUT_FILE_PATH)
                    ws = wb.active
                    ws.append(values)
                else:
                    wb = Workbook()
                    ws = wb.active
                    ws.append(list(df.columns))
                    ws.append(values)
                wb.save(temp_path)
                os.replace(temp_path, OUTPUT_FILE_PATH)
                break
            except PermissionError:
                if attempt == 5:
                    raise
                logger.warning(f"No se pudo guardar {os.path.basename(OUTPUT_FILE_PATH)} (¿está abierto en Excel?); reintento {attempt}/5 en 3 segundos...")
                time.sleep(3)
        logger.info(f"Fila {report_row(idx)} del informe guardada -> {updates}")
    except Exception as e:
        logger.error(f"Ocurrió un error al guardar la fila {report_row(idx)} del informe:\n\n {str(e)} \n\n", exc_info=True)

def normalize_values(value):
    value = value.strip()
    negative = value.endswith('-')
    clean_value = value.replace(',', '').replace('-', '')
    number = int(clean_value) if negative == False else -int(clean_value)
    return number

def indicador_code(indicador, row):
    """Deja solo el código de dos caracteres (VS (IVA ACTIVOS FIJOS MAYOR VALOR 19%) -> VS); si SAP no trae
    indicador, conserva el que venía del informe en 'Indicador impuestos'."""
    codigo = str(indicador).strip()[:2]
    return codigo if codigo else row['Indicador SAP']

def consult_fb03(session, data_df, idx, row, updates, referencia):
    import pandas as pd

    FB03_TAG = "[Indicador **]"

    logger.warning(f"Indicador '**' detectado en la fila {report_row(idx)} del informe (Documento compras {row['Documento compras']}), (Referencia {referencia}); consultando FB03...")
    session.findById("wnd[0]/tbar[0]/okcd").Text = "/nFB03"
    session.findById("wnd[0]").SendVKey(0)
    session.findById("wnd[0]/usr/txtRF05L-BELNR").Text = ""
    session.findById("wnd[0]/usr/txtRF05L-XBLNR").Text = str(referencia)
    try:
        session.findById("wnd[0]/tbar[0]/btn[0]").Press()
        session.findById("wnd[1]/tbar[0]/btn[0]").Press()
        grid = session.findById("wnd[0]/usr/cntlGRID1/shellcont/shell/shellcont[1]/shell")
    except Exception as e:
        # Referencia mal digitada o inexistente: la FB03 no devuelve la lista de documentos
        try:
            mensaje_sap = session.findById("wnd[0]/sbar").Text
        except Exception:
            mensaje_sap = ""
        close_sap_popups(session)
        logger.warning(f"Referencia {referencia} no encontrada en la FB03 (fila {report_row(idx)} del informe); mensaje SAP: '{mensaje_sap}'; {e}")
        save_row(data_df, idx, {"Estado": f"{FB03_TAG} ERROR: Referencia no encontrada en la FB03, posible error de digitación"})
        return
    found_rows, _ = find_all_rows(grid, "BLART", "RE")
    if len(found_rows) == 0:
        save_row(data_df, idx, {"Estado": f"{FB03_TAG} WARNING: No se encontró RE en la FB03"})
        return
    if len(found_rows) == 1:
        double_click_grid_cell(grid, found_rows[0], "BLART")
        save_fb03_indicators(session, data_df, idx, row, updates, FB03_TAG)
        return
    if pd.isna(row['Clave referencia 1']) or pd.isna(row['Clave referencia 3']):
        save_row(data_df, idx, {"Estado": f"{FB03_TAG} ERROR: Varios RE en la FB03 y la fila no tiene Clave referencia 1 y 3 para validar"})
        return
    clave_ref_1 = str(row['Clave referencia 1']).strip().upper()
    clave_ref_3 = str(row['Clave referencia 3']).strip().upper()
    for r in found_rows:
        double_click_grid_cell(grid, r, "BLART")
        grid_bseg = session.findById("wnd[0]/usr/cntlCTRL_CONTAINERBSEG/shellcont/shell")
        xref1_values = {grid_bseg.GetCellValue(i, "XREF1").strip().upper() for i in range(grid_bseg.RowCount)}
        xref3_values = {grid_bseg.GetCellValue(i, "XREF3").strip().upper() for i in range(grid_bseg.RowCount)}
        if clave_ref_1 in xref1_values and clave_ref_3 in xref3_values:
            logger.info(f"RE de la fila {r} de la FB03 coincide con Clave referencia 1 '{clave_ref_1}' y Clave referencia 3 '{clave_ref_3}' (fila {report_row(idx)} del informe)")
            save_fb03_indicators(session, data_df, idx, row, updates, FB03_TAG)
            return
        session.findById("wnd[0]/tbar[0]/btn[3]").Press()
        grid = session.findById("wnd[0]/usr/cntlGRID1/shellcont/shell/shellcont[1]/shell")
    save_row(data_df, idx, {"Estado": f"{FB03_TAG} ERROR: Ningún RE de la FB03 coincide con la Clave referencia 1 y 3"})

def save_fb03_indicators(session, data_df, idx, row, updates, FB03_TAG):
    grid_bseg = session.findById("wnd[0]/usr/cntlCTRL_CONTAINERBSEG/shellcont/shell")
    indicadores_fb03 = get_column_pairs(grid_bseg, "MWSKZ", "AZBET")
    total_azbet = sum(normalize_values(v) for valores in indicadores_fb03.values() for v in valores)
    logger.info(f"Indicadores FB03 fila {report_row(idx)} del informe: {indicadores_fb03} -> total {total_azbet}, valor original {row['Valor de moneda de sociedad']}")
    if total_azbet != row['Valor de moneda de sociedad']:
        save_row(data_df, idx, {"Estado": f"{FB03_TAG} ERROR: Suma de indicadores FB03 no coincide con el valor original"})
        return
    for indicador_fb03, valores_fb03 in indicadores_fb03.items():
        updates_fb03 = {
            **updates,
            "Estado": f"{FB03_TAG} OK: Información extraída",
            'Indicador SAP': indicador_code(indicador_fb03, row),
            'Valor de moneda de sociedad': sum(normalize_values(v) for v in valores_fb03),
        }
        save_row(data_df, idx, updates_fb03)

def saved_rows_count():
    from openpyxl import load_workbook
    if not os.path.exists(OUTPUT_FILE_PATH):
        return 0
    wb = load_workbook(OUTPUT_FILE_PATH, read_only=True)
    try:
        ws = wb.active
        return sum(1 for row in ws.iter_rows(min_row=2, values_only=True) if any(v is not None for v in row))
    finally:
        wb.close()

def process_file(file_path, resume=False):
    """Recorre el informe en SAP y deja el resultado en OUTPUT_FILE_PATH. Retorna True si terminó el recorrido."""
    import re
    import pandas as pd

    try:
        logger.info(f"Iniciando el procesamiento del archivo en SAP: {os.path.basename(file_path)}")
        if not resume:
            clean_folder(OUTPUT_PATH)
        data_df = pd.read_excel(file_path, skiprows=[1])
        data_df['Documento compras'] = data_df['Documento compras'].astype('Int64')
        data_df['Texto SAP'] = ""
        # El indicador de SAP se escribe sobre 'Indicador impuestos': si SAP no trae indicador, queda el del informe
        data_df = data_df.rename(columns={'Indicador impuestos': 'Indicador SAP'})
        if 'Indicador SAP' not in data_df.columns:
            data_df['Indicador SAP'] = ""
        data_df['Estado'] = ""
        ya_guardados = saved_rows_count() if resume else 0
        data_df = data_df.iloc[ya_guardados:]
        logger.info(f"Registros ya guardados: {ya_guardados}. Registros a procesar: {len(data_df)}")
        session = stablish_sap_connection()
        if session is None:
            raise ConnectionError("No hay sesión de SAP disponible.")
        session.findById("wnd[0]").Maximize()
        session.findById("wnd[0]/usr/txtRSYST-BNAME").Text = config['BOT']['SAP']['USER']
        session.findById("wnd[0]/usr/pwdRSYST-BCODE").Text = config['BOT']['SAP']['PASSWORD']
        session.findById("wnd[0]").SendVKey(0)
        verify_sap_login(session)
        for idx, row in data_df.iterrows():
            try:
                print(f"\n")
                consult_reference = False
                if pd.isna(row['Referencia']):
                    consult_reference = True
                if pd.isna(row['Documento compras']):
                    save_row(data_df, idx, {"Estado": "ERROR: Sin documento compras"})
                    continue
                session.findById("wnd[0]/tbar[0]/okcd").Text = "/nME23N"
                session.findById("wnd[0]").SendVKey(0)
                session.findById("wnd[0]/tbar[1]/btn[17]").Press()
                session.findById("wnd[1]/usr/subSUB0:SAPLMEGUI:0003/ctxtMEPO_SELECT-EBELN").Text = str(int(row['Documento compras']))
                session.findById("wnd[1]").SendVKey(0)
                session.findById("wnd[0]").SendVKey(28)
                position = str(row['Posición'])
                combo = session.findById("wnd[0]/usr/subSUB0:SAPLMEGUI:0019/subSUB3:SAPLMEVIEWS:1100/subSUB2:SAPLMEVIEWS:1200/subSUB1:SAPLMEGUI:1301/subSUB1:SAPLMEGUI:6000/cmbDYN_6000-LIST")
                found_position = False
                for entry in combo.Entries:
                    match = re.search(r"\[\s*(.*?)\s*\]", entry.Value)
                    if match and match.group(1).strip() == position:
                        combo.Key = entry.Key
                        found_position = True
                if not found_position:
                    save_row(data_df, idx, {"Estado": "ERROR: Posición no encontrada"})
                    continue
                grid = session.findById("wnd[0]/usr/subSUB0:SAPLMEGUI:0019/subSUB3:SAPLMEVIEWS:1100/subSUB2:SAPLMEVIEWS:1200/subSUB1:SAPLMEGUI:1301/subSUB2:SAPLMEGUI:1303/tabsITEM_DETAIL/tabpTABIDT16/ssubTABSTRIPCONTROL1SUB:SAPLMEGUI:1316/ssubPO_HISTORY:SAPLMMHIPO:0100/cntlMEALV_GRID_CONTROL_MMHIPO/shellcont/shell")
                found_rows, values = find_all_rows(grid, "BEWTK", "RE-L", 'DMBTR')
                if len(found_rows) == 0:
                    save_row(data_df, idx, {"Estado": "WARNING: Vacio real"})
                    continue
                if len(found_rows) == 1:
                    click_grid_cell(grid, found_rows[0], "BELNR")
                    if consult_reference:
                        referencia = session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_TOTAL/ssubHEADER_SCREEN:SAPLFDCB:0010/txtINVFO-XBLNR").Text
                    texto = session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/subITEMS:SAPLMR1M:6010/tabsITEMTAB/tabpITEMS_PO/ssubTABS:SAPLMR1M:6020/subITEM:SAPLMR1M:6310/tblSAPLMR1MTC_MR1M/txtDRSEG-TXZ01[7,0]").Text
                    indicador = session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/subITEMS:SAPLMR1M:6010/tabsITEMTAB/tabpITEMS_PO/ssubTABS:SAPLMR1M:6020/subITEM:SAPLMR1M:6310/tblSAPLMR1MTC_MR1M/cmbDRSEG-MWSKZ[8,0]").Text

                    updates = {
                        "Estado": "OK: Información extraida",
                        'Texto SAP': texto,
                        'Indicador SAP': indicador_code(indicador, row),
                    }
                    if consult_reference:
                        updates['Referencia'] = referencia
                    if "**" in indicador:
                        consult_fb03(session, data_df, idx, row, updates, referencia if consult_reference else row['Referencia'])
                        continue
                    save_row(data_df, idx, updates)
                    continue
                if len(found_rows) > 1:
                    normalized_values = sum([normalize_values(v) for v in values])
                    if row['Valor de moneda de sociedad'] != normalized_values:
                        save_row(data_df, idx, {"Estado": "ERROR: Valores RE-L no coinciden con el valor original"})
                        continue
                    for r in found_rows:
                        click_grid_cell(grid, r, 'BELNR')
                        if consult_reference:
                            referencia = session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_TOTAL/ssubHEADER_SCREEN:SAPLFDCB:0010/txtINVFO-XBLNR").Text
                        texto = session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/subITEMS:SAPLMR1M:6010/tabsITEMTAB/tabpITEMS_PO/ssubTABS:SAPLMR1M:6020/subITEM:SAPLMR1M:6310/tblSAPLMR1MTC_MR1M/txtDRSEG-TXZ01[7,0]").Text
                        indicador = session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/subITEMS:SAPLMR1M:6010/tabsITEMTAB/tabpITEMS_PO/ssubTABS:SAPLMR1M:6020/subITEM:SAPLMR1M:6310/tblSAPLMR1MTC_MR1M/cmbDRSEG-MWSKZ[8,0]").Text
                        updates = {
                            "Estado": "OK: Información extraida",
                            'Texto SAP': texto,
                            'Indicador SAP': indicador_code(indicador, row),
                        }
                        if consult_reference:
                            updates['Referencia'] = referencia
                        if "**" in indicador:
                            consult_fb03(session, data_df, idx, row, updates, referencia if consult_reference else row['Referencia'])
                            break
                        save_row(data_df, idx, updates)
                        session.findById("wnd[0]/tbar[0]/btn[3]").Press()
                    continue
            except Exception as e:
                # La fila se guarda con el error para que no desaparezca del resultado de la conciliación
                logger.error(f"Ocurrió un error inesperado al procesar la fila {report_row(idx)} del informe (Documento compras {row['Documento compras']}):\n\n {str(e)} \n\n", exc_info=True)
                save_row(data_df, idx, {"Estado": f"ERROR: Error inesperado al consultar en SAP ({str(e).strip().splitlines()[0] if str(e).strip() else type(e).__name__})"})
                close_sap_popups(session)
        session.findById("wnd[0]/tbar[0]/okcd").Text = "/nex"
        session.findById("wnd[0]").SendVKey(0)
        logger.info(f"Procesamiento en SAP finalizado. Resultado: {OUTPUT_FILE_PATH}")
        return True
    except Exception as e:
        logger.error(f"Ocurrió un error inesperado en el procesamiento del archivo en SAP;\n\n {str(e)} \n\n", exc_info=True)
        return False

def format_table(file_path, columnas_formato_numero=None):
    from openpyxl import load_workbook
    from openpyxl.worksheet.table import Table, TableStyleInfo
    try:
        logger.info(f"Creando formato de tabla para el archivo: {os.path.basename(file_path)}")
        wb = load_workbook(file_path)
        for ws in wb.worksheets:
            max_col = ws.max_column
            max_row = ws.max_row
            if max_row < 2 or max_col < 1:
                continue
            for col in ws.columns:
                col_letter = col[0].column_letter
                max_length = max((len(str(cell.value)) for cell in col if cell.value), default=0)
                ws.column_dimensions[col_letter].width = max(8, min(50, max_length * 1.2))
            if columnas_formato_numero:
                header_map = {cell.value: cell.column for cell in ws[1] if cell.value}
                for nombre_col in columnas_formato_numero:
                    col_idx = header_map.get(nombre_col)
                    if col_idx is None:
                        logger.warning(f"No se encontró la columna '{nombre_col}' para darle formato numérico.")
                        continue
                    for row in range(2, max_row + 1):
                        celda = ws.cell(row=row, column=col_idx)
                        if celda.value is not None and str(celda.value).strip() not in ('', 'None'):
                            try:
                                raw = str(celda.value).strip().replace(',', '')
                                numeric = float(raw)
                                celda.value = int(numeric) if numeric == int(numeric) else numeric
                            except (ValueError, TypeError):
                                pass
                        celda.number_format = '#,##0'
            table_range = (f"{ws.cell(row=1, column=1).coordinate}:{ws.cell(row=max_row, column=max_col).coordinate}")
            table_name = f"Tabla_{ws.title.replace(' ', '_')}"
            if any(tbl.displayName == table_name for tbl in ws._tables):
                continue
            table = Table(displayName=table_name, ref=table_range)
            table.tableStyleInfo = TableStyleInfo(
                name="TableStyleLight13",
                showFirstColumn=False,
                showLastColumn=False,
                showRowStripes=True,
                showColumnStripes=True
            )
            ws.add_table(table)
        wb.save(file_path)
        logger.info("Formato aplicado exitosamente.")
    except Exception as e:
        logger.error(f"Ocurrió un error al darle formato a las tablas del archivo {os.path.basename(file_path)}:\n\n {str(e)} \n\n", exc_info=True)

def apply_arguments():
    '''
    Permite sobrescribir las configuraciones desde la línea de comandos, como lo hace el orquestador de bots
    (p. ej. --no-enter-date --fecha-inicial 01/11/2026 --fecha-final 20/11/2026).
    Sin argumentos se usan los valores definidos en CONFIGURACIONES.
    '''
    import argparse
    parser = argparse.ArgumentParser()
    for name in ("ENTER_DATE", "DOWNLOAD_REPORT", "PROCESS_FILE", "FORMAT_TABLE"):
        parser.add_argument(f"--{name.lower().replace('_', '-')}", dest=name, action=argparse.BooleanOptionalAction, default=globals()[name])
    parser.add_argument("--fecha-inicial", dest="FECHA_INICIAL", default=FECHA_INICIAL, help="dd/mm/aaaa")
    parser.add_argument("--fecha-final", dest="FECHA_FINAL", default=FECHA_FINAL, help="dd/mm/aaaa")
    parser.add_argument("--reanudar", dest="RESUME", action="store_true")
    globals().update(vars(parser.parse_args()))

# ---LOGGER Y CREDENCIALES---------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------

with open(CREDENTIALS_FILE_PATH) as file:
    config = json.load(file)
try:
    logger = setup_logging(os.path.join(LOGS_FOLDER_PATH, LOGS_SUBFOLDER), name="Conciliación facturas activos fijos - SAP")
except Exception as e:
    print(f"Ocurrió un error al inicializar el logger: {e}")
    logging.basicConfig(level=logging.INFO)
    logger = logging.getLogger("fallback")
    logger.warning(f"Usando logger de respaldo (consola únicamente): {e}")

# ---FLUJO PRINCIPAL---------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------

def main():
    global RESUME
    exit_code = 0
    apply_arguments()
    if os.path.isfile(RESUME_FLAG_PATH):
        RESUME = True
        logger.info(f"Reanudación activada por archivo marcador: {RESUME_FLAG_PATH}")
    start = start_execution()
    try:
        if not acquire_bots_lock():
            exit_code = 1
            return exit_code

        if ENTER_DATE:
            dates = show_calendar()
        else:
            dates = dates_from_arguments()
        if dates is None:
            exit_code = 1
            return exit_code
        start_date, end_date = dates

        if DOWNLOAD_REPORT and not RESUME:
            if download_fagll_report(start_date, end_date) is None:
                logger.error("No se descargó el informe de SAP; se detiene el proceso.")
                exit_code = 1
                return exit_code

        if PROCESS_FILE:
            if not process_file(get_input_file(), RESUME):
                logger.error("El procesamiento en SAP no terminó; el archivo de salida puede estar incompleto.")
                exit_code = 1
            elif RESUME and os.path.isfile(RESUME_FLAG_PATH):
                try:
                    os.remove(RESUME_FLAG_PATH)
                    logger.info(f"Se eliminó el marcador de reanudación: {RESUME_FLAG_PATH}")
                except Exception as e:
                    logger.warning(f"No se pudo eliminar el marcador de reanudación {RESUME_FLAG_PATH}: {e}")

        if FORMAT_TABLE:
            if os.path.isfile(OUTPUT_FILE_PATH):
                format_table(OUTPUT_FILE_PATH, ['Valor de moneda de sociedad'])
            else:
                logger.error(f"No existe el archivo de salida para darle formato: {OUTPUT_FILE_PATH}")
                exit_code = 1

    except KeyboardInterrupt:
        logger.critical("Ejecución interrumpida manualmente (Ctrl+C).")
        exit_code = 1
    except Exception as e:
        logger.error(f"Ocurrió un error en el flujo principal;\n\n {str(e)} \n\n", exc_info=True)
        exit_code = 1
    finally:
        release_bots_lock()
        end_execution(start, exit_code)
    return exit_code

if __name__ == "__main__":
    sys.exit(main())
