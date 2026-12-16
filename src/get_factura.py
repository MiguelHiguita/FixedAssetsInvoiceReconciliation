# ---IMPORTACIONES-----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------

import os
import sys
import time
import json
import logging
import getpass
from datetime import date, datetime
from dataclasses import dataclass
from typing import Literal, Optional
import urllib3
from pathlib import Path

# ---CONFIGURACIONES---------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------

if sys.stdout is not None:
    sys.stdout.reconfigure(encoding='utf-8')
urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)
GET_FACTURA = True
EXPORT_MARKDOWN = True
REPROCESS_ALL = False  # True: vuelve a consultar en el sistema de casos también las filas que ya tienen el texto de la factura (estado OK)

# ---RUTAS-------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------

CREDENTIALS_FILE_PATH = str(Path(__file__).resolve().parent.parent / "config.json")
LOGS_FOLDER_PATH = str(Path(__file__).resolve().parent.parent / "logs")
LOGS_SUBFOLDER = "facturas_case"
OUTPUT_PATH = str(Path(__file__).resolve().parent.parent / "output")
# Archivo base: el que genera main.py (proceso de SAP). Este script le agrega las columnas del sistema de casos.
ARCHIVO_DOCUMENTOS_A_ITERAR = os.path.join(OUTPUT_PATH, "documentos_procesados.xlsx")
ARCHIVO_MARKDOWN = os.path.join(OUTPUT_PATH, "documentos_procesados.md")
# Textos de factura que no caben en una celda de Excel (solo se crea si alguno supera el límite); el markdown los usa completos
ARCHIVO_TEXTOS_LARGOS = os.path.join(OUTPUT_PATH, "documentos_procesados_textos_largos.json")
BROWSER_DATA_PATH = Path(os.environ.get("LOCALAPPDATA") or Path.home() / "AppData" / "Local") / "BotBrowser" / "navegador"

BOTS_LOCK_PATH = Path(os.getenv("BOTS_LOCK_PATH", r"C:\path\to\orchestrator\orquestador.lock"))

BROWSER_PROFILE_MAX_MB = 300
CAPTCHA_TIMEOUT = 5 * 60
ATTACH_MODE = True
HUMAN_INPUT = True
WARM_PROFILE = True
CAPTCHA_DECISION_SECONDS = 30
LOGIN_WITHOUT_DRIVER = True
CAPTCHA_CLICK_METHOD = "os"
RECAPTCHA_ANCHOR_OFFSET = (26, 39)
LOGIN_TIMEOUT = 60
HTTP_TIMEOUT = 60               # espera de cada consulta HTTP al sistema de casos (casos y documentos)
PDF_DOWNLOAD_TIMEOUT = 60
MAX_CONSECUTIVE_ERRORS = 5      # si fallan tantas facturas seguidas se detiene (sesión vencida, cambió la página, etc.)
LOGIN_ATTEMPTS = 3              # intentos de inicio de sesión en el sistema de casos (CAPTCHA), cada uno con un navegador nuevo
CAPTCHA_EXIT_CODE = 3           # exit code si se agotan los intentos de CAPTCHA: el flujo programado pide relanzar con el usuario
EXCEL_CELL_MAX_CHARS = 32767    # límite de caracteres por celda de Excel

COLUMNA_ESTADO_CASE = "Estado el sistema de casos"
COLUMNA_TEXTO = "Texto Extraído"

ESTADO_OK = "OK: Texto de la factura extraído"
ESTADO_OMITIDO = "OMITIDO: Sin referencia o documento compras"
ESTADO_CASO_NO_ENCONTRADO = "WARNING: Caso no encontrado en el sistema de casos"
ESTADO_SIN_DOCUMENTOS = "WARNING: El caso no tiene la pestaña Documentos"
ESTADO_SIN_FACTURA = "WARNING: El caso no tiene documento FACTURA DE COMPRA"
ESTADO_PDF_NO_DETECTADO = "WARNING: No se detectó el PDF de la factura"
ESTADO_PDF_SIN_TEXTO = "WARNING: El PDF no tiene texto extraíble (posiblemente escaneado)"

# ---SELECTORES CASE-------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------

URL = f"{os.getenv('CASE_SYSTEM_URL', 'https://cases.example.com')}/account/index"

USER_INPUT = '//*[@id="usuario"]'
PASSWORD_INPUT = '//*[@id="clave"]'
CAPTCHA_IFRAME = '//*[@id="contenedorCaptcha"]/div/div/div/iframe'
LOGIN_BUTTON = '//*[@id="btnIngresar"]'
MODULO_BUTTON = '//*[@id="Hamburger-menu"]/ul/li/a'
BPM_BUTTON = '//*[@id="Hamburger-menu"]/ul/li/ul/li[2]/a'

# Consulta de facturas por HTTP: las mismas peticiones que hace la página Reportes > Consulta de Casos del sistema de casos (desde
# noviembre de 2026 la interfaz cambió y los pasos en pantalla dejaron de funcionar). El navegador solo se usa para iniciar
# sesión (CAPTCHA); con sus cookies se consultan los casos y se descarga el PDF.
CASE_BASE_URL = os.getenv('CASE_SYSTEM_URL', 'https://cases.example.com')
REFERER_CONSULTA = CASE_BASE_URL + "/Bpm/CaseSearch"
PROCESO_CAUSACIONES = "CAUSACIONES"
DOCUMENTO_FACTURA = "FACTURA DE COMPRA"
CAMPO_REFERENCIA = "C3"                         # campo en bandeja "Numero factura"
CAMPO_DOCUMENTO = "C5"                          # campo en bandeja "Orden de compra"
API_PROCESOS = "/bpmproceso/GetProcesses"       # procesos del usuario: [{"ID", "Nombre"}]
API_BUSCAR_CASOS = "/bpmbandeja/GetInbox"       # casos del proceso que coinciden con los campos en bandeja
API_CASO = "/bpmbandeja/GetItemDetail"          # detalle de un caso, con sus documentos en "Docs"
API_DOCUMENTO = "/bpmbandeja/GetDocument"       # archivo de un documento (lo que muestra "ver documento")

# ---CLASES/FUNCIONES--------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------

@dataclass
class ElementLocator:
    by: Literal["id", "xpath", "text", "css"]
    value: str

@dataclass
class InteractionOptions:
    click: bool = False
    click_type: Literal["classic", "actionchains", "javascript"] = "actionchains"
    send_text: Optional[str] = None
    scroll: bool = True
    scroll_type: Literal["actionchains", "js_classic", "js_behaviour", "js_coords"] = "actionchains"
    clear: bool = False
    enter: bool = False
    paste: bool = False
    timeout: int = 30
    max_attempts: int = 3

class CaseLoginError(Exception):
    '''
    No fue posible iniciar sesión en el sistema de casos (CAPTCHA) después de LOGIN_ATTEMPTS intentos.
    '''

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

class FloatingAlert:
    def __init__(self, window_title="⚠️ Atención requerida", message="Resuelve el CAPTCHA en el navegador y pulsa *Continuar*", position="bottom-left", width=420, height=120):
        import tkinter as tk
        from tkinter import ttk
        self.clicked = False
        self.width = width
        self.height = height
        self.position = position
        self.root = tk.Tk()
        self.root.withdraw()
        self.root.title(window_title)
        self.root.overrideredirect(True)
        self.root.attributes("-topmost", True)
        bg_color = "#fff8e1"
        self.border_color = "#ffa000"
        self.accent_color = "#ff6f00"
        self.frm = tk.Frame(self.root, bg=bg_color, bd=3, relief="solid", highlightbackground=self.border_color)
        self.frm.pack(fill="both", expand=True)
        lbl_title = tk.Label(self.frm, text=window_title, bg=bg_color, fg=self.accent_color, font=("Segoe UI", 14, "bold"), anchor="w")
        lbl_title.pack(fill="x", pady=(4, 0), padx=8)
        lbl_msg = tk.Label(self.frm, text=message, bg=bg_color, fg="#333", font=("Segoe UI", 11), justify="left", wraplength=width - 30)
        lbl_msg.pack(fill="x", padx=8, pady=(4, 6))
        style = ttk.Style()
        style.configure("Accent.TButton", font=("Segoe UI", 10, "bold"), padding=6)
        self._position_window()
        self.root.update_idletasks()

    def _position_window(self):
        screen_w = self.root.winfo_screenwidth()
        screen_h = self.root.winfo_screenheight()
        margin = 20
        if self.position == "bottom-right":
            x = screen_w - self.width - margin - 18
            y = screen_h - self.height - margin - 40
        elif self.position == "bottom-left":
            x = margin
            y = screen_h - self.height - margin - 40
        elif self.position == "top-left":
            x = margin
            y = margin
        else:
            x = screen_w - self.width - margin
            y = margin
        self.root.geometry(f"{self.width}x{self.height}+{x}+{y}")

    def close(self):
        try:
            self.root.destroy()
        except Exception:
            pass

    def show(self, timeout=None, until=None):
        """Muestra la alerta y bloquea hasta que el usuario pulse Continuar, `until()` retorne True (p. ej. CAPTCHA ya
        resuelto) o se agote el timeout. Retorna True si se puede continuar."""
        self.root.deiconify()
        self.root.lift()
        self._blink_border(timeout, until)
        return self.clicked

    def _blink_border(self, timeout=None, until=None):
        import time
        colors = [self.border_color, self.accent_color]
        deadline = time.monotonic() + timeout if timeout else None
        i = 0
        while True:
            if deadline is not None and time.monotonic() > deadline:
                self.close()
                break
            if until is not None and i % 3 == 0:
                try:
                    if until():
                        self.clicked = True
                        self.close()
                        break
                except Exception:
                    self.close()
                    break
            try:
                self.frm.config(highlightbackground=colors[i % 2])
                self.root.update()
                i += 1
                time.sleep(0.3)
            except Exception:
                break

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
        logger.info(f"Configuración: GET_FACTURA={GET_FACTURA}, EXPORT_MARKDOWN={EXPORT_MARKDOWN}, REPROCESS_ALL={REPROCESS_ALL} | orquestador: {'sí' if os.environ.get('ORQUESTADOR_EN_EJECUCION') else 'no'}")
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
        elif exit_code == CAPTCHA_EXIT_CODE:
            logger.error(f"RESULTADO: FALLIDA POR CAPTCHA | exit code {exit_code} | relanzar con intervención del usuario")
        elif exit_code is not None:
            logger.error(f"RESULTADO: FALLIDA | exit code {exit_code}")
    except Exception as e:
        logger.error(msg=f"Ocurrió un error al registrar la hora de finalización de la ejecución del script:\n\n {str(e)} \n\n", exc_info=True)

def find_chrome():
    """
    Ubica chrome.exe buscandolo en el registro de windows y en la carpeta PROGRAMFILES, Devuelve la ubicación y la versión.
    """
    import winreg
    import win32api
    candidates = []
    for hive in (winreg.HKEY_LOCAL_MACHINE, winreg.HKEY_CURRENT_USER):
        try:
            with winreg.OpenKey(hive, r"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\chrome.exe") as key:
                candidates.append(os.path.expandvars(winreg.QueryValue(key, None).strip('"')))
        except OSError:
            pass
    for base in (os.environ.get("PROGRAMFILES"), os.environ.get("PROGRAMFILES(X86)"), os.environ.get("LOCALAPPDATA")):
        if base:
            candidates.append(os.path.join(base, "Google", "Chrome", "Application", "chrome.exe"))
    for path in candidates:
        if os.path.isfile(path):
            info = win32api.GetFileVersionInfo(path, "\\")
            ms, ls = info["FileVersionMS"], info["FileVersionLS"]
            return path, f"{ms >> 16}.{ms & 0xFFFF}.{ls >> 16}.{ls & 0xFFFF}"
    raise FileNotFoundError("No se encontró Google Chrome instalado en este PC.")

def _download(url, timeout=60):
    """descarga un JSON público de Google ("Chrome for Testing") que dice dónde se descarga cada versión de Chrome y de chromedriver."""
    import ssl
    import urllib.error
    import urllib.request
    relaxed = ssl.create_default_context()
    relaxed.verify_flags &= ~ssl.VERIFY_X509_STRICT
    contexts = (ssl.create_default_context(), relaxed)
    for i, context in enumerate(contexts):
        try:
            with urllib.request.urlopen(url, context=context, timeout=timeout) as response:
                return response.read()
        except urllib.error.URLError as e:
            if not isinstance(e.reason, ssl.SSLCertVerificationError) or i == len(contexts) - 1:
                raise

def get_chromedriver(major, force=False):
    """
    Obtiene el chromedriver de acuerdo a la version (major) dada, si no lo encuentra,
    lo descarga junto con su patcher (clase de undetected_chromedriver (uc) que modifica el ejecutable para que las páginas web lo detecten menos.)
    y además limpia las carpetas de versiones anteriores del chromedriver
    """
    import io
    import json
    import shutil
    import zipfile
    from undetected_chromedriver.patcher import Patcher

    CHROME_FOR_TESTING_URL = "https://googlechromelabs.github.io/chrome-for-testing/latest-versions-per-milestone-with-downloads.json"

    drivers_dir = BROWSER_DATA_PATH / "drivers"
    target = drivers_dir / str(major) / "chromedriver.exe"
    if target.is_file() and not force:
        return target
    drivers_dir.mkdir(parents=True, exist_ok=True)
    logger.info(f"Descargando chromedriver para Chrome {major} (solo ocurre cuando Chrome se actualiza)...")
    milestone = json.loads(_download(CHROME_FOR_TESTING_URL))["milestones"][str(major)]
    url = next(d["url"] for d in milestone["downloads"]["chromedriver"] if d["platform"] == "win32")
    with zipfile.ZipFile(io.BytesIO(_download(url))) as package:
        data = package.read(next(n for n in package.namelist() if n.endswith("chromedriver.exe")))
    target.parent.mkdir(parents=True, exist_ok=True)
    temp_exe = target.with_name("chromedriver_tmp.exe")
    temp_exe.write_bytes(data)
    patcher = Patcher(executable_path=str(temp_exe), version_main=major)
    patcher.auto()
    if not patcher.is_binary_patched(str(temp_exe)):
        with open(temp_exe, "ab") as file:
            file.write(b"undetected chromedriver")
        logger.warning("uc no encontró qué parchear en este chromedriver; se usará sin parche.")
    os.replace(temp_exe, target)
    for old in drivers_dir.iterdir():
        if old.is_dir() and old.name != str(major):
            shutil.rmtree(old, ignore_errors=True)
    logger.info(f"chromedriver {major} listo en: {target}")
    return target

def _kill_profile_orphans(profile):
    """
    Cierra un Chrome que haya quedado abierto con este perfil (p. ej. de un script que murió antes de cerrarlo).
    """
    import psutil
    target = os.path.normcase(str(profile))
    orphans = []
    for proc in psutil.process_iter(["name", "cmdline"]):
        try:
            if (proc.info["name"] or "").lower() != "chrome.exe":
                continue
            for arg in proc.info["cmdline"] or []:
                if arg.startswith("--user-data-dir=") and os.path.normcase(arg.split("=", 1)[1].strip('"')) == target:
                    orphans.append(proc)
                    break
        except psutil.Error:
            continue
    for proc in orphans:
        try:
            proc.kill()
        except psutil.Error:
            pass
    psutil.wait_procs(orphans, timeout=10)
    if orphans:
        logger.warning(f"Se cerraron {len(orphans)} procesos de Chrome huérfanos del perfil {profile.name}.")

def _merge_dict(base, extra):
    for key, value in extra.items():
        if isinstance(value, dict) and isinstance(base.get(key), dict):
            _merge_dict(base[key], value)
        else:
            base[key] = value
    return base

def _write_preferences(profile):
    import json
    """Fija las mismas preferencias en todos los PC y guarda el archivo en ASCII puro: uc lo relee como latin-1 en cada
    arranque, y en un perfil reutilizado cualquier tilde/ñ (p. ej. en una ruta) se corrompería más en cada ejecución."""
    prefs_path = profile / "Default" / "Preferences"
    prefs = {}
    if prefs_path.is_file():
        try:
            prefs = json.loads(prefs_path.read_text(encoding="utf-8"))
        except (ValueError, UnicodeDecodeError):
            logger.warning(f"Preferencias del perfil {profile.name} dañadas; se regeneran.")
    downloads = str(Path.home() / "Downloads")
    os.makedirs(downloads, exist_ok=True)
    _merge_dict(prefs, {
        "download": {"default_directory": downloads, "prompt_for_download": False, "directory_upgrade": True},
        "savefile": {"default_directory": downloads},
        "credentials_enable_service": False,
        "autofill": {"profile_enabled": False, "credit_card_enabled": False},
        "translate": {"enabled": False},
        "profile": {
            "exited_cleanly": True,
            "password_manager_enabled": False,
            "password_manager_leak_detection": False,
            "default_content_setting_values": {"automatic_downloads": 1, "notifications": 2},
        },
    })
    prefs_path.parent.mkdir(parents=True, exist_ok=True)
    temp_path = prefs_path.with_name("Preferences.tmp")
    temp_path.write_text(json.dumps(prefs, ensure_ascii=True), encoding="ascii")
    os.replace(temp_path, prefs_path)

def _prepare_profile(profile):
    '''
    Elimina todos los archivos innecesarios del perfil que crecen con el uso, si perfil aun asi supera los el máximo de MB,
    reinicia por completo el perfil, además configura las preferencias del navegador
    '''
    """Deja el perfil siempre en el mismo punto de partida y con tamaño acotado. Retorna su tamaño en MB."""
    import shutil

    BROWSER_PRUNE_ROOT = (
        "ShaderCache", "GrShaderCache", "GraphiteDawnCache", "GPUPersistentCache", "Crashpad", "BrowserMetrics",
        "CrashpadMetrics", "optimization_guide_model_store", "OptGuideOnDevice", "screen_ai", "component_crx_cache",
        "extensions_crx_cache", "Webstore Downloads", "segmentation_platform", "SwReporter", "Snapshots"
    )

    BROWSER_PRUNE_DEFAULT = (
        "Cache", "Code Cache", "GPUCache", "DawnGraphiteCache", "DawnWebGPUCache", "DawnCache",
        "Service Worker", "Sessions", "Session Storage", "History", "Visited Links", "Top Sites",
        "Favicons", "Shortcuts", "Network Action Predictor", "blob_storage", "Download Service",
        "optimization_guide", "Feature Engagement Tracker", "Segmentation Platform", "shared_proto_db",
        "commerce_subscription_db", "discounts_db", "parcel_tracking_db", "chrome_cart_db",
        "Site Characteristics Database", "BudgetDatabase", "heavy_ad_intervention_opt_out", "GCM Store"
    )

    try:
        (profile / "lockfile").unlink(missing_ok=True)
    except PermissionError:
        _kill_profile_orphans(profile)
    for base, prefixes in ((profile, BROWSER_PRUNE_ROOT), (profile / "Default", BROWSER_PRUNE_DEFAULT)):
        if not base.is_dir():
            continue
        for item in base.iterdir():
            if item.name.startswith(prefixes) or item.suffix == ".pma":
                try:
                    if item.is_dir():
                        shutil.rmtree(item)
                    else:
                        item.unlink()
                except OSError as e:
                    logger.warning(f"No se pudo limpiar {item}: {e}")
    size_mb = sum(f.stat().st_size for f in profile.rglob("*") if f.is_file()) / 2**20 if profile.is_dir() else 0
    _prepare_profile.was_reset = False
    if size_mb > BROWSER_PROFILE_MAX_MB:
        if WARM_PROFILE:
            logger.warning(f"El perfil {profile.name} ocupa {size_mb:.0f} MB (límite {BROWSER_PROFILE_MAX_MB} MB); se conserva para mantener las cookies de Google.")
        else:
            logger.warning(f"El perfil {profile.name} ocupa {size_mb:.0f} MB (límite {BROWSER_PROFILE_MAX_MB} MB); se reinicia.")
            shutil.rmtree(profile, ignore_errors=True)
            size_mb = 0
            _prepare_profile.was_reset = True
    _write_preferences(profile)
    return size_mb

BROWSER_ARGS = (
    "--lang=es-CO",
    "--disable-background-timer-throttling",
    "--disable-backgrounding-occluded-windows",
    "--disable-renderer-backgrounding",
    "--disable-features=CalculateNativeWinOcclusion,IntensiveWakeUpThrottling,OptimizationGuideModelDownloading,OptimizationHintsFetching,OptimizationTargetPrediction,OptimizationHints",
    "--disable-component-update",
    "--disable-extensions",
    "--disable-default-apps",
    "--disk-cache-size=52428800",
    "--hide-crash-restore-bubble",
)

def _launch_browser(chrome_path, major, driver_path, profile, zoom_percentage):
    import undetected_chromedriver as uc

    options = uc.ChromeOptions()
    for arg in BROWSER_ARGS:
        options.add_argument(arg)
    options.add_argument(f"--force-device-scale-factor={zoom_percentage / 100.0}")
    options.add_argument("about:blank")
    return uc.Chrome(
        options=options, user_data_dir=str(profile), driver_executable_path=str(driver_path),
        browser_executable_path=chrome_path, version_main=major
    )

def _free_port():
    import socket
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as sock:
        sock.bind(("127.0.0.1", 0))
        return sock.getsockname()[1]

def _launch_plain_chrome(chrome_path, profile, port, zoom_percentage, start_url="about:blank", minimal_args=False):
    import subprocess
    if minimal_args:
        args = [
            chrome_path,
            f"--remote-debugging-port={port}",
            f"--user-data-dir={profile}",
            "--no-first-run",
            "--no-default-browser-check",
            start_url,
        ]
    else:
        args = [
            chrome_path,
            f"--remote-debugging-port={port}",
            f"--user-data-dir={profile}",
            "--no-first-run",
            "--no-default-browser-check",
            *BROWSER_ARGS,
            f"--force-device-scale-factor={zoom_percentage / 100.0}",
            start_url,
        ]
    return subprocess.Popen(args, close_fds=True)

def _connect_driver(driver_path, port, process):
    import time
    from selenium import webdriver
    from selenium.webdriver.chrome.options import Options
    from selenium.webdriver.chrome.service import Service
    options = Options()
    options.add_experimental_option("debuggerAddress", f"127.0.0.1:{port}")
    deadline = time.time() + 30
    last_error = None
    while time.time() < deadline:
        try:
            driver = webdriver.Chrome(service=Service(str(driver_path)), options=options)
            driver.browser_pid = process.pid
            return driver
        except Exception as e:
            last_error = e
            time.sleep(1)
    raise RuntimeError(f"No fue posible conectar con el navegador en el puerto {port}: {last_error}")

def _attach_driver(chrome_path, driver_path, profile, zoom_percentage):
    _kill_profile_orphans(profile)
    port = _free_port()
    process = _launch_plain_chrome(chrome_path, profile, port, zoom_percentage)
    try:
        return _connect_driver(driver_path, port, process)
    except RuntimeError:
        try:
            process.terminate()
        except Exception:
            pass
        _kill_profile_orphans(profile)
        raise

def _kill_on_close_job(*pids):
    """Agrupa Chrome y chromedriver en un 'job' de Windows: si el script muere (error, Ctrl+C, cierran la consola),
    Windows los cierra también y no quedan navegadores huérfanos consumiendo memoria ni bloqueando el perfil."""
    import win32api
    import win32con
    import win32job
    job = win32job.CreateJobObject(None, "")
    info = win32job.QueryInformationJobObject(job, win32job.JobObjectExtendedLimitInformation)
    info["BasicLimitInformation"]["LimitFlags"] |= win32job.JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE
    win32job.SetInformationJobObject(job, win32job.JobObjectExtendedLimitInformation, info)
    for pid in pids:
        try:
            handle = win32api.OpenProcess(win32con.PROCESS_SET_QUOTA | win32con.PROCESS_TERMINATE, False, pid)
            try:
                win32job.AssignProcessToJobObject(job, handle)
            finally:
                handle.Close()
        except Exception as e:
            logger.warning(f"No se pudo asociar el proceso {pid} al job del navegador: {e}")
    return job

def close_driver(driver):
    """Cierra Chrome de forma ordenada (así guarda en disco las cookies del CAPTCHA) y libera el perfil."""
    import psutil
    if driver is None:
        return
    processes = []
    try:
        browser = psutil.Process(driver.browser_pid)
        processes = [browser] + browser.children(recursive=True)
    except Exception:
        pass
    try:
        driver.execute_cdp_cmd("Browser.close", {})
    except Exception:
        pass
    _, alive = psutil.wait_procs(processes, timeout=10)
    driver.browser_pid = None
    try:
        driver.quit()
    except Exception as e:
        logger.warning(f"Error al cerrar el driver: {e}")
    if alive:
        logger.warning(f"{len(alive)} proceso(s) de Chrome no cerraron en 10s; se fuerza su cierre.")
    for proc in alive:
        try:
            proc.kill()
        except psutil.Error:
            pass
    psutil.wait_procs(alive, timeout=5)
    job = getattr(driver, "_bot_job", None)
    if job is not None:
        import win32job
        try:
            win32job.TerminateJobObject(job, 0)
        except Exception:
            pass
        job.Close()
        driver._bot_job = None
    logger.info("Navegador cerrado.")

def open_driver(url, zoom_percentage=80):
    import shutil
    import selenium
    import undetected_chromedriver as uc
    '''
    Inicializa el driver de chrome
    '''
    driver = None
    try:
        logger.info(f"Iniciando navegador...")
        chrome_path, chrome_version = find_chrome()
        major = int(chrome_version.split(".")[0])
        driver_path = get_chromedriver(major)
        profile = BROWSER_DATA_PATH / "perfil"

        mode = "uc"
        profile_reset = False
        if ATTACH_MODE:
            try:
                size_mb = _prepare_profile(profile)
                profile_reset = profile_reset or _prepare_profile.was_reset
                driver = _attach_driver(chrome_path, driver_path, profile, zoom_percentage)
                mode = "attach"
            except Exception as e:
                logger.warning(f"No fue posible abrir Chrome en modo attach, se usa el modo uc: {str(e).strip().splitlines()[0] if str(e).strip() else type(e).__name__}")
                driver = None
        if driver is None:
            for attempt in range(1, 4):
                size_mb = _prepare_profile(profile)
                profile_reset = profile_reset or _prepare_profile.was_reset
                try:
                    driver = _launch_browser(chrome_path, major, driver_path, profile, zoom_percentage)
                    break
                except Exception as e:
                    if attempt == 3:
                        raise
                    logger.warning(f"Chrome no arrancó (intento {attempt}/3): {str(e).strip().splitlines()[0] if str(e).strip() else type(e).__name__}")
                    _kill_profile_orphans(profile)
                    if "only supports chrome version" in str(e).lower():
                        driver_path = get_chromedriver(major, force=True)
                    elif attempt == 2:
                        logger.warning(f"Se reinicia el perfil {profile.name} por posible daño.")
                        shutil.rmtree(profile, ignore_errors=True)
                        profile_reset = True
        driver._bot_job = _kill_on_close_job(driver.browser_pid, driver.service.process.pid)
        logger.info(f"Navegador listo | Chrome {chrome_version} | {chrome_path} | perfil {profile.name} ({size_mb:.0f} MB) | modo {mode} | uc {uc.__version__} | selenium {selenium.__version__}")
        for handle in driver.window_handles:
            if handle != driver.current_window_handle:
                driver.switch_to.window(handle)
                driver.close()
        driver.switch_to.window(driver.window_handles[0])
        driver.maximize_window()
        driver._bot_main_handle = driver.current_window_handle
        logger.info(f"Abriendo: {url}")
        driver.get(url)
        try:
            webdriver_flag = driver.execute_script("return navigator.webdriver")
        except Exception:
            webdriver_flag = None
        driver._bot_launch_info = {
            "mode": mode, "chrome": chrome_version, "profile_mb": size_mb,
            "profile_reset": profile_reset, "webdriver": webdriver_flag,
        }
        logger.info(f"Navegador en modo {mode} | webdriver {webdriver_flag}")
        return driver
    except Exception as e:
        logger.error(f"Ocurrió un error al iniciar el navegador:\n\n {str(e)} \n\n", exc_info=True)
        if driver is not None:
            close_driver(driver)
        return None

def _xpath_literal(value):
    """Escapa un texto para usarlo dentro de una expresión XPath (evita que comillas rompan/alteren el selector)."""
    if "'" not in value:
        return f"'{value}'"
    if '"' not in value:
        return f'"{value}"'
    parts = value.split("'")
    return "concat(" + ", \"'\", ".join(f"'{p}'" for p in parts) + ")"

def find_element(driver, locator: ElementLocator):
    '''
    Encuentra un elemento dentro del un driver usando un selector de cualquiera de los siguientes tipos: [ID, XPATH, CSS_SELECTOR]
    '''
    from selenium.webdriver.common.by import By
    if locator.by == "text":
        final_locator = (By.XPATH, f"//*[contains(text(), {_xpath_literal(locator.value)})]")
    else:
        by_map = {"id": By.ID, "xpath": By.XPATH, "css": By.CSS_SELECTOR}
        final_locator = (by_map[locator.by], locator.value)
    return driver.find_element(*final_locator)

def interact_with_element(driver, locator: ElementLocator, options: Optional[InteractionOptions] = None):
    import time
    from selenium.webdriver.common.keys import Keys
    from selenium.webdriver.common.action_chains import ActionChains
    from selenium.common.exceptions import WebDriverException, NoSuchWindowException, InvalidSessionIdException
    if driver is None:
        raise RuntimeError("El navegador no está disponible (driver = None).")
    options = options or InteractionOptions()
    deadline = time.monotonic() + options.timeout
    attempt = 0
    last_error = None
    while True:
        attempt += 1
        try:
            element = find_element(driver, locator)
            if options.scroll:
                if options.scroll_type == "actionchains":
                    ActionChains(driver).move_to_element(element).perform()
                elif options.scroll_type == "js_classic":
                    driver.execute_script("arguments[0].scrollIntoView(true);", element)
                elif options.scroll_type == "js_behaviour":
                    driver.execute_script("arguments[0].scrollIntoView({behavior: 'auto', block: 'center', inline: 'nearest'});", element)
                elif options.scroll_type == "js_coords":
                    y = element.location['y']
                    driver.execute_script("window.scrollTo(0, arguments[0]);", y - 200)
            if options.click:
                if options.click_type == "classic":
                    element.click()
                elif options.click_type == "actionchains":
                    ActionChains(driver).click(element).perform()
                elif options.click_type == "javascript":
                    driver.execute_script("arguments[0].click();", element)
            if options.paste:
                ActionChains(driver).click(element).key_down(Keys.CONTROL).send_keys('v').key_up(Keys.CONTROL).perform()
            if options.clear:
                element.clear()
            if options.send_text:
                element.send_keys(options.send_text)
            if options.enter:
                element.send_keys(Keys.RETURN)
            return element
        except (NoSuchWindowException, InvalidSessionIdException):
            # El navegador fue cerrado: no tiene sentido seguir reintentando
            raise
        except WebDriverException as e:
            last_error = e
        if time.monotonic() >= deadline:
            raise TimeoutError(f"No fue posible interactuar con el elemento '{locator.value}' después de {attempt} intentos ({options.timeout}s).") from last_error
        if attempt == 1 or attempt % 10 == 0:
            print(f"reintentando... {locator.value}...")
        time.sleep(0.5)

def try_interact(driver, locator: ElementLocator, options: Optional[InteractionOptions] = None):
    """Igual que interact_with_element, pero retorna None si el elemento no aparece dentro del timeout de las opciones
    (para los pasos que pueden no tener resultado). Reemplaza el antiguo interact_con_timeout: aquel dejaba un hilo
    vivo que seguía buscando y haciendo clic en el navegador mientras el proceso ya iba en el siguiente documento."""
    try:
        return interact_with_element(driver, locator, options)
    except TimeoutError:
        return None

CAPTCHA_STATE_JS = """
const solved = Array.from(document.querySelectorAll('textarea[name="g-recaptcha-response"]')).some(t => t.value.length > 0);
if (solved) return 'solved';
const challenge = Array.from(document.querySelectorAll('iframe[src*="recaptcha"][src*="bframe"]'))
    .some(f => getComputedStyle(f).visibility === 'visible' && f.getBoundingClientRect().height > 0);
return challenge ? 'challenge' : 'pending';
"""

def captcha_state(driver):
    """'solved' si Google ya validó el CAPTCHA, 'challenge' si está mostrando el reto de imágenes, 'pending' si aún no decide."""
    from selenium.common.exceptions import WebDriverException, NoSuchWindowException, InvalidSessionIdException

    try:
        return driver.execute_script(CAPTCHA_STATE_JS)
    except (NoSuchWindowException, InvalidSessionIdException):
        raise
    except WebDriverException:
        return "pending"


def _human_type(driver, element, text):
    import time
    import random
    from selenium.webdriver.common.action_chains import ActionChains
    ActionChains(driver).click(element).perform()
    if element.get_attribute("value"):
        element.clear()
    for char in text:
        element.send_keys(char)
        time.sleep(random.uniform(0.06, 0.18))
        if random.random() < 0.08:
            time.sleep(random.uniform(0.3, 0.7))
    driver._bot_last_field = element

def _fill_login_field(driver, locator: ElementLocator, text):
    import time
    import random
    if not HUMAN_INPUT:
        interact_with_element(driver, locator, InteractionOptions(clear=True, send_text=text))
        return
    element = interact_with_element(driver, locator)
    _human_type(driver, element, text)
    time.sleep(random.uniform(0.4, 1.0))

def _bezier_points(origin, target, view_w, view_h):
    import random
    def clamp(x, y):
        return int(round(min(max(x, 1), view_w - 1))), int(round(min(max(y, 1), view_h - 1)))
    dx, dy = target[0] - origin[0], target[1] - origin[1]
    c1 = (origin[0] + dx * random.uniform(0.15, 0.4) + random.uniform(-0.2, 0.2) * abs(dy), origin[1] + dy * random.uniform(0.0, 0.3) + random.uniform(-0.2, 0.2) * abs(dx))
    c2 = (origin[0] + dx * random.uniform(0.6, 0.9) + random.uniform(-0.1, 0.1) * abs(dy), origin[1] + dy * random.uniform(0.7, 1.0) + random.uniform(-0.1, 0.1) * abs(dx))
    steps = random.randint(25, 40)
    points = []
    for i in range(1, steps + 1):
        u = i / steps
        t = u * u * (3 - 2 * u)
        mt = 1 - t
        x = mt**3 * origin[0] + 3 * mt**2 * t * c1[0] + 3 * mt * t**2 * c2[0] + t**3 * target[0]
        y = mt**3 * origin[1] + 3 * mt**2 * t * c1[1] + 3 * mt * t**2 * c2[1] + t**3 * target[1]
        point = clamp(x, y)
        if i == steps:
            point = clamp(*target)
        points.append(point)
    return points

def _human_move_and_click(driver, iframe_element):
    import time
    import random
    from selenium.webdriver.common.actions.action_builder import ActionBuilder
    driver.switch_to.default_content()
    driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", iframe_element)
    time.sleep(random.uniform(0.2, 0.5))
    frame_left, frame_top = driver.execute_script("const r = arguments[0].getBoundingClientRect(); return [r.left, r.top];", iframe_element)
    view_w, view_h = driver.execute_script("return [window.innerWidth, window.innerHeight];")
    origin = None
    last_field = getattr(driver, "_bot_last_field", None)
    if last_field is not None:
        try:
            origin = driver.execute_script("const r = arguments[0].getBoundingClientRect(); return [r.left + r.width / 2, r.top + r.height / 2];", last_field)
        except Exception:
            origin = None
    if origin is None:
        origin = [random.uniform(0.1, 0.9) * view_w, random.uniform(0.05, 0.5) * view_h]
    try:
        driver.switch_to.frame(iframe_element)
        anchor = interact_with_element(driver, ElementLocator("id", "recaptcha-anchor"), InteractionOptions(scroll=False))
        anchor_x, anchor_y = driver.execute_script("const r = arguments[0].getBoundingClientRect(); return [r.left + r.width / 2, r.top + r.height / 2];", anchor)
    finally:
        driver.switch_to.default_content()
    target = (frame_left + anchor_x + random.uniform(-4, 4), frame_top + anchor_y + random.uniform(-4, 4))
    points = _bezier_points(origin, target, view_w, view_h)
    for point in points:
        builder = ActionBuilder(driver, duration=random.randint(8, 25))
        builder.pointer_action.move_to_location(*point)
        builder.perform()
    time.sleep(random.uniform(0.15, 0.45))
    builder = ActionBuilder(driver)
    builder.pointer_action.pointer_down()
    builder.perform()
    time.sleep(random.uniform(0.06, 0.14))
    builder = ActionBuilder(driver)
    builder.pointer_action.pointer_up()
    builder.perform()
    return points[-1]

def _captcha_result_line(driver, result, final, decision_s, user_s, entry="directa"):
    info = getattr(driver, "_bot_launch_info", None) or {}
    webdriver_flag = info.get("webdriver")
    profile_mb = info.get("profile_mb")
    profile_reset = info.get("profile_reset")
    return (
        f"CAPTCHA_RESULT | resultado={result} | final={final} | decision_s={decision_s:.1f} | "
        f"usuario_s={'-' if user_s is None else f'{user_s:.1f}'} | modo={info.get('mode', '?')} | entrada={entry} | "
        f"teclado={info.get('keyboard', '-')} | anchor={info.get('anchor', '-')} | "
        f"webdriver={'?' if webdriver_flag is None else str(bool(webdriver_flag)).lower()} | "
        f"chrome={info.get('chrome', '?')} | perfil_mb={'?' if profile_mb is None else f'{profile_mb:.0f}'} | "
        f"perfil_reiniciado={'?' if profile_reset is None else ('si' if profile_reset else 'no')} | "
        f"equipo={os.environ.get('COMPUTERNAME', '?')} | bot=conciliacion_activos"
    )

def _captcha_decision_line(driver, result, decision_s, entry):
    info = getattr(driver, "_bot_launch_info", None) or {}
    profile_mb = info.get("profile_mb")
    profile_reset = info.get("profile_reset")
    return (
        f"CAPTCHA_DECISION | resultado={result} | decision_s={decision_s:.1f} | modo={info.get('mode', '?')} | entrada={entry} | "
        f"teclado={info.get('keyboard', '-')} | anchor={info.get('anchor', '-')} | "
        f"chrome={info.get('chrome', '?')} | perfil_mb={'?' if profile_mb is None else f'{profile_mb:.0f}'} | "
        f"perfil_reiniciado={'?' if profile_reset is None else ('si' if profile_reset else 'no')} | "
        f"equipo={os.environ.get('COMPUTERNAME', '?')} | bot=conciliacion_activos"
    )

def _cdp_targets(port):
    import json
    import urllib.request
    opener = urllib.request.build_opener(urllib.request.ProxyHandler({}))
    with opener.open(f"http://127.0.0.1:{port}/json/list", timeout=5) as response:
        return json.loads(response.read().decode("utf-8"))

def _xpath_expression(xpath):
    import json
    return f"document.evaluate({json.dumps(xpath)}, document, null, 9, null).singleNodeValue"

CDP_KEY_CODES = {
    0x02: "Digit1", 0x03: "Digit2", 0x04: "Digit3", 0x05: "Digit4", 0x06: "Digit5", 0x07: "Digit6", 0x08: "Digit7",
    0x09: "Digit8", 0x0A: "Digit9", 0x0B: "Digit0", 0x0C: "Minus", 0x0D: "Equal",
    0x10: "KeyQ", 0x11: "KeyW", 0x12: "KeyE", 0x13: "KeyR", 0x14: "KeyT", 0x15: "KeyY", 0x16: "KeyU", 0x17: "KeyI",
    0x18: "KeyO", 0x19: "KeyP", 0x1A: "BracketLeft", 0x1B: "BracketRight",
    0x1E: "KeyA", 0x1F: "KeyS", 0x20: "KeyD", 0x21: "KeyF", 0x22: "KeyG", 0x23: "KeyH", 0x24: "KeyJ", 0x25: "KeyK",
    0x26: "KeyL", 0x27: "Semicolon", 0x28: "Quote", 0x29: "Backquote", 0x2B: "Backslash",
    0x2C: "KeyZ", 0x2D: "KeyX", 0x2E: "KeyC", 0x2F: "KeyV", 0x30: "KeyB", 0x31: "KeyN", 0x32: "KeyM",
    0x33: "Comma", 0x34: "Period", 0x35: "Slash", 0x39: "Space", 0x56: "IntlBackslash",
}

def _key_fields(char):
    import win32api
    result = win32api.VkKeyScan(char)
    if result == -1:
        return None
    vk = result & 0xFF
    state = (result >> 8) & 0xFF
    code = CDP_KEY_CODES.get(win32api.MapVirtualKey(vk, 0))
    if vk == 0xFF or code is None or state & 6:
        return None
    return {"vk": vk, "code": code, "shift": bool(state & 1)}

class CdpSession:
    def __init__(self, ws_url, pid=None):
        import websocket
        self.ws = websocket.create_connection(ws_url, timeout=15, suppress_origin=True, http_no_proxy=["127.0.0.1", "localhost"])
        self.call_id = 0
        self.context_id = None
        self.pid = pid
        self.last_point = None
        self.keyboard = "cdp_completo"

    def close(self):
        try:
            self.ws.close()
        except Exception:
            pass

    def send(self, method, params=None):
        import json
        self.call_id += 1
        call_id = self.call_id
        self.ws.send(json.dumps({"id": call_id, "method": method, "params": params or {}}))
        while True:
            message = json.loads(self.ws.recv())
            if message.get("id") != call_id:
                continue
            if "error" in message:
                raise RuntimeError(f"CDP {method}: {message['error'].get('message')}")
            return message.get("result", {})

    def evaluate(self, expression):
        last_error = None
        for attempt in range(3):
            try:
                if self.context_id is None:
                    frame_id = self.send("Page.getFrameTree")["frameTree"]["frame"]["id"]
                    self.context_id = self.send("Page.createIsolatedWorld", {"frameId": frame_id, "worldName": "bot_world"})["executionContextId"]
                result = self.send("Runtime.evaluate", {"expression": expression, "contextId": self.context_id, "returnByValue": True, "awaitPromise": True})
            except RuntimeError as e:
                last_error = e
                self.context_id = None
                time.sleep(0.5)
                continue
            if "exceptionDetails" in result:
                details = result["exceptionDetails"]
                raise RuntimeError(f"CDP Runtime.evaluate: {details.get('exception', {}).get('description') or details.get('text')}")
            return result["result"].get("value")
        raise last_error

    def wait_for(self, xpath, timeout=30):
        deadline = time.monotonic() + timeout
        while True:
            try:
                if self.evaluate(f"{_xpath_expression(xpath)} !== null"):
                    return
            except RuntimeError:
                pass
            if time.monotonic() > deadline:
                raise RuntimeError(f"No apareció el elemento '{xpath}' en {timeout}s.")
            time.sleep(0.5)

    def click_at(self, x, y, view_w, view_h):
        import random
        if CAPTCHA_CLICK_METHOD == "os":
            try:
                _os_move_click(self.pid, (x, y), view_w)
                self.last_point = (x, y)
                return "os"
            except Exception as e:
                logger.warning(f"No fue posible el clic con eventos del sistema, se usa el clic CDP: {str(e).strip().splitlines()[0] if str(e).strip() else type(e).__name__}")
        try:
            origin = self.last_point or (random.uniform(0.1, 0.9) * view_w, random.uniform(0.05, 0.5) * view_h)
            points = _bezier_points(origin, (x, y), view_w, view_h)
            _cdp_click(self, points)
            self.last_point = points[-1]
            return "cdp"
        except Exception as e:
            logger.warning(f"No fue posible el clic CDP: {str(e).strip().splitlines()[0] if str(e).strip() else type(e).__name__}")
        return None

    def select_all(self):
        key = {"key": "Control", "code": "ControlLeft", "windowsVirtualKeyCode": 17, "nativeVirtualKeyCode": 17}
        letter = {"key": "a", "code": "KeyA", "windowsVirtualKeyCode": 65, "nativeVirtualKeyCode": 65}
        self.send("Input.dispatchKeyEvent", {"type": "rawKeyDown", "modifiers": 2, **key})
        self.send("Input.dispatchKeyEvent", {"type": "rawKeyDown", "modifiers": 2, "commands": ["selectAll"], **letter})
        self.send("Input.dispatchKeyEvent", {"type": "keyUp", "modifiers": 2, **letter})
        self.send("Input.dispatchKeyEvent", {"type": "keyUp", "modifiers": 0, **key})

    def type_char(self, char):
        import random
        fields = _key_fields(char)
        base = {"key": char, "text": char, "unmodifiedText": char}
        shift = False
        if fields is None:
            self.keyboard = "cdp_simple"
        else:
            base.update({"code": fields["code"], "windowsVirtualKeyCode": fields["vk"], "nativeVirtualKeyCode": fields["vk"]})
            shift = fields["shift"]
        shift_key = {"key": "Shift", "code": "ShiftLeft", "windowsVirtualKeyCode": 16, "nativeVirtualKeyCode": 16}
        if shift:
            self.send("Input.dispatchKeyEvent", {"type": "rawKeyDown", "modifiers": 8, **shift_key})
            time.sleep(random.uniform(0.02, 0.06))
        modifiers = 8 if shift else 0
        self.send("Input.dispatchKeyEvent", {"type": "keyDown", "modifiers": modifiers, **base})
        up = {k: v for k, v in base.items() if k not in ("text", "unmodifiedText")}
        self.send("Input.dispatchKeyEvent", {"type": "keyUp", "modifiers": modifiers, **up})
        if shift:
            time.sleep(random.uniform(0.02, 0.06))
            self.send("Input.dispatchKeyEvent", {"type": "keyUp", "modifiers": 0, **shift_key})

    def type_text(self, xpath, text):
        import random
        self.wait_for(xpath)
        deadline = time.monotonic() + 30
        while time.monotonic() < deadline and self.evaluate("document.readyState") != "complete":
            time.sleep(0.3)
        for attempt in range(1, 4):
            left, top, width, height, view_w, view_h, current = self.evaluate(
                "(() => { const el = " + _xpath_expression(xpath) + "; el.scrollIntoView({block: 'center'}); const r = el.getBoundingClientRect(); "
                "return [r.left, r.top, r.width, r.height, window.innerWidth, window.innerHeight, (el.value || '').length]; })()"
            )
            if self.click_at(left + width * random.uniform(0.3, 0.7), top + height * random.uniform(0.3, 0.7), view_w, view_h) is None:
                self.evaluate("(() => { const el = " + _xpath_expression(xpath) + "; el.focus(); })()")
            time.sleep(random.uniform(0.2, 0.5))
            if attempt > 1 or current:
                self.select_all()
            for char in text:
                self.type_char(char)
                time.sleep(random.uniform(0.06, 0.18))
                if random.random() < 0.08:
                    time.sleep(random.uniform(0.3, 0.7))
            typed = self.evaluate(_xpath_expression(xpath) + ".value") or ""
            if typed == text:
                break
            if attempt == 3:
                raise RuntimeError(f"El campo {xpath} no quedó con el valor esperado tras 3 intentos.")
            logger.warning(f"El campo {xpath} quedó con {len(typed)} de {len(text)} caracteres; se vuelve a escribir (intento {attempt}/3)")
        time.sleep(random.uniform(0.4, 1.0))

def _cdp_anchor_center(port):
    for target in _cdp_targets(port):
        url = target.get("url", "")
        if target.get("type") == "iframe" and "recaptcha" in url and "anchor" in url:
            session = CdpSession(target["webSocketDebuggerUrl"])
            try:
                return session.evaluate("(() => { const r = document.getElementById('recaptcha-anchor').getBoundingClientRect(); return [r.left + r.width / 2, r.top + r.height / 2]; })()")
            finally:
                session.close()
    return None

def _cdp_captcha_state(session):
    return session.evaluate("(() => {" + CAPTCHA_STATE_JS + "})()")

def _chrome_process_tree(pid):
    import psutil
    tree = {pid}
    try:
        tree.update(child.pid for child in psutil.Process(pid).children(recursive=True))
    except psutil.Error:
        pass
    return tree

def _find_chrome_render_window(tree):
    import win32gui
    import win32process
    windows = []
    def collect(hwnd, _):
        if win32gui.IsWindowVisible(hwnd) and win32gui.GetClassName(hwnd) == "Chrome_WidgetWin_1" and win32process.GetWindowThreadProcessId(hwnd)[1] in tree:
            windows.append(hwnd)
        return True
    win32gui.EnumWindows(collect, None)
    for window in windows:
        children = []
        def collect_child(hwnd, _):
            if win32gui.IsWindowVisible(hwnd) and win32gui.GetClassName(hwnd) == "Chrome_RenderWidgetHostHWND":
                children.append(hwnd)
            return True
        win32gui.EnumChildWindows(window, collect_child, None)
        if children:
            return window, children[0]
    raise RuntimeError("No se encontró la ventana visible de Chrome.")

def _focus_chrome_window(window):
    import win32api
    import win32con
    import win32gui
    if win32gui.IsIconic(window):
        win32gui.ShowWindow(window, win32con.SW_RESTORE)
    if win32gui.GetForegroundWindow() == window:
        return
    win32api.keybd_event(win32con.VK_MENU, 0, 0, 0)
    try:
        win32gui.SetForegroundWindow(window)
    except Exception:
        pass
    finally:
        win32api.keybd_event(win32con.VK_MENU, 0, win32con.KEYEVENTF_KEYUP, 0)
    time.sleep(0.4)

def _bring_chrome_to_front(pid):
    window, _ = _find_chrome_render_window(_chrome_process_tree(pid))
    _focus_chrome_window(window)

def _os_move_click(pid, target, view_w):
    import ctypes
    import random
    import win32api
    import win32con
    import win32gui
    import win32process
    user32 = ctypes.windll.user32
    user32.SetThreadDpiAwarenessContext.argtypes = [ctypes.c_void_p]
    user32.SetThreadDpiAwarenessContext.restype = ctypes.c_void_p
    previous = user32.SetThreadDpiAwarenessContext(ctypes.c_void_p(-4))
    try:
        window, render = _find_chrome_render_window(_chrome_process_tree(pid))
        _focus_chrome_window(window)
        left, top, right, _ = win32gui.GetWindowRect(render)
        scale = (right - left) / view_w
        screen_target = (left + target[0] * scale, top + target[1] * scale)
        origin = win32api.GetCursorPos()
        virtual_left = win32api.GetSystemMetrics(win32con.SM_XVIRTUALSCREEN)
        virtual_top = win32api.GetSystemMetrics(win32con.SM_YVIRTUALSCREEN)
        virtual_w = win32api.GetSystemMetrics(win32con.SM_CXVIRTUALSCREEN)
        virtual_h = win32api.GetSystemMetrics(win32con.SM_CYVIRTUALSCREEN)
        relative_points = _bezier_points(
            (origin[0] - virtual_left, origin[1] - virtual_top),
            (screen_target[0] - virtual_left, screen_target[1] - virtual_top),
            virtual_w, virtual_h
        )
        screen_points = [(x + virtual_left, y + virtual_top) for x, y in relative_points]
        hit = win32gui.WindowFromPoint(screen_points[-1])
        hit_pid = win32process.GetWindowThreadProcessId(hit)[1] if hit else None
        if hit_pid not in _chrome_process_tree(pid):
            raise RuntimeError(f"El punto de clic {screen_points[-1]} no pertenece a Chrome (proceso {hit_pid}).")
        for point in screen_points:
            win32api.SetCursorPos(point)
            time.sleep(random.uniform(0.008, 0.025))
        time.sleep(random.uniform(0.15, 0.45))
        win32api.mouse_event(win32con.MOUSEEVENTF_LEFTDOWN, 0, 0, 0, 0)
        time.sleep(random.uniform(0.06, 0.14))
        win32api.mouse_event(win32con.MOUSEEVENTF_LEFTUP, 0, 0, 0, 0)
    finally:
        if previous:
            user32.SetThreadDpiAwarenessContext(ctypes.c_void_p(previous))

def _cdp_click(session, points):
    import random
    for x, y in points:
        session.send("Input.dispatchMouseEvent", {"type": "mouseMoved", "x": x, "y": y})
        time.sleep(random.uniform(0.008, 0.025))
    time.sleep(random.uniform(0.15, 0.45))
    x, y = points[-1]
    session.send("Input.dispatchMouseEvent", {"type": "mousePressed", "x": x, "y": y, "button": "left", "buttons": 1, "clickCount": 1})
    time.sleep(random.uniform(0.06, 0.14))
    session.send("Input.dispatchMouseEvent", {"type": "mouseReleased", "x": x, "y": y, "button": "left", "buttons": 0, "clickCount": 1})

def _solve_captcha_without_driver(session, port, iframe_xpath, info, timeout=CAPTCHA_TIMEOUT):
    import random
    import types
    holder = types.SimpleNamespace(_bot_launch_info=info)
    session.wait_for(iframe_xpath)
    time.sleep(random.uniform(0.8, 1.6))
    session.evaluate("(() => { const el = " + _xpath_expression(iframe_xpath) + "; el.scrollIntoView({block: 'center'}); })()")
    time.sleep(0.4)
    view_w, view_h, frame_left, frame_top = session.evaluate(
        "(() => { const r = " + _xpath_expression(iframe_xpath) + ".getBoundingClientRect(); return [window.innerWidth, window.innerHeight, r.left, r.top]; })()"
    )
    anchor = None
    try:
        anchor = _cdp_anchor_center(port)
    except Exception as e:
        logger.warning(f"No fue posible leer la posición de la casilla del CAPTCHA, se usa el desplazamiento fijo: {str(e).strip().splitlines()[0] if str(e).strip() else type(e).__name__}")
    if anchor is None:
        anchor = RECAPTCHA_ANCHOR_OFFSET
        info["anchor"] = "fijo"
    else:
        info["anchor"] = f"leido {round(anchor[0])},{round(anchor[1])}"
    info["keyboard"] = session.keyboard
    entry = session.click_at(frame_left + anchor[0] + random.uniform(-4, 4), frame_top + anchor[1] + random.uniform(-4, 4), view_w, view_h)
    if entry is None:
        raise RuntimeError("No fue posible hacer clic en la casilla del CAPTCHA.")
    click_time = time.monotonic()
    deadline = click_time + CAPTCHA_DECISION_SECONDS
    state = "pending"
    while time.monotonic() < deadline:
        state = _cdp_captcha_state(session)
        if state != "pending":
            break
        time.sleep(0.5)
    decision_s = time.monotonic() - click_time
    result = "sin_reto" if state == "solved" else ("reto_imagenes" if state == "challenge" else "sin_decision")
    logger.info(_captcha_decision_line(holder, result, decision_s, entry))
    if state == "solved":
        logger.info("CAPTCHA aprobado sin reto.")
        logger.info(_captcha_result_line(holder, "sin_reto", "auto", decision_s, None, entry))
        return
    logger.warning(f"CAPTCHA no aprobado automáticamente (estado: {state}); esperando a que el usuario lo resuelva (máx. {timeout // 60} min)...")
    alert = FloatingAlert(message="Resuelve el CAPTCHA en el navegador. El proceso continuará solo al terminar.")
    alert_start = time.monotonic()
    wait_state = {"logged": alert_start}
    def is_solved():
        try:
            current = _cdp_captcha_state(session)
        except Exception:
            current = "error"
        now = time.monotonic()
        if now - wait_state["logged"] >= 60:
            wait_state["logged"] = now
            logger.info(f"CAPTCHA_ESPERA | s={now - alert_start:.0f} | estado={current}")
        return current == "solved"
    try:
        if not alert.show(timeout=timeout, until=is_solved):
            logger.error(_captcha_result_line(holder, result, "timeout", decision_s, time.monotonic() - alert_start, entry))
            raise TimeoutError(f"El CAPTCHA no fue resuelto en {timeout // 60} minutos.")
    finally:
        alert.close()
    user_s = time.monotonic() - alert_start
    logger.info("CAPTCHA resuelto por el usuario.")
    logger.info(_captcha_result_line(holder, result, "usuario", decision_s, user_s, entry))

def solve_captcha(driver, iframe_locator: ElementLocator, timeout=CAPTCHA_TIMEOUT):
    import time
    import random
    """Marca el checkbox del reCAPTCHA. Solo si Google muestra el reto de imágenes se avisa al usuario, y el proceso
    continúa solo apenas queda resuelto (ya no hace falta pulsar Continuar)."""
    captcha_iframe = interact_with_element(driver, iframe_locator)
    time.sleep(random.uniform(0.8, 1.6))
    entry = "directa"
    if HUMAN_INPUT:
        try:
            _human_move_and_click(driver, captcha_iframe)
            entry = "humana"
        except Exception as e:
            logger.warning(f"No fue posible el clic humano en el CAPTCHA, se usa el clic directo: {str(e).strip().splitlines()[0] if str(e).strip() else type(e).__name__}")
            driver.switch_to.default_content()
    if entry == "directa":
        driver.switch_to.frame(captcha_iframe)
        try:
            interact_with_element(driver, ElementLocator("id", "recaptcha-anchor"), InteractionOptions(click=True))
        finally:
            driver.switch_to.default_content()
    click_time = time.monotonic()
    deadline = click_time + CAPTCHA_DECISION_SECONDS
    state = "pending"
    while time.monotonic() < deadline:
        state = captcha_state(driver)
        if state != "pending":
            break
        time.sleep(0.5)
    decision_s = time.monotonic() - click_time
    decision_result = "sin_reto" if state == "solved" else ("reto_imagenes" if state == "challenge" else "sin_decision")
    logger.info(_captcha_decision_line(driver, decision_result, decision_s, entry))
    if state == "solved":
        logger.info("CAPTCHA aprobado sin reto.")
        logger.info(_captcha_result_line(driver, "sin_reto", "auto", decision_s, None, entry))
        return
    result = "reto_imagenes" if state == "challenge" else "sin_decision"
    logger.warning(f"CAPTCHA no aprobado automáticamente (estado: {state}); esperando a que el usuario lo resuelva (máx. {timeout // 60} min)...")
    alert = FloatingAlert(message="Resuelve el CAPTCHA en el navegador. El proceso continuará solo al terminar.")
    alert_start = time.monotonic()
    try:
        if not alert.show(timeout=timeout, until=lambda: captcha_state(driver) == "solved"):
            logger.error(_captcha_result_line(driver, result, "timeout", decision_s, time.monotonic() - alert_start, entry))
            raise TimeoutError(f"El CAPTCHA no fue resuelto en {timeout // 60} minutos.")
    finally:
        alert.close()
    user_s = time.monotonic() - alert_start
    logger.info("CAPTCHA resuelto por el usuario.")
    logger.info(_captcha_result_line(driver, result, "usuario", decision_s, user_s, entry))

def login_without_driver(url, profile, user_xpath, password_xpath, captcha_iframe_xpath, login_button_xpath, user, password, zoom_percentage=80):
    import selenium
    import undetected_chromedriver as uc
    driver = None
    sessions = []
    success = False
    try:
        logger.info("Iniciando navegador sin driver...")
        chrome_path, chrome_version = find_chrome()
        major = int(chrome_version.split(".")[0])
        driver_path = get_chromedriver(major)
        size_mb = _prepare_profile(profile)
        profile_reset = _prepare_profile.was_reset
        _kill_profile_orphans(profile)
        port = _free_port()
        process = _launch_plain_chrome(chrome_path, profile, port, zoom_percentage, url, minimal_args=True)
        logger.info(f"Abriendo: {url}")
        deadline = time.monotonic() + 30
        target = None
        while target is None:
            try:
                target = next((t for t in _cdp_targets(port) if t.get("type") == "page" and t.get("url", "").startswith("http") and t.get("webSocketDebuggerUrl")), None)
            except Exception:
                target = None
            if target is None:
                if time.monotonic() > deadline:
                    raise RuntimeError(f"No fue posible leer la pestaña de Chrome en el puerto {port}.")
                time.sleep(0.5)
        session = CdpSession(target["webSocketDebuggerUrl"], process.pid)
        sessions.append(session)
        logger.info("Ingresando credenciales del sistema de casos y resolviendo CAPTCHA sin driver...")
        time.sleep(2.5)
        if CAPTCHA_CLICK_METHOD == "os":
            try:
                _bring_chrome_to_front(process.pid)
            except Exception as e:
                logger.warning(f"No fue posible traer Chrome al frente: {str(e).strip().splitlines()[0] if str(e).strip() else type(e).__name__}")
        fingerprint = session.evaluate("[window.devicePixelRatio, screen.width, screen.height, window.innerWidth, window.innerHeight, navigator.language, navigator.languages.join(','), navigator.platform, navigator.hardwareConcurrency, navigator.webdriver]")
        logger.info(
            f"HUELLA_NAVEGADOR | dpr={fingerprint[0]} | pantalla={fingerprint[1]}x{fingerprint[2]} | ventana={fingerprint[3]}x{fingerprint[4]} | "
            f"idioma={fingerprint[5]} | idiomas={fingerprint[6]} | plataforma={fingerprint[7]} | nucleos={fingerprint[8]} | "
            f"webdriver={str(fingerprint[9]).lower()} | args=minimos"
        )
        session.type_text(user_xpath, user)
        session.type_text(password_xpath, password)
        info ={"mode": "sin_driver", "chrome": chrome_version, "profile_mb": size_mb, "profile_reset": profile_reset, "webdriver": None}
        _solve_captcha_without_driver(session, port, captcha_iframe_xpath, info)
        session.evaluate(_xpath_expression(login_button_xpath) + ".click()")
        deadline = time.monotonic() + LOGIN_TIMEOUT
        while True:
            current_url = next((t.get("url", "") for t in _cdp_targets(port) if t.get("id") == target["id"]), "")
            if current_url and "/account" not in current_url.lower():
                break
            if time.monotonic() > deadline:
                raise TimeoutError(f"El sistema de casos no completó el inicio de sesión en {LOGIN_TIMEOUT}s (¿credenciales o CAPTCHA inválidos?).")
            time.sleep(0.5)
        for opened in sessions:
            opened.close()
        sessions.clear()
        driver = _connect_driver(driver_path, port, process)
        driver._bot_job = _kill_on_close_job(driver.browser_pid, driver.service.process.pid)
        logger.info(f"Navegador listo | Chrome {chrome_version} | {chrome_path} | perfil {profile.name} ({size_mb:.0f} MB) | modo sin_driver | uc {uc.__version__} | selenium {selenium.__version__}")
        for handle in driver.window_handles:
            if handle != driver.current_window_handle:
                driver.switch_to.window(handle)
                driver.close()
        driver.switch_to.window(driver.window_handles[0])
        driver.maximize_window()
        try:
            webdriver_flag = driver.execute_script("return navigator.webdriver")
        except Exception:
            webdriver_flag = None
        driver._bot_launch_info = {
            "mode": "sin_driver", "chrome": chrome_version, "profile_mb": size_mb,
            "profile_reset": profile_reset, "webdriver": webdriver_flag,
        }
        logger.info(f"Navegador en modo sin_driver | webdriver {webdriver_flag}")
        success = True
        return driver
    finally:
        for opened in sessions:
            opened.close()
        if not success:
            if driver is not None:
                close_driver(driver)
            else:
                _kill_profile_orphans(profile)

def open_bpm_module(driver):
    interact_with_element(driver, ElementLocator('xpath', MODULO_BUTTON), InteractionOptions(click=True))
    interact_with_element(driver, ElementLocator('xpath', BPM_BUTTON), InteractionOptions(click=True))
    logger.info("Sesión iniciada en el sistema de casos (módulo BPM).")

def login_case(driver):
    _fill_login_field(driver, ElementLocator("xpath", USER_INPUT), config['BOT']['CASE']['USER'])
    _fill_login_field(driver, ElementLocator("xpath", PASSWORD_INPUT), config['BOT']['CASE']['PASSWORD'])
    solve_captcha(driver, ElementLocator("xpath", CAPTCHA_IFRAME))
    interact_with_element(driver, ElementLocator('xpath', LOGIN_BUTTON), InteractionOptions(click=True))
    open_bpm_module(driver)

def open_case_session():
    '''
    Abre el navegador e inicia sesión en el sistema de casos con hasta LOGIN_ATTEMPTS intentos: si el CAPTCHA no se aprueba (o el
    inicio de sesión falla por otra razón) cierra el navegador y lo intenta de nuevo con uno nuevo, sin detener el flujo.
    Retorna el driver con la sesión iniciada; si se agotan los intentos lanza CaseLoginError.
    '''
    last_error = None
    profile = BROWSER_DATA_PATH / "perfil"
    for attempt in range(1, LOGIN_ATTEMPTS + 1):
        driver = None
        try:
            if LOGIN_WITHOUT_DRIVER:
                try:
                    driver = login_without_driver(
                        URL, profile, USER_INPUT, PASSWORD_INPUT, CAPTCHA_IFRAME, LOGIN_BUTTON,
                        config['BOT']['CASE']['USER'], config['BOT']['CASE']['PASSWORD']
                    )
                    open_bpm_module(driver)
                except TimeoutError:
                    raise
                except Exception as e:
                    logger.warning(f"No fue posible iniciar sesión sin driver, se usa el flujo con driver: {str(e).strip().splitlines()[0] if str(e).strip() else type(e).__name__}")
                    close_driver(driver)
                    _kill_profile_orphans(profile)
                    driver = None
            if driver is None:
                driver = open_driver(URL)
                if driver is None:
                    raise RuntimeError("No fue posible iniciar el navegador.")
                login_case(driver)
            if attempt > 1:
                logger.info(f"Inicio de sesión en el sistema de casos exitoso en el intento {attempt} de {LOGIN_ATTEMPTS}.")
            return driver
        except Exception as e:
            last_error = e
            logger.warning(f"Falló el inicio de sesión en el sistema de casos (intento {attempt} de {LOGIN_ATTEMPTS}): {short_error(e)}")
            close_driver(driver)
    raise CaseLoginError(f"No fue posible iniciar sesión en el sistema de casos (CAPTCHA) después de {LOGIN_ATTEMPTS} intentos; último error: {short_error(last_error)}")

@dataclass
class SesionCase:
    http: object        # requests.Session con las cookies de la sesión iniciada en el navegador
    id_proceso: str     # ID del proceso CAUSACIONES en el sistema de casos

def case_json(http, metodo, ruta, **kwargs):
    """Llama un servicio del sistema de casos y retorna su JSON. Si responde otra cosa (p. ej. la página de inicio de sesión porque
    la sesión venció) lanza un error claro en vez de un error de lectura."""
    respuesta = http.request(metodo, CASE_BASE_URL + ruta, timeout=HTTP_TIMEOUT, allow_redirects=False, **kwargs)
    if respuesta.status_code != 200 or "json" not in respuesta.headers.get("Content-Type", "").lower():
        raise RuntimeError(f"El sistema de casos respondió HTTP {respuesta.status_code} ({respuesta.headers.get('Content-Type') or 'sin tipo'}) en {ruta}; ¿la sesión venció?")
    return respuesta.json()

def abrir_sesion_case_http():
    '''
    Inicia sesión en el sistema de casos con el navegador (usuario, clave y CAPTCHA, con los reintentos de open_case_session), copia
    sus cookies a una sesión HTTP y cierra el navegador. Retorna una SesionCase con el ID del proceso CAUSACIONES.
    '''
    import requests
    driver = open_case_session()
    try:
        http = requests.Session()
        http.headers.update({"User-Agent": driver.execute_script("return navigator.userAgent"), "X-Requested-With": "XMLHttpRequest", "Referer": REFERER_CONSULTA})
        for cookie in driver.get_cookies():
            http.cookies.set(cookie["name"], cookie["value"], domain=cookie.get("domain"), path=cookie.get("path"))
    finally:
        close_driver(driver)
    procesos = case_json(http, "GET", API_PROCESOS)
    id_proceso = next((p.get("ID") for p in procesos if str(p.get("Nombre", "")).strip().upper() == PROCESO_CAUSACIONES), None)
    if id_proceso is None:
        raise RuntimeError(f"El usuario del sistema de casos no tiene el proceso {PROCESO_CAUSACIONES} (procesos: {[p.get('Nombre') for p in procesos]}).")
    logger.info(f"Sesión HTTP del sistema de casos lista (proceso {PROCESO_CAUSACIONES}: {id_proceso}).")
    return SesionCase(http, id_proceso)

def download_pdf(sesion, id_documento):
    """Descarga el archivo de un documento del caso (el mismo que muestra 'ver documento')."""
    respuesta = sesion.http.get(CASE_BASE_URL + API_DOCUMENTO, params={"id": id_documento, "op": 0}, timeout=PDF_DOWNLOAD_TIMEOUT, allow_redirects=False)
    if respuesta.status_code != 200:
        raise RuntimeError(f"No fue posible descargar el PDF. HTTP {respuesta.status_code}")
    if b"%PDF" not in respuesta.content[:1024]:
        raise RuntimeError("La respuesta descargada no es un PDF (¿la sesión del sistema de casos venció?).")
    return respuesta.content

def extract_pdf_text(pdf_bytes):
    import io
    import re
    import pdfplumber
    with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
        texto = "\n".join(page.extract_text() or "" for page in pdf.pages)
    # Caracteres de control que Excel no acepta en una celda
    return re.sub(r"[\x00-\x08\x0B\x0C\x0E-\x1F]", "", texto).strip()

def normalizar_referencia(valor):
    """Número de factura solo con letras y números en mayúscula: 'P-10001' y 'P10001' son la misma factura."""
    import re
    return re.sub(r"[^0-9A-Z]", "", str(valor or "").upper())

def buscar_casos(sesion, referencia, documento):
    '''
    Casos de CAUSACIONES de una factura, buscados por los campos en bandeja (como la Consulta de Casos). La búsqueda de
    el sistema de casos es parcial (con "AB22" también trae "AB229"), así que solo se dejan los casos con la misma orden de compra y
    el mismo número de factura, comparado sin guiones, puntos ni espacios. Si no hay ninguno, se busca solo por la orden
    de compra: en SAP la referencia puede estar escrita distinto ("P-10001" en SAP, "P10001" en el sistema de casos).
    '''
    documento = str(documento)
    buscada = normalizar_referencia(referencia)
    def consultar(**campos):
        filtro = {"IdsProceso": [sesion.id_proceso], "Opcion": 2, "Valor": "", **{f"C{i}": "" for i in range(1, 16)}, **campos}
        casos = case_json(sesion.http, "POST", API_BUSCAR_CASOS, data={"d": json.dumps(filtro, ensure_ascii=False, separators=(",", ":")), "ido": sesion.id_proceso, "rpt": 1})
        return [c for c in casos if str(c.get(CAMPO_DOCUMENTO) or "").strip() == documento and normalizar_referencia(c.get(CAMPO_REFERENCIA)) == buscada]
    return consultar(**{CAMPO_REFERENCIA: referencia, CAMPO_DOCUMENTO: documento}) or consultar(**{CAMPO_DOCUMENTO: documento})

def consultar_factura(sesion, referencia, documento):
    """Busca el caso de CAUSACIONES de la factura (buscar_casos) y extrae el texto del PDF de la FACTURA DE COMPRA. Si hay
    varios casos usa el primero que tenga la factura cargada. Retorna (estado, texto)."""
    casos = buscar_casos(sesion, referencia, documento)
    if not casos:
        return ESTADO_CASO_NO_ENCONTRADO, None
    hay_documentos = False
    for caso in casos:
        detalle = case_json(sesion.http, "GET", API_CASO, params={"idp": sesion.id_proceso, "id": caso["ID"], "rpt": 1})
        documentos = detalle.get("Docs") or []
        hay_documentos = hay_documentos or bool(documentos)
        # Los tipos de documento sin archivo cargado vienen con Ext vacío
        factura = next((d for d in documentos if str(d.get("Nombre", "")).strip().upper() == DOCUMENTO_FACTURA and d.get("Ext")), None)
        if factura is None:
            continue
        if str(factura["Ext"]).strip().lower() != ".pdf":
            return ESTADO_PDF_NO_DETECTADO, None
        texto = extract_pdf_text(download_pdf(sesion, factura["ID"]))
        if not texto:
            return ESTADO_PDF_SIN_TEXTO, None
        return ESTADO_OK, texto
    return (ESTADO_SIN_FACTURA if hay_documentos else ESTADO_SIN_DOCUMENTOS), None

def cell_text(value):
    """Texto de una celda (las referencias numéricas pueden venir como 15602.0)."""
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    return str(value).strip()

def cell_int(value):
    """Entero de una celda (el documento de compras puede venir como 4500000001, 4500000001.0 o texto); None si no hay."""
    if value is None or str(value).strip() == "":
        return None
    try:
        return int(float(str(value).strip()))
    except (TypeError, ValueError):
        return None

def save_workbook(wb, path, attempts=5, wait=3):
    """Guarda primero en un temporal y luego reemplaza el archivo: si el bot se detiene a mitad del guardado, el Excel
    anterior queda intacto en vez de corrupto."""
    temp_path = path + ".tmp"
    for attempt in range(1, attempts + 1):
        try:
            wb.save(temp_path)
            os.replace(temp_path, path)
            return
        except PermissionError:
            if attempt == attempts:
                if os.path.exists(temp_path):
                    os.remove(temp_path)
                raise
            logger.warning(f"No se pudo guardar {os.path.basename(path)} (¿está abierto en Excel?); reintento {attempt}/{attempts} en {wait} segundos...")
            time.sleep(wait)

def fit_table(ws):
    """Ajusta la tabla de Excel (la crea format_table en main.py) para que incluya las columnas del sistema de casos. Se recrea con
    el mismo nombre y estilo: si solo se cambia el rango, las columnas internas y el autofiltro de la tabla quedan
    desfasados y Excel pide reparar el archivo."""
    from openpyxl.utils import get_column_letter
    from openpyxl.worksheet.table import Table, TableStyleInfo
    if ws.max_row < 2:
        return
    ref = f"A1:{get_column_letter(ws.max_column)}{ws.max_row}"
    table_name = f"Tabla_{ws.title.replace(' ', '_')}"
    style = TableStyleInfo(name="TableStyleLight13", showFirstColumn=False, showLastColumn=False, showRowStripes=True, showColumnStripes=True)
    for name in list(ws.tables.keys()):
        table = ws.tables[name]
        if table.ref == ref:
            return
        table_name = table.displayName
        style = table.tableStyleInfo or style
        del ws.tables[name]
    table = Table(displayName=table_name, ref=ref)
    table.tableStyleInfo = style
    ws.add_table(table)

def prepare_workbook(path):
    """Abre el archivo generado por SAP y se asegura de que tenga las columnas del sistema de casos (sin duplicarlas si el script
    se ejecuta varias veces). Retorna (wb, ws, {nombre_columna: número_columna})."""
    from openpyxl import load_workbook
    from openpyxl.utils import get_column_letter
    wb = load_workbook(path)
    ws = wb.active
    columnas = {cell.value: cell.column for cell in ws[1] if cell.value is not None}
    faltantes = [c for c in ("Referencia", "Documento compras") if c not in columnas]
    if faltantes:
        raise KeyError(f"El archivo {os.path.basename(path)} no tiene las columnas requeridas: {faltantes}")
    for nombre, ancho in ((COLUMNA_ESTADO_CASE, 45), (COLUMNA_TEXTO, 60)):
        if nombre not in columnas:
            columna = ws.max_column + 1
            ws.cell(row=1, column=columna, value=nombre)
            ws.column_dimensions[get_column_letter(columna)].width = ancho
            columnas[nombre] = columna
    fit_table(ws)
    return wb, ws, columnas

def texto_para_excel(texto):
    if not texto:
        return None
    if len(texto) <= EXCEL_CELL_MAX_CHARS:
        return texto
    marca = "\n[... texto truncado por el límite de Excel; el archivo .md tiene el texto completo ...]"
    return texto[:EXCEL_CELL_MAX_CHARS - len(marca)] + marca

def factura_key(valor_referencia, valor_documento):
    """(referencia sin espacios, documento compras) de una fila, o None si le falta alguno de los dos."""
    referencia = cell_text(valor_referencia).replace(" ", "")
    documento = cell_int(valor_documento)
    if not referencia or documento is None:
        return None
    return referencia, documento

def long_text_key(referencia, documento):
    return f"{documento}|{referencia}"

def load_long_texts():
    if not os.path.isfile(ARCHIVO_TEXTOS_LARGOS):
        return {}
    with open(ARCHIVO_TEXTOS_LARGOS, encoding="utf-8") as file:
        return json.load(file)

def save_long_texts(textos):
    temp_path = ARCHIVO_TEXTOS_LARGOS + ".tmp"
    with open(temp_path, "w", encoding="utf-8") as file:
        json.dump(textos, file, ensure_ascii=False)
    os.replace(temp_path, ARCHIVO_TEXTOS_LARGOS)

def short_error(e):
    mensaje = str(e).strip()
    return mensaje.splitlines()[0][:200] if mensaje else type(e).__name__

def get_factura():
    """Recorre el archivo generado por el proceso de SAP, busca en el sistema de casos la factura de cada par (referencia, documento
    compras) y guarda el resultado en las columnas 'Estado el sistema de casos' y 'Texto Extraído'. Las filas repetidas (varios RE-L
    o indicadores FB03 del mismo documento) se consultan una sola vez. Retorna True si todas las facturas se consultaron
    sin error (los WARNING son resultados normales) y False si no; si el CAPTCHA no se aprueba en ningún intento lanza
    CaseLoginError."""
    sesion = None
    try:
        if not os.path.isfile(ARCHIVO_DOCUMENTOS_A_ITERAR):
            logger.error(f"No existe el archivo generado por el proceso de SAP: {ARCHIVO_DOCUMENTOS_A_ITERAR}. Ejecute primero main.py.")
            return False
        logger.info(f"Archivo base: {ARCHIVO_DOCUMENTOS_A_ITERAR}")
        wb, ws, columnas = prepare_workbook(ARCHIVO_DOCUMENTOS_A_ITERAR)
        col_estado = columnas[COLUMNA_ESTADO_CASE]
        col_texto = columnas[COLUMNA_TEXTO]

        pendientes = {}
        omitidas = ya_procesadas = 0
        for fila in range(2, ws.max_row + 1):
            clave = factura_key(ws.cell(row=fila, column=columnas["Referencia"]).value, ws.cell(row=fila, column=columnas["Documento compras"]).value)
            if clave is None:
                ws.cell(row=fila, column=col_estado, value=ESTADO_OMITIDO)
                omitidas += 1
                continue
            if not REPROCESS_ALL and str(ws.cell(row=fila, column=col_estado).value or "").startswith("OK"):
                ya_procesadas += 1
                continue
            pendientes.setdefault(clave, []).append(fila)
        save_workbook(wb, ARCHIVO_DOCUMENTOS_A_ITERAR)
        filas_pendientes = sum(len(filas) for filas in pendientes.values())
        logger.info(f"Filas: {ws.max_row - 1} | omitidas (sin referencia o documento compras): {omitidas} | ya procesadas: {ya_procesadas} | por consultar: {filas_pendientes} ({len(pendientes)} facturas distintas)")
        if not pendientes:
            logger.info("No hay facturas pendientes por consultar en el sistema de casos.")
            return True
        textos_largos = load_long_texts()

        logger.info(f"Iniciando extracción de información en case...")
        if EXPORT_MARKDOWN:
            logger.info(f"El archivo markdown se actualiza después de cada factura: {ARCHIVO_MARKDOWN}")
        sesion = abrir_sesion_case_http()

        resumen = {}
        errores_consecutivos = 0
        for n, ((referencia, documento), filas) in enumerate(pendientes.items(), start=1):
            detalle = f"[{n}/{len(pendientes)}] Documento compras {documento} | Referencia {referencia} | fila(s) {', '.join(map(str, filas))}"
            error = None
            try:
                estado, texto = consultar_factura(sesion, referencia, documento)
                errores_consecutivos = 0
            except Exception as e:
                error = e
                errores_consecutivos += 1
                estado, texto = f"ERROR: {short_error(e)}", None
                logger.error(f"{detalle}: ocurrió un error al consultar la factura en el sistema de casos:\n\n {str(e)} \n\n", exc_info=True)

            for fila in filas:
                ws.cell(row=fila, column=col_estado, value=estado)
                if error is None:
                    ws.cell(row=fila, column=col_texto, value=texto_para_excel(texto))
            save_workbook(wb, ARCHIVO_DOCUMENTOS_A_ITERAR)
            clave_texto = long_text_key(referencia, documento)
            if texto and len(texto) > EXCEL_CELL_MAX_CHARS:
                textos_largos[clave_texto] = texto
                save_long_texts(textos_largos)
            elif error is None and textos_largos.pop(clave_texto, None) is not None:
                save_long_texts(textos_largos)
            if EXPORT_MARKDOWN:
                export_markdown(ws, quiet=True)
            clave_resumen = "ERROR" if error is not None else estado
            resumen[clave_resumen] = resumen.get(clave_resumen, 0) + 1
            if estado == ESTADO_OK:
                logger.info(f"{detalle}: {estado} ({len(texto)} caracteres)")
            elif error is None:
                logger.warning(f"{detalle}: {estado}")

            if errores_consecutivos >= MAX_CONSECUTIVE_ERRORS:
                logger.error(f"Se presentaron {errores_consecutivos} errores seguidos (¿sesión del sistema de casos vencida o cambiaron sus servicios?); se detiene la extracción. Las facturas que faltan se consultan al ejecutar de nuevo.")
                break

        logger.info(f"Extracción en el sistema de casos finalizada. Facturas consultadas por estado: {resumen}")
        if resumen.get("ERROR", 0):
            logger.error(f"{resumen['ERROR']} factura(s) quedaron con error en el sistema de casos (o la extracción se detuvo antes de terminar); al ejecutar de nuevo se continúa con esas filas.")
            return False
        return True
    except CaseLoginError:
        raise
    except Exception as e:
        logger.error(f"Ocurrió un error al obtener la informacion de la factura en case;\n\n {str(e)} \n\n", exc_info=True)
        return False
    finally:
        if sesion is not None:
            sesion.http.close()

def md_cell(value):
    """Valor de una celda listo para una tabla markdown: escapa los caracteres que romperían la tabla y convierte los
    saltos de línea en <br>."""
    import html
    if value is None:
        return ""
    if isinstance(value, datetime):
        value = value.strftime("%Y-%m-%d") if value.time() == datetime.min.time() else value.strftime("%Y-%m-%d %H:%M:%S")
    elif isinstance(value, date):
        value = value.strftime("%Y-%m-%d")
    elif isinstance(value, float) and value.is_integer():
        value = int(value)
    texto = str(value).replace("\r\n", "\n").replace("\r", "\n").strip()
    texto = html.escape(texto.replace("\\", "\\\\"), quote=False).replace("|", "\\|")
    return texto.replace("\n", "<br>")

def export_markdown(ws=None, quiet=False):
    """Genera el archivo final en markdown: una sola tabla con todas las columnas del archivo de documentos procesados
    (incluido el texto de la factura, completo aunque no haya cabido en la celda de Excel). get_factura lo llama después
    de cada factura con la hoja que tiene en memoria (ws), así el .md siempre tiene lo extraído hasta ese momento aunque
    el bot falle o lo detengan; sin ws lo arma desde el Excel guardado. Retorna la ruta del archivo, o None si falló."""
    from openpyxl import load_workbook
    wb = None
    try:
        if ws is None:
            if not os.path.isfile(ARCHIVO_DOCUMENTOS_A_ITERAR):
                logger.error(f"No existe el archivo {ARCHIVO_DOCUMENTOS_A_ITERAR}; no se genera el markdown.")
                return None
            wb = load_workbook(ARCHIVO_DOCUMENTOS_A_ITERAR, read_only=True)
            ws = wb.active
        if not quiet:
            logger.info("Generando el archivo final en markdown...")
        textos_largos = load_long_texts()
        filas = ws.iter_rows(values_only=True)
        encabezados = list(next(filas, ()))
        while encabezados and encabezados[-1] is None:
            encabezados.pop()
        n_columnas = len(encabezados)
        idx_texto = encabezados.index(COLUMNA_TEXTO) if COLUMNA_TEXTO in encabezados else None
        idx_estado = encabezados.index(COLUMNA_ESTADO_CASE) if COLUMNA_ESTADO_CASE in encabezados else None
        idx_referencia = encabezados.index("Referencia") if "Referencia" in encabezados else None
        idx_documento = encabezados.index("Documento compras") if "Documento compras" in encabezados else None
        lineas = []
        estados = {}
        for valores in filas:
            valores = (list(valores) + [None] * n_columnas)[:n_columnas]
            if all(v is None or str(v).strip() == "" for v in valores):
                continue
            if textos_largos and None not in (idx_texto, idx_referencia, idx_documento) and valores[idx_texto]:
                clave = factura_key(valores[idx_referencia], valores[idx_documento])
                if clave is not None and long_text_key(*clave) in textos_largos:
                    valores[idx_texto] = textos_largos[long_text_key(*clave)]
            if idx_estado is not None:
                estado = cell_text(valores[idx_estado]) or "Sin consultar"
                estados[estado] = estados.get(estado, 0) + 1
            lineas.append("| " + " | ".join(md_cell(v) for v in valores) + " |")

        sin_consultar = estados.get("Sin consultar", 0) if idx_estado is not None else len(lineas)
        con_error = sum(v for k, v in estados.items() if k.startswith("ERROR"))
        if sin_consultar or con_error:
            partes = [f"{n} fila(s) {texto}" for n, texto in ((sin_consultar, "sin consultar"), (con_error, "con error")) if n]
            proceso = f"Incompleto: {' y '.join(partes)} en el sistema de casos. Al ejecutar de nuevo el bot continúa con esas filas."
        else:
            proceso = "Completo: todas las filas con referencia y documento compras fueron consultadas en el sistema de casos."
        contenido = [
            "# Conciliación facturas activos fijos - Documentos procesados",
            "",
            f"- **Última actualización:** {datetime.now().strftime('%d/%m/%Y %I:%M:%S %p')}",
            f"- **Proceso:** {proceso}",
            f"- **Archivo base:** {os.path.basename(ARCHIVO_DOCUMENTOS_A_ITERAR)}",
            f"- **Filas:** {len(lineas)}",
        ]
        if estados:
            contenido.append(f"- **{COLUMNA_ESTADO_CASE}:** " + "; ".join(f"{md_cell(k)} ({v})" for k, v in sorted(estados.items())))
        contenido += [
            "",
            "| " + " | ".join(md_cell(h) for h in encabezados) + " |",
            "| " + " | ".join("---" for _ in encabezados) + " |",
            *lineas,
            "",
        ]
        temp_path = ARCHIVO_MARKDOWN + ".tmp"
        with open(temp_path, "w", encoding="utf-8", newline="\n") as file:
            file.write("\n".join(contenido))
        os.replace(temp_path, ARCHIVO_MARKDOWN)
        if not quiet:
            logger.info(f"Archivo markdown generado: {ARCHIVO_MARKDOWN} ({len(lineas)} filas) | {proceso}")
        return ARCHIVO_MARKDOWN
    except Exception as e:
        logger.error(f"Ocurrió un error al generar el archivo markdown:\n\n {str(e)} \n\n", exc_info=True)
        return None
    finally:
        if wb is not None:
            wb.close()

def apply_arguments():
    '''
    Permite sobrescribir las configuraciones desde la línea de comandos, como lo hace el orquestador de bots
    (p. ej. --get-factura --export-markdown o --no-get-factura).
    Sin argumentos se usan los valores definidos en CONFIGURACIONES.
    '''
    import argparse
    parser = argparse.ArgumentParser()
    for name in ("GET_FACTURA", "EXPORT_MARKDOWN", "REPROCESS_ALL"):
        parser.add_argument(f"--{name.lower().replace('_', '-')}", dest=name, action=argparse.BooleanOptionalAction, default=globals()[name])
    globals().update(vars(parser.parse_args()))

# ---LOGGER Y CREDENCIALES---------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------

with open(CREDENTIALS_FILE_PATH) as file:
    config = json.load(file)
try:
    logger = setup_logging(os.path.join(LOGS_FOLDER_PATH, LOGS_SUBFOLDER), name="Conciliación facturas activos fijos - el sistema de casos")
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

        if GET_FACTURA:
            if not get_factura():
                exit_code = 1

        if EXPORT_MARKDOWN:
            if export_markdown() is None:
                exit_code = 1

    except CaseLoginError as e:
        logger.error(f"{e}. Se detiene el proceso: se debe relanzar con intervención del usuario para resolver el CAPTCHA.")
        exit_code = CAPTCHA_EXIT_CODE
    except KeyboardInterrupt:
        logger.warning("Proceso detenido manualmente (Ctrl+C). El Excel y el markdown quedan con las facturas extraídas hasta ese momento; al ejecutar de nuevo se continúa donde quedó.")
        exit_code = 1
        if EXPORT_MARKDOWN:
            export_markdown()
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