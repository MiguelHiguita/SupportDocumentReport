import os
import sys
import json
import tkinter
import getpass
import logging
from pathlib import Path
from dotenv import load_dotenv
from typing import Literal
from typing import Optional
from datetime import datetime
from tkinter import simpledialog
from dataclasses import dataclass

# ---CONFIGURACIONES---------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------

if sys.stdout is not None and hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding='utf-8', errors='replace')

INGRESAR_FECHA = True  # True: calendario para elegir el rango | False: primer día del mes hasta hoy
DESCARGAR_INFORMES_SAP = True
DESCARGAR_INFORME_EINVOICE = True
GENERAR_INFORME = True
ENVIAR_CORREO = True
FECHA_INICIAL = None  # dd/mm/aaaa: rango fijo sin calendario (o argumento --fecha-inicial) | None: según INGRESAR_FECHA
FECHA_FINAL = None  # dd/mm/aaaa (o argumento --fecha-final) | None: hoy

LOGGER_NAME = "Automatizacion reporte documento soporte"
REQUIRED_CREDENTIALS = ("SAP", "EINVOICE")
SAP_SCRIPTING_TIMEOUT = 120
SAP_EXPORT_WINDOW_TIMEOUT = 120
FILE_UNLOCK_TIMEOUT = 60
OUTLOOK_TIMEOUT = 60
BROWSER_PROFILE_MAX_MB = 300
BROWSER_PROFILE_NAME = "perfil_documento_soporte"

# ---RUTAS-------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------

BASE_FOLDER_PATH = Path(__file__).resolve().parent.parent
load_dotenv(BASE_FOLDER_PATH / ".env")
SOCIETIES = os.getenv("SAP_COMPANY_CODES", "1000;2000;3000").split(";")
LOGS_FOLDER_PATH = str(BASE_FOLDER_PATH / "logs")
INPUT_FOLDER_PATH = str(BASE_FOLDER_PATH / "input")
ZIPS_FOLDER_PATH = str(BASE_FOLDER_PATH / "zip")
OUTPUT_FOLDER_PATH = str(BASE_FOLDER_PATH / "output")
RESULT_FILE_PATH = os.path.join(OUTPUT_FOLDER_PATH, 'Resultado.xlsx')
LOCAL_DATA_PATH = Path(os.environ.get("LOCALAPPDATA") or Path.home() / "AppData" / "Local") / "ReportBot"
BROWSER_DATA_PATH = LOCAL_DATA_PATH / "navegador"

BOTS_LOCK_PATH = Path(os.getenv("BOTS_LOCK_PATH", str(BASE_FOLDER_PATH / "orquestador.lock")))

# ---CLASES/FUNCIONES--------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------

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

@dataclass
class ElementLocator:
    by: Literal["id", "xpath", "text", "css"]
    value: str

class TimelineFormatter(logging.Formatter):
    '''
    Formato del log de información: incluye advertencias y errores en una sola línea (sin traceback) para que ese log
    muestre la línea de tiempo completa de la ejecución; el traceback completo queda en el log de errores.
    '''
    def format(self, record):
        exc_info, exc_text, stack_info = record.exc_info, record.exc_text, record.stack_info
        record.exc_info, record.exc_text, record.stack_info = None, None, None
        try:
            text = " ".join(line.strip() for line in super().format(record).splitlines() if line.strip())
        finally:
            record.exc_info, record.exc_text, record.stack_info = exc_info, exc_text, stack_info
        if exc_info and exc_info[0] is not None:
            text += " (traceback en log_errores)"
        return text

class ResilientFileHandler(logging.FileHandler):
    '''
    FileHandler para la carpeta de red: si falla la escritura (p. ej. se cae la conexión en una ejecución larga), reabre
    el archivo y reintenta; si vuelve a fallar, escribe la línea en el log local de respaldo y no vuelve a intentar con
    la red durante RETRY_SECONDS (para no frenar el bot esperando timeouts de red). Nunca deja que un error del log
    detenga el bot.
    '''
    RETRY_SECONDS = 60

    def __init__(self, *args, **kwargs):
        super().__init__(*args, **kwargs)
        self.retry_after = 0
        self.fallback_lines = 0
        self.fallback_path = LOCAL_DATA_PATH / "logs_respaldo" / LOGGER_NAME / os.path.basename(self.baseFilename)

    def emit(self, record):
        import time
        if time.monotonic() < self.retry_after:
            self.write_fallback(record)
            return
        try:
            super().emit(record)
        except Exception:
            self.handleError(record)

    def handleError(self, record):
        import time
        try:
            if self.stream is not None:
                try:
                    self.stream.close()
                except Exception:
                    pass
            self.stream = None
            self.stream = self._open()
            self.stream.write(self.format(record) + self.terminator)
            self.stream.flush()
        except Exception:
            self.stream = None
            self.retry_after = time.monotonic() + self.RETRY_SECONDS
            self.write_fallback(record)

    def write_fallback(self, record):
        try:
            self.fallback_path.parent.mkdir(parents=True, exist_ok=True)
            with open(self.fallback_path, "a", encoding="utf-8") as file:
                file.write(self.format(record) + self.terminator)
            self.fallback_lines += 1
        except Exception:
            pass

class LevelCounter(logging.Handler):
    '''
    Cuenta las advertencias y errores registrados durante la ejecución para el resumen final.
    '''
    def __init__(self):
        super().__init__(level=logging.WARNING)
        self.counts = {}
    def emit(self, record):
        self.counts[record.levelname] = self.counts.get(record.levelname, 0) + 1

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
    '''
    Formulario con calendario para seleccionar el rango de fechas de los informes (se muestra cuando INGRESAR_FECHA = True).
    Propone por defecto el rango predeterminado (primer día del mes a hoy) y no permite una fecha inicial posterior a la final.
    '''
    def __init__(self, parent, start_date=None, end_date=None):
        self.default_start_date = start_date
        self.default_end_date = end_date
        self.start_date = None
        self.end_date = None
        simpledialog.Dialog.__init__(self, parent, "Seleccione un rango de fechas")

    def body(self, master):
        from tkinter import ttk
        from tkcalendar import DateEntry
        style = ttk.Style()
        style.configure("TLabel", font=("Segoe UI", 11))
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
        if self.default_start_date is not None:
            self.start_date_input.set_date(self.default_start_date)
        if self.default_end_date is not None:
            self.end_date_input.set_date(self.default_end_date)
        return self.start_date_input

    def validate(self):
        from tkinter import messagebox
        if self.start_date_input.get_date() > self.end_date_input.get_date():
            messagebox.showwarning("Rango de fechas inválido", "La fecha inicial no puede ser posterior a la fecha final.", parent=self)
            return False
        return True

    def apply(self):
        self.start_date = datetime.combine(self.start_date_input.get_date(), datetime.min.time())
        self.end_date = datetime.combine(self.end_date_input.get_date(), datetime.min.time())

def clean_old_logs(logs_path, days=30):
    '''
    Limpia los archivos de las carpetas "execution_info" y "execution_errors" que tienen mas de 30 días
    '''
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
    '''
    Configuración del logger
        -Crea los directorios donde se guardarán los logs
        -Limpia logs que tengan más de 30 días en la carpeta
        -log_info: línea de tiempo completa de la ejecución (todos los niveles, errores en una línea)
        -log_errores: solo errores, con traceback completo (solo se crea si hay errores)
        -Aplica formato personalizado a los logs con información útil
        -Configura todos los logs para también aparecer en la consola
        -Cuenta advertencias y errores para el resumen final
        -Si falla la escritura en la carpeta de red, reintenta y usa un log local de respaldo (ResilientFileHandler)
    '''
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
    info_handler = ResilientFileHandler(
        os.path.join(LOG_DIR_INFO, f"log_info_{timestamp}.log"),
        encoding="utf-8"
    )
    info_handler.setLevel(logging.INFO)
    info_handler.setFormatter(TimelineFormatter(formatter._fmt, datefmt=formatter.datefmt))
    info_handler.addFilter(user_filter)
    error_handler = ResilientFileHandler(
        os.path.join(LOG_DIR_ERROR, f"log_errores_{timestamp}.log"),
        encoding="utf-8",
        delay=True
    )
    error_handler.setLevel(logging.ERROR)
    error_handler.setFormatter(formatter)
    error_handler.addFilter(user_filter)
    logger.addHandler(info_handler)
    logger.addHandler(error_handler)
    logger.addHandler(LevelCounter())
    if sys.stdout is not None:
        console_handler = logging.StreamHandler(sys.stdout)
        console_handler.setLevel(logging.INFO)
        console_handler.setFormatter(formatter)
        console_handler.addFilter(user_filter)
        logger.addHandler(console_handler)
    return logger

def init_logger():
    '''
    Inicializa el logger global, en caso de error al configurar el logger, usa la configuración basica o de respaldo
    '''
    global logger
    try:
        logger = setup_logging(LOGS_FOLDER_PATH, name=LOGGER_NAME)
    except Exception as e:
        print(f"Ocurrió un error al inicializar el logger: {e}")
        fallback_path = LOCAL_DATA_PATH / "logs_respaldo" / LOGGER_NAME
        try:
            logger = setup_logging(fallback_path, name=LOGGER_NAME)
            logger.warning(f"No fue posible escribir los logs en '{LOGS_FOLDER_PATH}' ({e}); se usan los logs de respaldo en: {fallback_path}")
        except Exception as e_respaldo:
            logging.basicConfig(level=logging.INFO)
            logger = logging.getLogger("fallback")
            logger.warning(f"Usando logger de respaldo (consola únicamente): {e} | {e_respaldo}")
    def log_uncaught_exception(exc_type, exc_value, exc_traceback):
        logger.critical("Excepción no controlada: la ejecución terminó de forma inesperada.", exc_info=(exc_type, exc_value, exc_traceback))
    sys.excepthook = log_uncaught_exception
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
    info = {"equipo": platform.node(), "usuario": getpass.getuser(), "pid": os.getpid(), "inicio": datetime.now().isoformat(timespec="seconds"), "inicio_ts": time.time(), "origen": f"manual: {LOGGER_NAME}"}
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
    '''
    Registra y devuelve la hora a la que inicia el flujo
    '''
    import platform
    start_date = datetime.now()
    logger.info(f"Inicio de la ejecución: {start_date.strftime('%d/%m/%Y %I:%M %p')}")
    logger.info(f"Script: {Path(__file__).resolve()} | Equipo: {platform.node()} | Python {platform.python_version()} | PID {os.getpid()}")
    flags = ', '.join(f'{name}={value}' for name, value in globals().items() if name.isupper() and isinstance(value, bool))
    if flags:
        logger.info(f"Configuración: {flags}")
    return start_date

def end_execution(start, exit_code=None):
    '''
    Registra la hora a la que finaliza el flujo, su duración total y el resumen de la ejecución
    (resultado de cada paso, advertencias, errores y resultado final).
    '''
    try:
        end = datetime.now()
        logger.info(f"Fin de ejecución: {end.strftime('%d/%m/%Y %I:%M %p')}")
        if start is not None:
            duration = end - start
            h, r = divmod(duration.total_seconds(), 3600)
            m, s = divmod(r, 60)
            logger.info(f"Duración total: {int(h):02}:{int(m):02}:{int(s):02}")
        logger.info("---------- RESUMEN DE LA EJECUCIÓN ----------")
        for step_name, status, elapsed in execution_steps:
            logger.info(f"{step_name} | {status} | {elapsed}")
        for handler in logger.handlers:
            if isinstance(handler, ResilientFileHandler) and handler.fallback_lines:
                logger.warning(f"{handler.fallback_lines} línea(s) de este log no se pudieron escribir en la carpeta de red y quedaron en el respaldo local: {handler.fallback_path}")
        counter = next((handler for handler in logger.handlers if isinstance(handler, LevelCounter)), None)
        counts = counter.counts if counter is not None else {}
        warnings = counts.get("WARNING", 0)
        errors = counts.get("ERROR", 0) + counts.get("CRITICAL", 0)
        if exit_code == 0 and errors == 0:
            logger.info(f"RESULTADO: EXITOSA | exit code {exit_code} | líneas WARNING: {warnings} | líneas ERROR: {errors}")
        elif exit_code == 0:
            logger.error(f"RESULTADO: COMPLETADA CON ERRORES | exit code {exit_code} | líneas WARNING: {warnings} | líneas ERROR: {errors}")
        else:
            logger.error(f"RESULTADO: FALLIDA | exit code {exit_code} | líneas WARNING: {warnings} | líneas ERROR: {errors}")
    except Exception as e:
        logger.error(f"Ocurrió un error al registrar la hora de finalización de la ejecución del script:\n\n {str(e)} \n\n", exc_info=True)

def format_elapsed(seconds):
    m, s = divmod(int(seconds), 60)
    return f"{m // 60:02}:{m % 60:02}:{s:02}"

def log_step(step_name):
    '''
    Decorador para los pasos del flujo principal: registra inicio, fin, duración y resultado (OK / FALLÓ) de cada paso
    y lo agrega al resumen de la ejecución. Un paso FALLA si retorna False / None o si lanza una excepción.
    '''
    import time
    import functools
    def decorator(func):
        @functools.wraps(func)
        def wrapper(*args, **kwargs):
            logger.info(f"========== INICIO PASO: {step_name} ==========", stacklevel=2)
            begin = time.monotonic()
            status = "FALLÓ"
            try:
                result = func(*args, **kwargs)
                status = "OK" if result is not None and result is not False else "FALLÓ"
                return result
            except Exception as e:
                status = f"FALLÓ ({type(e).__name__}: {e})"
                raise
            finally:
                elapsed = format_elapsed(time.monotonic() - begin)
                execution_steps.append((step_name, status, elapsed))
                if status == "OK":
                    logger.info(f"========== FIN PASO: {step_name} | {status} | {elapsed} ==========", stacklevel=2)
                else:
                    logger.error(f"========== FIN PASO: {step_name} | {status} | {elapsed} ==========", stacklevel=2)
        return wrapper
    return decorator

def skip_step(step_name, reason, is_error=False):
    '''
    Registra en el log y en el resumen un paso que no se ejecutó: OMITIDO si su bandera está desactivada,
    NO EJECUTADO (error) si estaba activo pero le faltó un insumo.
    '''
    if is_error:
        execution_steps.append((step_name, f"NO EJECUTADO ({reason})", "-"))
        logger.error(f"========== PASO NO EJECUTADO: {step_name} | {reason} ==========", stacklevel=2)
    else:
        execution_steps.append((step_name, f"OMITIDO ({reason})", "-"))
        logger.info(f"========== PASO OMITIDO: {step_name} | {reason} ==========", stacklevel=2)

@log_step("Carga de credenciales")
def load_credentials():
    '''
    Obtiene las credenciales desde variables de entorno y levanta un error si llega a faltar alguna credencial.
    '''
    faltantes = [
        f"{sistema}_{campo}"
        for sistema in REQUIRED_CREDENTIALS
        for campo in ("USER", "PASSWORD")
        if not os.getenv(f"{sistema}_{campo}")
    ]
    if faltantes:
        raise KeyError(f"Faltan variables de entorno: {', '.join(faltantes)}")
    return {sistema: {campo: os.getenv(f"{sistema}_{campo}") for campo in ("USER", "PASSWORD")} for sistema in REQUIRED_CREDENTIALS}

def get_credential(system, field):
    if config is None:
        raise RuntimeError("Las credenciales no han sido cargadas.")
    return config[system][field]

@log_step("Selección de fechas")
def get_dates():
    '''
    Retorna (fecha_inicial, fecha_final) de los informes. Con INGRESAR_FECHA = True muestra el calendario para elegir un
    rango personalizado; con False usa el rango predeterminado: desde el primer día del mes hasta hoy.
    Si se recibe FECHA_INICIAL y/o FECHA_FINAL (argumentos --fecha-inicial / --fecha-final) usa ese rango sin mostrar
    el calendario. Retorna None si se cierra o cancela el formulario.
    '''
    today = datetime.now().replace(hour=0, minute=0, second=0, microsecond=0)
    first_day = today.replace(day=1)
    if FECHA_INICIAL or FECHA_FINAL:
        start_date = datetime.strptime(FECHA_INICIAL, "%d/%m/%Y") if FECHA_INICIAL else first_day
        end_date = datetime.strptime(FECHA_FINAL, "%d/%m/%Y") if FECHA_FINAL else today
        if start_date > end_date:
            logger.error(f"Rango de fechas inválido recibido por argumentos: {start_date.strftime('%d/%m/%Y')} a {end_date.strftime('%d/%m/%Y')}")
            return None
        logger.info(f"Rango de fechas recibido por argumentos: {start_date.strftime('%d/%m/%Y')} a {end_date.strftime('%d/%m/%Y')}")
        return start_date, end_date
    if not INGRESAR_FECHA:
        logger.info(f"Rango de fechas predeterminado: {first_day.strftime('%d/%m/%Y')} a {today.strftime('%d/%m/%Y')}")
        return first_day, today
    root = tkinter.Tk()
    root.withdraw()
    try:
        data = Interface(root, first_day, today)
    finally:
        root.destroy()
    if data.start_date is None or data.end_date is None:
        logger.warning("Se cerró el formulario de fechas sin confirmar; no se ejecuta nada.")
        return None
    logger.info(f"Rango de fechas seleccionado en el calendario: {data.start_date.strftime('%d/%m/%Y')} a {data.end_date.strftime('%d/%m/%Y')}")
    return data.start_date, data.end_date

def apply_arguments():
    '''
    Permite sobrescribir las configuraciones desde la línea de comandos, como lo hace el orquestador de bots
    (p. ej. --no-ingresar-fecha, --no-enviar-correo o --fecha-inicial 01/09/2026 --fecha-final 30/09/2026).
    Sin argumentos se usan los valores definidos en CONFIGURACIONES.
    '''
    import argparse
    parser = argparse.ArgumentParser()
    for name in ("INGRESAR_FECHA", "DESCARGAR_INFORMES_SAP", "DESCARGAR_INFORME_EINVOICE", "GENERAR_INFORME", "ENVIAR_CORREO"):
        parser.add_argument(f"--{name.lower().replace('_', '-')}", dest=name, action=argparse.BooleanOptionalAction, default=globals()[name])
    parser.add_argument("--fecha-inicial", dest="FECHA_INICIAL", default=FECHA_INICIAL, help="dd/mm/aaaa")
    parser.add_argument("--fecha-final", dest="FECHA_FINAL", default=FECHA_FINAL, help="dd/mm/aaaa")
    globals().update(vars(parser.parse_args()))

def stablish_sap_connection():
    import time
    import win32com.client
    logger.info("Iniciando conexión con SAP...")
    SAP_LOGON_PATH = r"C:\Program Files\SAP\FrontEnd\SAPGUI\saplogon.exe"
    CONNECTION_NAMES = [name.strip() for name in os.getenv("SAP_CONNECTION_NAMES", "SAP-PRD").split(";")]
    os.startfile(SAP_LOGON_PATH)
    app = None
    deadline = time.monotonic() + SAP_SCRIPTING_TIMEOUT
    while app is None:
        try:
            sapgui = win32com.client.GetObject("SAPGUI")
            app = sapgui.GetScriptingEngine
        except Exception as e:
            if time.monotonic() >= deadline:
                raise TimeoutError(f"SAP GUI Scripting no estuvo disponible en {SAP_SCRIPTING_TIMEOUT}s (¿SAP Logon abrió? ¿scripting habilitado?).") from e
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
        raise ConnectionError(f"No fue posible conectar con ninguna entrada de SAP Logon: {CONNECTION_NAMES}")
    return connection.Children(0)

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

def open_sap_session():
    '''
    Abre SAP Logon, inicia sesión con el usuario del bot y confirma el ingreso. Si el inicio de sesión falla,
    deja el estado de SAP en el log, cierra la conexión abierta y lanza el error.
    '''
    session = stablish_sap_connection()
    try:
        logger.info("Iniciando sesión en SAP...")
        session.findById("wnd[0]").Maximize()
        session.findById("wnd[0]/usr/txtRSYST-BNAME").Text = get_credential('SAP', 'USER')
        session.findById("wnd[0]/usr/pwdRSYST-BCODE").Text = get_credential('SAP', 'PASSWORD')
        session.findById("wnd[0]").SendVKey(0)
        verify_sap_login(session)
    except Exception:
        logger.error(f"Estado de SAP al fallar el inicio de sesión: {sap_status(session)}")
        close_sap_session(session)
        raise
    return session

def close_sap_session(session):
    '''
    Cierra la sesión de SAP (/nex) sin detener el flujo si SAP ya no responde.
    '''
    if session is None:
        return
    try:
        session.findById("wnd[0]/tbar[0]/okcd").Text = "/nex"
        session.findById("wnd[0]").sendVKey(0)
        logger.info("Sesión de SAP cerrada.")
    except Exception as e:
        logger.warning(f"No fue posible cerrar la sesión de SAP: {e}")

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

def wait_for_file_unlocked(file_path, timeout=FILE_UNLOCK_TIMEOUT, poll_interval=1):
    import time
    '''
    Espera a que otro proceso (p. ej. Excel) libere el archivo. Retorna True si quedó disponible.
    '''
    deadline = time.monotonic() + timeout
    while True:
        try:
            with open(file_path, "r+b"):
                return True
        except FileNotFoundError:
            pass
        except PermissionError:
            pass
        if time.monotonic() >= deadline:
            return False
        time.sleep(poll_interval)

def remove_file(file_path):
    '''
    Elimina la exportación anterior antes de exportar de nuevo, para que la validación posterior confirme que el archivo
    es de esta ejecución. Lanza un error claro si el archivo está abierto.
    '''
    try:
        os.remove(file_path)
        logger.info(f"Se eliminó la exportación anterior: {file_path}")
    except FileNotFoundError:
        pass
    except PermissionError as e:
        raise PermissionError(f"No se pudo reemplazar '{file_path}'. ¿Está abierto en Excel? Ciérrelo y vuelva a ejecutar.") from e

def wait_for_export(file_path):
    '''
    Espera la ventana de Excel que abre SAP al exportar (con límite de tiempo) y la cierra, confirma que el archivo exista
    y espera a que Excel lo libere. Lanza un error claro si SAP no generó el archivo.
    '''
    import win32gui, win32con
    window_name = os.path.splitext(os.path.basename(file_path))[0]
    found = wait_for_window(window_name, timeout=SAP_EXPORT_WINDOW_TIMEOUT)
    if found:
        handler, _ = found
        try:
            win32gui.PostMessage(handler, win32con.WM_CLOSE, 0, 0)
            logger.info("Informe cerrado exitosamente.")
        except Exception as e:
            logger.warning(f"No fue posible cerrar la ventana del informe descargado: {e}")
    else:
        logger.warning(f"No apareció la ventana de Excel del informe en {SAP_EXPORT_WINDOW_TIMEOUT}s; se continúa si el archivo existe.")
    if not os.path.isfile(file_path):
        raise FileNotFoundError(f"SAP no generó el archivo esperado: {file_path}")
    if not wait_for_file_unlocked(file_path):
        raise PermissionError(f"El archivo sigue bloqueado por otro proceso después de {FILE_UNLOCK_TIMEOUT}s: {file_path}")
    logger.info(f"Informe guardado: {file_path} ({os.path.getsize(file_path) / 1024:.0f} KB)")

def download_FB03(session, start_date, end_date):
    year = start_date.year
    first_date = start_date.strftime("%d.%m.%Y")
    last_date = end_date.strftime("%d.%m.%Y")
    final_path = os.path.join(INPUT_FOLDER_PATH, "export_FB03.xlsx")
    try:
        logger.info(f"Iniciando descarga del informe de la FB03 | {first_date} a {last_date}")
        remove_file(final_path)
        session.findById("wnd[0]/tbar[0]/okcd").Text = "/NFB03"
        session.findById("wnd[0]").SendVKey(0)
        session.findById("wnd[0]/tbar[1]/btn[20]").Press()
        session.findById("wnd[0]/usr/ctxtBR_BUKRS-LOW").Text = SOCIETIES[0]
        session.findById("wnd[0]/usr/btn%_BR_BUKRS_%_APP_%-VALU_PUSH").Press()
        session.findById("wnd[0]").SendVKey(0)
        session.findById("wnd[1]/usr/tabsTAB_STRIP/tabpSIVA/ssubSCREEN_HEADER:SAPLALDB:3010/tblSAPLALDBSINGLE/ctxtRSCSEL_255-SLOW_I[1,1]").text = SOCIETIES[1]
        session.findById("wnd[1]/usr/tabsTAB_STRIP/tabpSIVA/ssubSCREEN_HEADER:SAPLALDB:3010/tblSAPLALDBSINGLE/ctxtRSCSEL_255-SLOW_I[1,2]").text = SOCIETIES[2]
        session.findById("wnd[1]/tbar[0]/btn[8]").Press()
        session.findById("wnd[0]/usr/ctxtBR_BLART-LOW").Text = "DS"
        session.findById("wnd[0]/usr/btn%_BR_BLART_%_APP_%-VALU_PUSH").Press()
        session.findById("wnd[1]/usr/tabsTAB_STRIP/tabpSIVA/ssubSCREEN_HEADER:SAPLALDB:3010/tblSAPLALDBSINGLE/ctxtRSCSEL_255-SLOW_I[1,1]").Text = "NS"
        session.findById("wnd[1]/tbar[0]/btn[8]").Press()
        session.findById("wnd[0]/usr/txtBR_GJAHR-LOW").Text = f"{year}"
        session.findById("wnd[0]/usr/ctxtBR_BUDAT-LOW").Text = f"{first_date}"
        session.findById("wnd[0]/usr/ctxtBR_BUDAT-HIGH").Text = f"{last_date}"
        session.findById("wnd[0]/tbar[1]/btn[8]").Press()
        logger.info(f"FB03 ejecutada | {sap_status(session)}")
        session.findById("wnd[0]/usr/cntlGRID1/shellcont/shell/shellcont[1]/shell").ContextMenu()
        session.findById("wnd[0]/usr/cntlGRID1/shellcont/shell/shellcont[1]/shell").SelectContextMenuItem("&XXL")
        session.findById("wnd[1]/usr/ssubSUB_CONFIGURATION:SAPLSALV_GUI_CUL_EXPORT_AS:0512/txtGS_EXPORT-FILE_NAME").Text = "export_FB03"
        session.findById("wnd[1]/tbar[0]/btn[20]").Press()
        session.findById("wnd[1]/usr/ctxtDY_PATH").Text = INPUT_FOLDER_PATH
        session.findById("wnd[1]/tbar[0]/btn[11]").Press()
        wait_for_export(final_path)
        return session
    except Exception as e:
        raise RuntimeError(f'Ocurrió un error al descargar el informe de la FB03: {e}') from e

def download_ZFI(session, start_date, end_date):
    first_date = start_date.strftime("%d.%m.%Y")
    last_date = end_date.strftime("%d.%m.%Y")
    final_path = os.path.join(INPUT_FOLDER_PATH, "export_ZFI.xlsx")
    try:
        logger.info(f"Iniciando descarga del informe de la ZFI_DOC_SOPORTE | {first_date} a {last_date}")
        remove_file(final_path)
        session.findById("wnd[0]/tbar[0]/okcd").Text = "/NZFI_DOC_SOPORTE"
        session.findById("wnd[0]").SendVKey(0)
        session.findById("wnd[0]/shellcont/shell").DoubleClickNode("MONITOR")
        session.findById("wnd[1]/usr/ctxtS1BUKRS-LOW").text = "1*"
        session.findById("wnd[1]/usr/ctxtS1BUDAT-LOW").Text = f"{first_date}"
        session.findById("wnd[1]/usr/ctxtS1BUDAT-HIGH").Text = f"{last_date}"
        session.findById("wnd[1]/usr/ctxtS1DOCGND-LOW").text = f"{first_date}"
        session.findById("wnd[1]/usr/ctxtS1DOCGND-HIGH").text = f"{last_date}"
        session.findById("wnd[1]/tbar[0]/btn[8]").Press()
        logger.info(f"ZFI_DOC_SOPORTE ejecutada | {sap_status(session)}")
        session.findById("wnd[0]/shellcont[1]/shell").PressToolbarButton("&COL0")
        session.findById("wnd[1]/usr/tabsG_TS_ALV/tabpALV_M_R1/ssubSUB_CONFIGURATION:SAPLSALV_CUL_COLUMN_SELECTION:0620/cntlCONTAINER1_LAYO/shellcont/shell").SelectedRows = "1"
        session.findById("wnd[1]/usr/tabsG_TS_ALV/tabpALV_M_R1/ssubSUB_CONFIGURATION:SAPLSALV_CUL_COLUMN_SELECTION:0620/btnAPP_WL_SING").Press()
        session.findById("wnd[1]/tbar[0]/btn[0]").Press()
        session.findById("wnd[0]/shellcont[1]/shell").ContextMenu()
        session.findById("wnd[0]/shellcont[1]/shell").SelectContextMenuItem("&XXL")
        session.findById("wnd[1]/usr/ssubSUB_CONFIGURATION:SAPLSALV_GUI_CUL_EXPORT_AS:0512/txtGS_EXPORT-FILE_NAME").Text = "export_ZFI"
        session.findById("wnd[1]/tbar[0]/btn[20]").Press()
        session.findById("wnd[1]/usr/ctxtDY_PATH").Text = INPUT_FOLDER_PATH
        session.findById("wnd[1]/tbar[0]/btn[11]").Press()
        wait_for_export(final_path)
        return session
    except Exception as e:
        raise RuntimeError(f'Ocurrió un error al descargar el informe de la ZFI: {e}') from e

def clean_folder(folder_path):
    '''
    Crea la carpeta de la ruta proporcionada si no existe, si detecta archivos en la carpeta los elimina todos.
    '''
    try:
        os.makedirs(folder_path, exist_ok=True)
        files = [file for file in os.listdir(folder_path) if os.path.isfile(os.path.join(folder_path, file))]
        if files:
            logger.info(f"Limpiando carpeta {folder_path}: {len(files)} archivo(s) anterior(es) {files}")
            for file in files:
                try:
                    os.remove(os.path.join(folder_path, file))
                except OSError as e:
                    logger.warning(f"No se pudo eliminar '{file}' (¿está abierto?): {e}")
        else:
            logger.info(f"La carpeta {folder_path} ya estaba vacía.")
    except Exception as e:
        logger.error(f"Ocurrió un error al limpiar la carpeta {folder_path}:\n\n {str(e)} \n\n", exc_info=True)

@log_step("Descarga informes SAP (FB03 y ZFI)")
def download_sap_files(start_date, end_date):
    session = None
    try:
        session = open_sap_session()
        session = download_FB03(session, start_date, end_date)
        download_ZFI(session, start_date, end_date)
        logger.info("Informes de SAP (FB03 y ZFI) descargados con exito.")
        return True
    except Exception as e:
        logger.error(f"Ocurrió un error al descargar los informes de SAP:\n\n {str(e)} \n\n", exc_info=True)
        if session is not None:
            logger.error(f"Estado de SAP al fallar: {sap_status(session)}")
        return False
    finally:
        close_sap_session(session)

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
    if size_mb > BROWSER_PROFILE_MAX_MB:
        logger.warning(f"El perfil {profile.name} ocupa {size_mb:.0f} MB (límite {BROWSER_PROFILE_MAX_MB} MB); se reinicia.")
        shutil.rmtree(profile, ignore_errors=True)
        size_mb = 0
    _write_preferences(profile)
    return size_mb

def _launch_browser(chrome_path, major, driver_path, profile, zoom_percentage):
    import undetected_chromedriver as uc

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
        "--disable-popup-blocking",
    )

    options = uc.ChromeOptions()
    for arg in BROWSER_ARGS:
        options.add_argument(arg)
    options.add_argument(f"--force-device-scale-factor={zoom_percentage / 100.0}")
    options.add_argument("about:blank")
    return uc.Chrome(
        options=options, user_data_dir=str(profile), driver_executable_path=str(driver_path),
        browser_executable_path=chrome_path, version_main=major
    )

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
        profile = BROWSER_DATA_PATH / BROWSER_PROFILE_NAME

        for attempt in range(1, 4):
            size_mb = _prepare_profile(profile)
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
        driver._bot_job = _kill_on_close_job(driver.browser_pid, driver.service.process.pid)
        logger.info(f"Navegador listo | Chrome {chrome_version} | {chrome_path} | perfil {profile.name} ({size_mb:.0f} MB) | uc {uc.__version__} | selenium {selenium.__version__}")
        for handle in driver.window_handles:
            if handle != driver.current_window_handle:
                driver.switch_to.window(handle)
                driver.close()
        driver.switch_to.window(driver.window_handles[0])
        driver.maximize_window()
        logger.info(f"Abriendo: {url}")
        driver.get(url)
        return driver
    except Exception as e:
        logger.error(f"Ocurrió un error al iniciar el navegador:\n\n {str(e)} \n\n", exc_info=True)
        if driver is not None:
            close_driver(driver)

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

def capture_browser_state(driver, context):
    '''
    Deja en el log la URL y el título de la página donde quedó el navegador al fallar, y guarda una captura de pantalla
    en la carpeta execution_errors para poder ver exactamente qué mostraba la página.
    '''
    from datetime import datetime
    if driver is None:
        logger.warning(f"[{context}] No hay navegador abierto para capturar su estado.")
        return
    try:
        logger.error(f"[{context}] Página al fallar: URL='{driver.current_url}' | título='{driver.title}'")
        screenshot_path = Path(LOGS_FOLDER_PATH) / "execution_errors" / f"captura_{context}_{datetime.now().strftime('%d_%m_%Y_%H_%M_%S')}.png"
        if driver.save_screenshot(str(screenshot_path)):
            logger.error(f"[{context}] Captura de pantalla guardada en: {screenshot_path}")
    except Exception as e:
        logger.warning(f"[{context}] No fue posible capturar el estado del navegador: {e}")

def check_element_info(driver, locator: ElementLocator, print_info=False):
    from pprint import pformat
    from selenium.webdriver.common.by import By
    from selenium.common.exceptions import NoSuchElementException
    try:
        element = find_element(driver, ElementLocator(locator.by, locator.value))
        element_info = {
            'exists': True,
            'is_displayed': element.is_displayed(),
            'is_enabled': element.is_enabled(),
            'is_selected': element.is_selected(),
            'is_clickable': element.is_enabled() and element.is_displayed(),
            'tag_name': element.tag_name,
            'text': element.text,
            'inner_text': element.get_attribute('innerText'),
            'inner_html': element.get_attribute('innerHTML'),
            'outer_html': element.get_attribute('outerHTML'),
            'location': element.location,
            'size': element.size,
            'rect': element.rect,
            'css_values': {
                'color': element.value_of_css_property('color'),
                'background_color': element.value_of_css_property('background-color'),
                'font_size': element.value_of_css_property('font-size'),
                'font_family': element.value_of_css_property('font-family'),
                'font_weight': element.value_of_css_property('font-weight'),
                'text_align': element.value_of_css_property('text-align'),
                'display': element.value_of_css_property('display'),
                'visibility': element.value_of_css_property('visibility'),
                'position': element.value_of_css_property('position'),
                'z_index': element.value_of_css_property('z-index'),
                'opacity': element.value_of_css_property('opacity'),
                'border': element.value_of_css_property('border'),
                'margin': element.value_of_css_property('margin'),
                'padding': element.value_of_css_property('padding'),
            },
            'attributes': {
                'class': element.get_attribute('class'),
                'id': element.get_attribute('id'),
                'name': element.get_attribute('name'),
                'type': element.get_attribute('type'),
                'style': element.get_attribute('style'),
                'title': element.get_attribute('title'),
                'placeholder': element.get_attribute('placeholder'),
                'required': element.get_attribute('required'),
                'disabled': element.get_attribute('disabled'),
                'readonly': element.get_attribute('readonly'),
                'maxlength': element.get_attribute('maxlength'),
                'min': element.get_attribute('min'),
                'max': element.get_attribute('max'),
                'href': element.get_attribute('href'),
                'src': element.get_attribute('src'),
                'alt': element.get_attribute('alt'),
                'aria_label': element.get_attribute('aria-label'),
                'aria_disabled': element.get_attribute('aria-disabled'),
                'aria_hidden': element.get_attribute('aria-hidden'),
                'role': element.get_attribute('role'),
                'data_id': element.get_attribute('data-id'),
                'data_test': element.get_attribute('data-test'),
                'data_automation': element.get_attribute('data-automation'),
            },
            'value': driver.execute_script('return arguments[0].value;', element),
            'states': {
                'is_focused': element == driver.switch_to.active_element,
                'has_focus': element.get_attribute('focused') == 'true',
                'has_children': len(element.find_elements(By.XPATH, './/*')) > 0,
                'is_visible_viewport': driver.execute_script(
                    'var rect = arguments[0].getBoundingClientRect(); ' +
                    'return (rect.top >= 0 && rect.left >= 0 && ' +
                    'rect.bottom <= (window.innerHeight || document.documentElement.clientHeight) && ' +
                    'rect.right <= (window.innerWidth || document.documentElement.clientWidth));',
                    element
                ),
            }
        }
        if print_info: 
            print("\nElement Information:")
            print("-" * 50)
            print(pformat(element_info, indent=2, width=80))
            print("-" * 50)
        return element_info
    except NoSuchElementException:
        print(f"\nElement not found!")
        print("-" * 50)
        return {'exists': False}
    except Exception as e:
        logger.warning(f"Error al revisar el elemento ({locator.value}): {str(e)}")
        return None

def wait_for_download(destination_folder, extension=".zip", max_age_seconds=30, timeout=120, overwrite=False, poll_interval=0.2):
    import re, shutil, time
    from pathlib import Path
    os.makedirs(destination_folder, exist_ok=True)
    download_folder = Path.home() / "Downloads"
    start_time = time.time()
    def _mtime(f):
        try:
            return f.stat().st_mtime
        except OSError:
            return 0
    while True:
        now = time.time()
        candidates = [
            f for f in download_folder.glob(f"*{extension}")
            if not f.name.startswith("~$") and now - _mtime(f) < max_age_seconds
        ]
        if candidates:
            source_file = max(candidates, key=_mtime)
            break
        if time.time() - start_time > timeout:
            logger.error(f"Tiempo de espera agotado ({timeout}s) buscando la descarga '*{extension}' en {download_folder}")
            recent = sorted((f for f in download_folder.iterdir() if f.is_file() and now - _mtime(f) < timeout + max_age_seconds), key=_mtime, reverse=True) if download_folder.is_dir() else []
            logger.error(f"Archivos recientes en {download_folder}: {[f.name for f in recent[:10]] or 'ninguno'}")
            return None
        print("Esperando archivo...")
        time.sleep(poll_interval)
    name, ext = os.path.splitext(source_file.name)
    dest_path = Path(destination_folder) / source_file.name
    if overwrite:
        if dest_path.exists():
            os.remove(dest_path)
    else:
        pattern = re.compile(rf"^{re.escape(name)}(?: \((\d+)\))?{re.escape(ext)}$", re.IGNORECASE)
        max_num, exists_base = 0, False
        for f in os.listdir(destination_folder):
            m = pattern.match(f)
            if m:
                if m.group(1):
                    max_num = max(max_num, int(m.group(1)))
                else:
                    exists_base = True
        if exists_base or max_num > 0:
            dest_path = Path(destination_folder) / f"{name} ({max_num + 1}){ext}"
    try:
        shutil.move(str(source_file), str(dest_path))
        logger.info(f"Descarga detectada '{source_file.name}' ({os.path.getsize(dest_path) / 1024:.0f} KB) y movida a: {dest_path}")
        return str(dest_path)
    except Exception as e:
        logger.error(f"Error moviendo el archivo descargado '{source_file}' a '{dest_path}': {e}", exc_info=True)
        return None

def unzip_file():
    import zipfile
    import win32com.client
    try:
        zip_path = latest_file(ZIPS_FOLDER_PATH)
        with zipfile.ZipFile(zip_path, mode='r') as zip_ref:
            logger.info(f"Descomprimiendo '{os.path.basename(zip_path)}': {zip_ref.namelist()}")
            zip_ref.extractall(INPUT_FOLDER_PATH)
        excel = win32com.client.DispatchEx('Excel.Application')  # instancia propia: no usa ni cierra el Excel del usuario
        excel.DisplayAlerts = False
        try:
            for file in os.listdir(INPUT_FOLDER_PATH):
                if file.endswith('.xls'):
                    xls_path = os.path.join(INPUT_FOLDER_PATH, file)
                    xlsx_path = os.path.join(INPUT_FOLDER_PATH, 'export_EINVOICE.xlsx')
                    wb = excel.Workbooks.Open(xls_path)
                    wb.SaveAs(xlsx_path, FileFormat=51)
                    wb.Close(False)
                    os.remove(xls_path)
        finally:
            excel.Quit()
        if not os.path.isfile(os.path.join(INPUT_FOLDER_PATH, 'export_EINVOICE.xlsx')):
            raise FileNotFoundError("El archivo descargado de EINVOICE no contenía un .xls para convertir a export_EINVOICE.xlsx.")
        return True
    except Exception as e:
        logger.error(f"Ocurrió un error al descomprimir el archivo:\n\n {str(e)} \n\n", exc_info=True)
        return False

def click_download(driver, locator):
    import time
    from pathlib import Path
    downloads_folder = Path.home() / "Downloads"
    for attempt in range(1, 3 + 1):
        files_before = set(os.listdir(downloads_folder))
        interact_with_element(driver, locator, InteractionOptions(click=True))
        start = time.time()
        download_started = False
        while time.time() - start < 3:
            files_now = set(os.listdir(downloads_folder))
            new_files = files_now - files_before
            if any((f.endswith(('.crdownload', '.zip'))) for f in new_files):
                download_started = True
                break
            time.sleep(0.1)
        if download_started:
            logger.info(f"Descarga iniciada correctamente.")
            return True
        logger.warning(f"Intento {attempt}/3: la descarga no inició, reintentando click...")
    return False

@log_step("Descarga informe EINVOICE")
def download_einvoice(first_date, final_date):
    import time
    URL = os.getenv("EINVOICE_PORTAL_URL", "https://einvoice.example.com") + "/Login/_LoginIndex"

    USER_INPUT = "//input[@id='txtUser']"
    PASSWORD_INPUT = "//input[@id='txtPass']"
    LOGIN_BUTTON = "btnIngresarLogin"
    CONSULTAS_DROPDOWN = "//a[@data-toggle='dropdown' and normalize-space(text())='Consultas']"
    DOCSOPORTE_LINK = "//a[normalize-space()='Documento Soporte']"
    FIRST_DATE_CALENDAR = "//span[@role='button' and @aria-controls='dpFechaInicioExpe_dateview']"
    FIRST_CALENDAR_HEADER = "//div[@id='dpFechaInicioExpe_dateview']//a[contains(@class,'k-nav-fast')]"
    FIRST_CALENDAR_VIEW = 'dpFechaInicioExpe'
    FINAL_DATE_CALENDAR = "//span[@role='button' and @aria-controls='dpFechaFinExpe_dateview']"
    FINAL_CALENDAR_HEADER = "//div[@id='dpFechaFinExpe_dateview']//a[contains(@class,'k-nav-fast')]"
    FINAL_CALENDAR_VIEW = "dpFechaFinExpe"
    BUSCAR_BUTTON = "//button[@onclick='jsonConsultaFactura.validateConditions();']"
    DOWNLOAD_BUTTON = "imgDescargarXLS"
    CONSDESCAR_LINK = "//a[normalize-space()='Consultar descargas por lotes']"
    DOWNLOADS_IFRAME = "//iframe[@id='PartialsIframe']"
    DOWNLOADS_PAGE_FIRST_DATE = "ctl00_MainContent_txtFechaIni"
    DOWNLOADS_PAGE_FINAL_DATE = "ctl00_MainContent_txtFechaFin"
    DOWNLOADS_PAGE_SEARCH_BUTTON = "ctl00_MainContent_btnBuscar_CD"
    DOWNLOADS_PAGE_COLUMN = "//td[contains(@class,'dxgvHeader')][contains(.,'Fecha y hora')]"
    DOWNLOADS_PAGE_DOWNLOAD_BUTTON = """//img[@alt='btnDescargar' and contains(@onclick,"'btnDescargar',0")]"""

    MESES_ABRV = {
        '01': 'ene', '02': 'feb', '03': 'mar', '04': 'abr',
        '05': 'may', '06': 'jun', '07': 'jul', '08': 'ago',
        '09': 'sep', '10': 'oct', '11': 'nov', '12': 'dic'
    }
    RETRY_TIMEOUT = 60

    current_date = datetime.now().strftime('%Y/%m/%d')

    driver = None
    try:
        logger.info(f"Iniciando descarga del informe de einvoice | {first_date.strftime('%d/%m/%Y')} a {final_date.strftime('%d/%m/%Y')}")

        clean_folder(ZIPS_FOLDER_PATH)

        driver = open_driver(URL)
        if driver is None:
            raise RuntimeError("No fue posible abrir el navegador para EINVOICE.")

        # Navegar por la página
        logger.info("Ingresando credenciales de EINVOICE y navegando a Consultas > Documento Soporte...")
        interact_with_element(driver, ElementLocator('xpath', USER_INPUT), InteractionOptions(send_text=get_credential('EINVOICE', 'USER')))
        interact_with_element(driver, ElementLocator('xpath', PASSWORD_INPUT), InteractionOptions(send_text=get_credential('EINVOICE', 'PASSWORD')))
        interact_with_element(driver, ElementLocator('id', LOGIN_BUTTON), InteractionOptions(click=True))
        interact_with_element(driver, ElementLocator('xpath', CONSULTAS_DROPDOWN), InteractionOptions(click=True))
        interact_with_element(driver, ElementLocator('xpath', DOCSOPORTE_LINK), InteractionOptions(click=True))

        # Seleccionar primer fecha
        deadline = time.monotonic() + RETRY_TIMEOUT
        while True:
            interact_with_element(driver, ElementLocator('xpath', FIRST_DATE_CALENDAR), InteractionOptions(click=True))
            interact_with_element(driver, ElementLocator('xpath', FIRST_CALENDAR_HEADER), InteractionOptions(click=True))
            interact_with_element(driver, ElementLocator('xpath', FIRST_CALENDAR_HEADER), InteractionOptions(click=True))
            interact_with_element(driver, ElementLocator('xpath', f"//a[normalize-space()='{first_date.year}']"), InteractionOptions(click=True))
            interact_with_element(driver, ElementLocator('xpath', f"//a[normalize-space()='{MESES_ABRV.get(first_date.strftime("%m"))}']"), InteractionOptions(click=True))
            interact_with_element(driver, ElementLocator('xpath', f"//div[@id='dpFechaInicioExpe_dateview']//a[@data-value='{first_date.year}/{first_date.month - 1}/{first_date.day}']"), InteractionOptions(click=True, click_type='classic'))
            first_calendar_info = check_element_info(driver, ElementLocator('id', FIRST_CALENDAR_VIEW)) or {}
            if first_calendar_info.get('value') == first_date.strftime('%Y/%m/%d'):
                break
            if time.monotonic() >= deadline:
                raise TimeoutError(f"No fue posible seleccionar la fecha inicial en {RETRY_TIMEOUT}s (valor en pantalla: {first_calendar_info.get('value')}).")
            print(f"Se encontró una fecha distinta; {first_calendar_info.get('value')}, reintentando...")


        # Seleccionar segunda fecha
        deadline = time.monotonic() + RETRY_TIMEOUT
        while True:
            interact_with_element(driver, ElementLocator('xpath', FINAL_DATE_CALENDAR), InteractionOptions(click=True))
            interact_with_element(driver, ElementLocator('xpath', FINAL_CALENDAR_HEADER), InteractionOptions(click=True))
            interact_with_element(driver, ElementLocator('xpath', FINAL_CALENDAR_HEADER), InteractionOptions(click=True))
            interact_with_element(driver, ElementLocator('xpath', f"//a[normalize-space()='{final_date.year}']"), InteractionOptions(click=True))
            interact_with_element(driver, ElementLocator('xpath', f"//a[normalize-space()='{MESES_ABRV.get(final_date.strftime("%m"))}']"), InteractionOptions(click=True))
            interact_with_element(driver, ElementLocator('xpath', f"//div[@id='dpFechaFinExpe_dateview']//a[@data-value='{final_date.year}/{final_date.month - 1}/{final_date.day}']"), InteractionOptions(click=True, click_type='classic'))
            final_calendar_info = check_element_info(driver, ElementLocator('id', FINAL_CALENDAR_VIEW)) or {}
            if final_calendar_info.get('value') == final_date.strftime('%Y/%m/%d'):
                break
            if time.monotonic() >= deadline:
                raise TimeoutError(f"No fue posible seleccionar la fecha final en {RETRY_TIMEOUT}s (valor en pantalla: {final_calendar_info.get('value')}).")
            print(f"Se encontró una fecha distinta; {final_calendar_info.get('value')}, reintentando...")

        # Iniciar descarga
        logger.info("Rango de fechas seleccionado en EINVOICE; solicitando la descarga por lotes...")
        interact_with_element(driver, ElementLocator('xpath', BUSCAR_BUTTON), InteractionOptions(click=True))
        interact_with_element(driver, ElementLocator('id', DOWNLOAD_BUTTON), InteractionOptions(click=True))

        # Navegar al apartado de descargas
        interact_with_element(driver, ElementLocator('xpath', CONSULTAS_DROPDOWN), InteractionOptions(click=True))
        interact_with_element(driver, ElementLocator('xpath', CONSDESCAR_LINK), InteractionOptions(click=True))

        downloads_iframe = interact_with_element(driver, ElementLocator("xpath", DOWNLOADS_IFRAME))
        driver.switch_to.frame(downloads_iframe)

        interact_with_element(driver, ElementLocator('id', DOWNLOADS_PAGE_FIRST_DATE), InteractionOptions(send_text=current_date))
        interact_with_element(driver, ElementLocator('id', DOWNLOADS_PAGE_FINAL_DATE), InteractionOptions(send_text=current_date))
        interact_with_element(driver, ElementLocator('id', DOWNLOADS_PAGE_SEARCH_BUTTON), InteractionOptions(click=True))

        deadline = time.monotonic() + RETRY_TIMEOUT
        while True:
            try:
                column_info = check_element_info(driver, ElementLocator("xpath", DOWNLOADS_PAGE_COLUMN)) or {}
                if "(Descendente)" in (column_info.get("inner_html") or ""):
                    break
                interact_with_element(driver, ElementLocator("xpath", DOWNLOADS_PAGE_COLUMN), InteractionOptions(click=True))
            except Exception as e:
                print(f"Reintentando ordenar la columna 'Fecha y hora'... ({type(e).__name__})")
            if time.monotonic() >= deadline:
                raise TimeoutError(f"No fue posible ordenar las descargas por 'Fecha y hora' (descendente) en {RETRY_TIMEOUT}s.")
            time.sleep(0.5)

        if not click_download(driver, ElementLocator('xpath', DOWNLOADS_PAGE_DOWNLOAD_BUTTON)):
            raise RuntimeError("La descarga del archivo de EINVOICE no inició después de 3 intentos.")
        if not wait_for_download(ZIPS_FOLDER_PATH):
            raise RuntimeError("El archivo de EINVOICE no se descargó.")
        close_driver(driver)
        driver = None
        if not unzip_file():
            raise RuntimeError("No fue posible descomprimir y convertir el archivo de EINVOICE.")
        logger.info(f"Archivo descargado y descomprimido exitosamente.")
        return True
    except Exception as e:
        logger.error(f"Ocurrió un error al descargar el informe de einvoice:\n\n {str(e)} \n\n", exc_info=True)
        if driver is not None:
            capture_browser_state(driver, "download_einvoice")
        return False
    finally:
        close_driver(driver)

def format_table(file_path, columnas_formato_numero=None):
    import re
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
            nombre_limpio = re.sub(r'[^A-Za-z0-9_]', '_', ws.title)
            if re.match(r'^\d', nombre_limpio):
                nombre_limpio = f"_{nombre_limpio}"
            table_name = f"Tabla_{nombre_limpio}"[:255]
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
        logger.error(f"Ocurrió un error al darle formato a las tablas del archivo {os.path.basename(file_path)}: {e}")  

def latest_file(folder):
    '''
    Retorna el archivo más reciente de la carpeta (ignora temporales de Excel '~$'). Si la carpeta no existe o está vacía
    lanza un error claro (antes os.listdir(...)[0] fallaba con IndexError o tomaba un archivo cualquiera).
    '''
    files = [os.path.join(folder, f) for f in os.listdir(folder) if not f.startswith("~$") and os.path.isfile(os.path.join(folder, f))] if os.path.isdir(folder) else []
    if not files:
        raise FileNotFoundError(f"No hay archivos de entrada en: {folder}")
    path = max(files, key=os.path.getmtime)
    logger.info(f"Archivo de entrada: '{os.path.basename(path)}' (modificado {datetime.fromtimestamp(os.path.getmtime(path)).strftime('%d/%m/%Y %I:%M %p')})")
    return path

@log_step("Validación del informe existente")
def existing_report_from_today():
    '''
    Cuando no se genera el informe en esta ejecución, solo se permite usar uno generado hoy (evita enviar un informe viejo).
    '''
    if not os.path.isfile(RESULT_FILE_PATH):
        logger.error(f"No existe el informe {RESULT_FILE_PATH}.")
        return None
    modified = datetime.fromtimestamp(os.path.getmtime(RESULT_FILE_PATH))
    if modified.date() != datetime.now().date():
        logger.error(f"El informe existente es del {modified.strftime('%d/%m/%Y %I:%M %p')}, no de hoy; no se usará.")
        return None
    logger.warning(f"Se usará el informe existente generado el {modified.strftime('%d/%m/%Y %I:%M %p')}.")
    return RESULT_FILE_PATH

@log_step("Generación de Resultado.xlsx")
def merge_files():
    """Genera el Resultado.xlsx. Retorna la ruta del archivo o None si falló."""
    import pandas as pd
    FB03_file_path = os.path.join(INPUT_FOLDER_PATH, "export_FB03.xlsx")
    ZFI_file_path = os.path.join(INPUT_FOLDER_PATH, "export_ZFI.xlsx")
    EINVOICE_file_path = os.path.join(INPUT_FOLDER_PATH, "export_EINVOICE.xlsx")
    try:
        logger.info("Generando informe final...")

        FB03_df = pd.read_excel(FB03_file_path)
        ZFI_df = pd.read_excel(ZFI_file_path)
        EINVOICE_df = pd.read_excel(EINVOICE_file_path)
        logger.info(f"Registros leídos: FB03={len(FB03_df)}, ZFI={len(ZFI_df)}, EINVOICE={len(EINVOICE_df)}")

        merged_df = FB03_df.merge(
            ZFI_df[['Nº documento', 'Número del documento']],
            'left',
            'Nº documento'
        )

        merged_df.rename(columns={"Número del documento": "Nro Documento"}, inplace=True)

        errors_df = merged_df[merged_df['Nro Documento'].isna()]
        merged_df = merged_df[merged_df['Nro Documento'].notna()]

        merged_df = merged_df.merge(
            EINVOICE_df[['Nro Documento', 'Identificación Emisor']],
            'left',
            'Nro Documento'
        )

        merged_df.rename(columns={'Nro Documento': 'Primera Validación', 'Identificación Emisor': 'Segunda Validación'}, inplace=True)

        x_errors_df = merged_df[merged_df['Segunda Validación'].isna()].copy()
        x_errors_df['Segunda Validación'] = x_errors_df['Segunda Validación'].fillna('No encontrado')

        errors_df = pd.concat([errors_df.reindex(columns=x_errors_df.columns), x_errors_df], ignore_index=True)

        errors_df['Segunda Validación'] = errors_df['Segunda Validación'].fillna('No encontrado')
        errors_df['Primera Validación'] = errors_df['Primera Validación'].fillna('No encontrado')

        merged_df = merged_df[merged_df['Segunda Validación'].notna()]

        ZFI_df.rename(columns={'Número del documento': 'Nro Documento'}, inplace=True)

        ZFI_df = ZFI_df.merge(
            EINVOICE_df[['Nro Documento', 'Identificación Emisor']],
            'left',
            'Nro Documento'
        )

        col = ZFI_df.pop('Identificación Emisor')
        ZFI_df.insert(13, 'Identificación Emisor', col)

        ZFI_errors = ZFI_df[ZFI_df['Identificación Emisor'].isna()]
        ZFI_errors['Identificación Emisor'] = ZFI_errors['Identificación Emisor'].fillna('No encontrado')

        ZFI_df = ZFI_df[ZFI_df['Identificación Emisor'].notna()]

        logger.info(f"Hojas generadas (filas): EINVOICE={len(EINVOICE_df)}, FB03={len(FB03_df)}, ZFI={len(ZFI_df)}, CRUCE FB03-ZFI={len(merged_df)}, NOVEDADES CRUCE={len(errors_df)}, NOVEDADES ZFI={len(ZFI_errors)}")
        os.makedirs(OUTPUT_FOLDER_PATH, exist_ok=True)
        temp_path = os.path.join(OUTPUT_FOLDER_PATH, f"_tmp_Resultado_{os.getpid()}.xlsx")
        try:
            with pd.ExcelWriter(temp_path, engine='openpyxl') as writer:
                EINVOICE_df.to_excel(writer, sheet_name="EINVOICE", index=False)
                FB03_df.to_excel(writer, sheet_name="FB03", index=False)
                ZFI_df.to_excel(writer, sheet_name="ZFI", index=False)
                merged_df.to_excel(writer, sheet_name="CRUCE FB03-ZFI", index=False)
                errors_df.to_excel(writer, sheet_name="NOVEDADES CRUCE", index=False)
                ZFI_errors.to_excel(writer, sheet_name="NOVEDADES ZFI", index=False)

            format_table(temp_path)
            try:
                os.replace(temp_path, RESULT_FILE_PATH)
            except PermissionError as e:
                raise PermissionError(f"No se pudo reemplazar '{RESULT_FILE_PATH}'. ¿Está abierto en Excel? Ciérrelo y vuelva a ejecutar.") from e
        finally:
            if os.path.exists(temp_path):
                os.remove(temp_path)
        logger.info(f"Informe generado exitosamente: {RESULT_FILE_PATH}")
        return RESULT_FILE_PATH
    except Exception as e:
        logger.error(f"Ocurrió un error al generar el informe:\n\n {str(e)} \n\n", exc_info=True)
        return None

def kill_process(process):
    """Termina los procesos cuyo nombre sea EXACTAMENTE `process` (antes coincidía por subcadena en nombre y línea de comandos, pudiendo matar procesos ajenos)."""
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
    '''
    Usa el Outlook que ya está abierto si responde por COM (no cierra el del usuario); si no está abierto o no responde,
    lo reinicia y espera (con límite de tiempo) a que responda. Lanza un error claro si no responde.
    '''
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

@log_step("Envío de correo")
def send_mail(start_date, end_date, file_path):
    first_date = start_date.strftime("%d/%m/%Y")
    last_date = end_date.strftime("%d/%m/%Y")
    try:
        logger.info(f"Enviando correo...")
        if not os.path.isfile(file_path):
            raise FileNotFoundError(f"No existe el adjunto: {file_path}")
        outlook = get_outlook()
        mail = outlook.CreateItem(0)
        mail.Attachments.Add(str(file_path))
        mail.Subject = f"REPORTE CRUCE FB03, ZFI Y EINVOICE {first_date} a {last_date}"
        mail.HTMLBody = f"""
        <html>
        <body style="font-family: Calibri; font-size: 12pt;">
            <p>Buen día,</p>

            <p>
            Adjunto encontrarás el archivo correspondiente al cruce de información entre las transacciones 
            <strong>FB03</strong> y <strong>ZFI</strong> de SAP, correspondientes al periodo del <strong>{first_date}</strong> al <strong>{last_date}</strong> comparadas contra el archivo exportado de la aplicación 
            <strong>EINVOICE</strong>.
            </p>

            <p>
            El archivo contiene varias hojas con el siguiente detalle:
            </p>

            <ul>
                <li><strong>FB03</strong>: Información original exportada desde SAP.</li>
                <li><strong>ZFI</strong>: Información depurada de ZFI, incluyendo la validación contra EINVOICE (solo registros encontrados).</li>
                <li><strong>EINVOICE</strong>: Base utilizada como referencia para las validaciones.</li>
                <li><strong>CRUCE FB03-ZFI</strong>: Resultado del cruce entre FB03 y ZFI, posteriormente validado contra EINVOICE. Aquí se incluyen únicamente los registros que coinciden en ambas validaciones.</li>
                <li><strong>NOVEDADES CRUCE</strong>: Registros que presentan inconsistencias:
                    <ul>
                        <li>Documentos que no se encontraron en ZFI.</li>
                        <li>Documentos que no se encontraron en EINVOICE.</li>
                    </ul>
                </li>
                <li><strong>NOVEDADES ZFI</strong>: Registros de ZFI que no presentan coincidencia en EINVOICE.</li>
            </ul>

            <p>
            En términos generales, el proceso realiza:
            </p>

            <ol>
                <li>Validación de documentos de FB03 contra ZFI.</li>
                <li>Validación de los resultados anteriores contra EINVOICE.</li>
                <li>Identificación y separación de novedades en cada etapa del proceso.</li>
            </ol>

            <p>
            Quedo atento(a) a cualquier duda o comentario sobre la información.
            </p>

            <br>

            <p>
            <strong>Analista</strong><br>
            Equipo de Analítica
            </p>

        </body>
        </html>
        """
        mail.To = "manager@example.com"
        mail.CC = "analyst@example.com; controller@example.com"
        # mail.To = "analyst@example.com"
        # mail.CC = "analyst@example.com; analyst@example.com; analyst@example.com"
        to, cc = mail.To, mail.CC
        mail.Send()
        logger.info(f"Correo enviado exitosamente | Para: {to} | CC: {cc} | Adjunto: {os.path.basename(file_path)}")
        return True
    except Exception as e:
        logger.error(f"Ocurrió un error al enviar el correo:\n\n {str(e)} \n\n", exc_info=True)
        return False

# ---LOGGER Y CREDENCIALES---------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------

logger = logging.getLogger(LOGGER_NAME)
config = None
execution_steps = []

# ---FLUJO PRINCIPAL---------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------

def main():
    '''
    Flujo principal de la automatización.
    '''
    global config
    exit_code = 0
    apply_arguments()
    init_logger()
    start = start_execution()
    try:
        if not acquire_bots_lock():
            exit_code = 1
            return exit_code
        try:
            config = load_credentials()
        except Exception as e:
            logger.critical(f"No fue posible cargar las credenciales desde las variables de entorno:\n\n {str(e)} \n\n", exc_info=True)
            exit_code = 1
            return exit_code

        dates = get_dates()
        if dates is None:
            exit_code = 1
            return exit_code
        start_date, end_date = dates

        downloads_ok = True

        if DESCARGAR_INFORMES_SAP or DESCARGAR_INFORME_EINVOICE:
            clean_folder(INPUT_FOLDER_PATH)

        if DESCARGAR_INFORMES_SAP:
            downloads_ok &= download_sap_files(start_date, end_date)
        else:
            skip_step("Descarga informes SAP (FB03 y ZFI)", "DESCARGAR_INFORMES_SAP=False")

        if DESCARGAR_INFORME_EINVOICE:
            downloads_ok &= download_einvoice(start_date, end_date)
        else:
            skip_step("Descarga informe EINVOICE", "DESCARGAR_INFORME_EINVOICE=False")

        report_path = None
        if GENERAR_INFORME:
            if downloads_ok:
                report_path = merge_files()
            else:
                skip_step("Generación de Resultado.xlsx", "falló alguna descarga (se evitaría cruzar información incompleta o vieja)", is_error=True)
        else:
            report_path = existing_report_from_today()

        if ENVIAR_CORREO:
            if report_path:
                if not send_mail(start_date, end_date, report_path):
                    exit_code = 1
            else:
                skip_step("Envío de correo", "no hay un informe válido", is_error=True)
                exit_code = 1
        else:
            skip_step("Envío de correo", "ENVIAR_CORREO=False")

        if not downloads_ok or (GENERAR_INFORME and not report_path):
            exit_code = 1
    except KeyboardInterrupt:
        logger.critical("Ejecución interrumpida manualmente (Ctrl+C).")
        exit_code = 1
    except Exception as e:
        logger.error(f"Ocurrió un error en el flujo principal:\n\n {str(e)} \n\n", exc_info=True)
        exit_code = 1
    finally:
        release_bots_lock()
        end_execution(start, exit_code)
    return exit_code

if __name__ == "__main__":
    sys.exit(main())
