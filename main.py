from __future__ import annotations

import csv
import gc
import re
import shutil
import sys
import os
import time
from datetime import timedelta
from dataclasses import dataclass, asdict
from functools import wraps
from pathlib import Path
from typing import Optional, Callable, Any

import pythoncom
import pywintypes
import win32com.client as win32


# Use the current working directory so the executable finds the
# folders placed alongside the binary ("DPT a modificar", "Nuevos DPT").
# When running from source, this also respects the directory the user
# runs the script from.
BASE_DIR = Path.cwd()
INPUT_DIR = BASE_DIR / "DPT a modificar"
OUTPUT_DIR = BASE_DIR / "Nuevos DPT"
LOG_FILE = BASE_DIR / "log_transaccional_dpt.csv"

DESCRIPTION_SHEET = "DESCRIPCION"
CHANGE_CONTROL_SHEET = "CONTROL DE CAMBIOS"
DROPDOWN_LIST_SHEET = "LISTA DESPLEGABLE"

COMPETENCY_SHEETS = {
    "LIDER ESTRATEGICO": "COMPETENCIAS LIDER ESTRATEGICO",
    "LIDER TACTICO": "COMPETENCIAS LIDER TACTICO",
    "TACTICO": "COMPETENCIAS TACTICO",
    "COMERCIAL": "COMPETENCIAS COMERCIAL",
    "OPERATIVO": "COMPETENCIAS OPERATIVO",
}

ALL_SHEETS_TO_COPY = [CHANGE_CONTROL_SHEET, *COMPETENCY_SHEETS.values()]

A2_EXPECTED_VALUE = (
    "Versión: 003                Emisión: 03/03/2017                          "
    "Vigencia:   29/04/2026                          Página 1 de 2"
)

FORMULA_LINKS = {
    "C5": "=DESCRIPCION!C5",
    "C6": "=DESCRIPCION!C6",
    "C7": "=DESCRIPCION!C7",
    "C8": "=DESCRIPCION!C8",
    "C9": "=DESCRIPCION!C9",
}

EXCEL_EXTENSIONS = {".xlsx", ".xlsm", ".xls"}

# Tamaño de bloque recomendado para evitar saturación COM con Excel.
BATCH_SIZE = 5
COM_RETRIES = 8
COM_RETRY_WAIT_SECONDS = 1.25
SAVE_PAUSE_SECONDS = 0.2

ROLE_KEYWORDS = {
    "LIDER ESTRATEGICO": [ #Nivel 8, 7 y 6
        "vicepresidente", #No mover
        "vp",
        "director", #No mover
        "gerente", #No mover
        "jefe zonal", #No mover (instrucción de Rafa)
        "data lead", #Agregado
        "chief" #Agregado
    ],
    "TACTICO": [ #Nivel 4
        "coordinador", #No mover (de área)
        "supervisor", #No mover
        "profesional", #No mover
        "analista", #No mover
        "asistente", #Duda
        "diseñador", #No mover
        "disenador",
        "visual", #No mover (instrucción de Rafa)
        "abogado", #Agregado
        "ingeniero", #Agregado (duda con junior)
        "jefe", #Movido desde lider estrategico (engloba a jefes operativos y posiblemente de área)
        "product owner", #Agregado
        "administrador", #Agregado
        "copy", #Agregado
        "desarrollador", #Agregado
        "cientifico" #Agregado
    ],
    "OPERATIVO": [ #Nivel 3
        "agente", #No mover
        "gestor", #No mover
        "cajero", #No mover
        "auxiliar", #No mover
        "conductor", #No mover
        "tecnico", #No mover
        "técnico",
        "operador" #Agregado
        "pasante", #Agregado
        "practicante", #Agregado
        "aprendiz", #Agregado
    ],
    "LIDER TACTICO": [ #Nivel 5
        "jefe de tienda", #No mover (instrucción de Rafa)
        "jefe de punto", #No mover (instrucción de Rafa, se quitó "de financiación")
        "jefe de area", #Agregado (intento de match)
        "jefe de área",
        "team leader", #Agregado
        "auditor", #Agregado
        "especialista", #Movido desde táctico
    ],
    "COMERCIAL": [ #Nivel comercial
        "vendedor", #No mover (instrucción de Rafa)
        "asesor de punto de financiacion", #No mover (instrucción de Rafa)
        "asesor de punto de financiación",
        "asesor de venta",
        "asesor de ventas",
        "asesor comercial",
        "asesor", #Agregado (engloba todos los tipos de asesores)
    ],
}

ROLE_PRIORITY = ["LIDER ESTRATEGICO", "LIDER TACTICO", "COMERCIAL", "TACTICO", "OPERATIVO"]


@dataclass
class ProcessingLog:
    nombre_dpt_editado: str
    ruta_relativa_origen: str
    archivo_formato_origen: str = ""
    cambio_a2_exitoso: str = "NO"
    rol_encontrado: str = "NO"
    tipo_rol: str = ""
    cambio_c9_exitoso: str = "NO"
    control_de_cambios_pegado: str = "NO"
    competencias_pegadas: str = "NO"
    enlaces_competencias_correctos: str = "NO"
    estado: str = "FALLIDO"
    observaciones: str = ""

#Manejo de Excel
def is_com_rejected_error(exc: Exception) -> bool:
    if isinstance(exc, pywintypes.com_error) and exc.args and exc.args[0] == -2147418111:
        return True
    text = str(exc).lower()
    return "-2147418111" in text or "rechazada" in text or "rejected" in text


def com_retry(func: Callable[..., Any]) -> Callable[..., Any]:
    @wraps(func)
    def wrapper(*args, **kwargs):
        last_exc = None
        for attempt in range(1, COM_RETRIES + 1):
            try:
                pythoncom.PumpWaitingMessages()
                return func(*args, **kwargs)
            except pywintypes.com_error as exc:
                last_exc = exc
                if not is_com_rejected_error(exc):
                    raise
                time.sleep(COM_RETRY_WAIT_SECONDS * attempt)
                pythoncom.PumpWaitingMessages()
            except Exception as exc:
                last_exc = exc
                if not is_com_rejected_error(exc):
                    raise
                time.sleep(COM_RETRY_WAIT_SECONDS * attempt)
                pythoncom.PumpWaitingMessages()
        raise last_exc
    return wrapper


@com_retry
def excel_open_workbook(excel_app, file_path: Path, read_only: bool = False):
    return excel_app.Workbooks.Open(str(file_path), UpdateLinks=0, ReadOnly=read_only)


@com_retry
def excel_save_workbook(workbook) -> None:
    workbook.Save()


@com_retry
def excel_close_workbook(workbook, save_changes: bool) -> None:
    workbook.Close(SaveChanges=save_changes)


@com_retry
def excel_quit(excel_app) -> None:
    excel_app.Quit()


def create_excel_app():
    excel_app = win32.DispatchEx("Excel.Application")
    time.sleep(3.0)
    excel_app.Visible = False
    excel_app.DisplayAlerts = False
    excel_app.AskToUpdateLinks = False
    excel_app.EnableEvents = False
    try:
        excel_app.ScreenUpdating = False
        excel_app.Calculation = -4135  # xlCalculationManual
    except Exception:
        pass
    return excel_app


def close_excel_app(excel_app, source_workbook=None) -> None:
    if source_workbook is not None:
        try:
            excel_close_workbook(source_workbook, False)
        except Exception:
            pass
    if excel_app is not None:
        try:
            excel_app.DisplayAlerts = False
            excel_app.EnableEvents = False
            excel_quit(excel_app)
        except Exception:
            pass
    gc.collect()
    time.sleep(1)


#Utils

def normalize_text(value: object) -> str:
    if value is None:
        return ""
    text = str(value).strip().lower()
    replacements = {"á": "a", "é": "e", "í": "i", "ó": "o", "ú": "u", "ü": "u"}
    for old, new in replacements.items():
        text = text.replace(old, new)
    return re.sub(r"\s+", " ", text)


def normalize_sheet_name(value: object) -> str:
    return normalize_text(value).replace("_", " ")


def keyword_pattern(keyword: str) -> re.Pattern:
    normalized = normalize_text(keyword)
    words = normalized.split()
    base = r"\s+".join(re.escape(word) for word in words)
    last_word = words[-1] if words else ""
    if last_word.endswith("z"):
        suffix = r"(?:ces)?"
    elif last_word.endswith(("r", "l", "n", "d")):
        suffix = r"(?:es)?"
    elif last_word.endswith("e"):
        suffix = r"(?:s)?"
    else:
        suffix = r"(?:s|es)?"
    if len(words) == 1:
        return re.compile(rf"(?<!\w){base}{suffix}(?!\w)", re.IGNORECASE)
    return re.compile(rf"(?<!\w){base}(?!\w)", re.IGNORECASE)


def detect_role(job_title: object) -> Optional[str]:
    normalized_title = normalize_text(job_title)
    if not normalized_title:
        return None
    for role in ROLE_PRIORITY:
        for keyword in ROLE_KEYWORDS[role]:
            if keyword_pattern(keyword).search(normalized_title):
                return role
    return None


def find_source_format_file() -> Path:
    candidates = []
    for extension in EXCEL_EXTENSIONS:
        candidates.extend(BASE_DIR.glob(f"Formato DPT V3*{extension}"))
    candidates = [path for path in candidates if path.is_file() and not path.name.startswith("~$")]
    if not candidates:
        raise FileNotFoundError("No se encontró ningún archivo tipo 'Formato DPT V3*.xlsx/.xlsm/.xls'.")
    candidates.sort(key=lambda path: (path.name != "Formato DPT V3.xlsx", -path.stat().st_mtime))
    return candidates[0]


def is_excel_file(path: Path) -> bool:
    return path.is_file() and path.suffix.lower() in EXCEL_EXTENSIONS and not path.name.startswith("~$")


@com_retry
def workbook_sheet_names(workbook) -> list[str]:
    return [workbook.Worksheets(index).Name for index in range(1, workbook.Worksheets.Count + 1)]


@com_retry
def get_sheet(workbook, sheet_name: str):
    wanted = normalize_sheet_name(sheet_name)
    available = workbook_sheet_names(workbook)
    for current_name in available:
        if normalize_sheet_name(current_name) == wanted:
            return workbook.Worksheets(current_name)
    raise ValueError(f"No existe la hoja requerida: {sheet_name}. Hojas disponibles: {available}")


def sheet_exists(workbook, sheet_name: str) -> bool:
    try:
        get_sheet(workbook, sheet_name)
        return True
    except Exception:
        return False


@com_retry
def delete_all_sheets_except(workbook, sheets_to_keep: list[str]) -> None:
    actual_keep_names = []
    for name in sheets_to_keep:
        try:
            # Obtenemos el nombre exacto tal como está en Excel para evitar errores de mayúsculas/espacios
            sheet = get_sheet(workbook, name)
            actual_keep_names.append(sheet.Name)
        except Exception:
            # Si la hoja no existe en el archivo actual, simplemente la ignoramos
            pass

    for index in range(workbook.Worksheets.Count, 0, -1):
        sheet = workbook.Worksheets(index)
        if sheet.Name not in actual_keep_names:
            sheet.Delete()


def copy_sheet_from_source(source_workbook, destination_workbook, sheet_name: str) -> tuple[bool, str]:
    try:
        if not sheet_exists(source_workbook, sheet_name):
            return False, f"No existe en Formato DPT V3: {sheet_name}"
        _copy_sheet_from_source_com(source_workbook, destination_workbook, sheet_name)
        expected_name = sheet_name[:31]
        if not sheet_exists(destination_workbook, expected_name):
            return False, (
                f"La hoja se copió, pero no quedó con el nombre esperado: {expected_name}. "
                f"Hojas destino: {workbook_sheet_names(destination_workbook)}"
            )
        return True, ""
    except Exception as exc:
        return False, f"Error copiando {sheet_name}: {exc}"


@com_retry
def _copy_sheet_from_source_com(source_workbook, destination_workbook, sheet_name: str) -> None:
    source_sheet = get_sheet(source_workbook, sheet_name)
    destination_workbook.Activate()
    
    # Tomar "foto" de las hojas existentes antes de copiar
    names_before = {destination_workbook.Sheets(i).Name for i in range(1, destination_workbook.Sheets.Count + 1)}
    
    destination_count_before = destination_workbook.Sheets.Count
    after_sheet = destination_workbook.Sheets(destination_count_before)
    
    # Pegar la hoja
    source_sheet.Copy(None, after_sheet)
    
    destination_workbook.Activate()
    
    # Tomar "foto" después de copiar y buscar la hoja intrusa
    names_after = {destination_workbook.Sheets(i).Name for i in range(1, destination_workbook.Sheets.Count + 1)}
    new_names = names_after - names_before
    
    if not new_names:
        raise RuntimeError(f"Excel no confirmó el copiado de la hoja: {sheet_name}")
        
    # Obtener con precisión la hoja nueva sin importar en qué índice la ocultó Excel
    new_sheet_name = new_names.pop()
    copied_sheet = destination_workbook.Sheets(new_sheet_name)
    
    expected_name = sheet_name[:31]
    if normalize_sheet_name(copied_sheet.Name) != normalize_sheet_name(expected_name):
        try:
            copied_sheet.Name = expected_name
        except Exception:
            pass


@com_retry
def hide_sheet(workbook, sheet_name: str) -> None:
    get_sheet(workbook, sheet_name).Visible = 0


@com_retry
def show_sheet(workbook, sheet_name: str) -> None:
    get_sheet(workbook, sheet_name).Visible = -1


@com_retry
def get_cell_value(sheet, cell_address: str) -> Any:
    return sheet.Range(cell_address).Value


@com_retry
def set_cell_value(sheet, cell_address: str, value: Any) -> None:
    sheet.Range(cell_address).Value = value


@com_retry
def validate_competency_formulas(workbook) -> bool:
    for sheet_name in COMPETENCY_SHEETS.values():
        if not sheet_exists(workbook, sheet_name):
            return False
        sheet = get_sheet(workbook, sheet_name)
        for cell_address, expected_formula in FORMULA_LINKS.items():
            current_formula = str(sheet.Range(cell_address).Formula).strip()
            if current_formula.upper() != expected_formula.upper():
                return False
    return True


def update_competency_formulas(workbook) -> bool:
    try:
        _update_competency_formulas_com(workbook)
        return validate_competency_formulas(workbook)
    except Exception:
        return False


@com_retry
def _update_competency_formulas_com(workbook) -> None:
    for sheet_name in COMPETENCY_SHEETS.values():
        sheet = get_sheet(workbook, sheet_name)
        for cell_address, formula in FORMULA_LINKS.items():
            sheet.Range(cell_address).Formula = formula


def configure_competency_visibility(workbook, role: Optional[str]) -> None:
    visible_sheet = COMPETENCY_SHEETS.get(role or "")
    for sheet_name in COMPETENCY_SHEETS.values():
        if not sheet_exists(workbook, sheet_name):
            continue
        if sheet_name == visible_sheet:
            show_sheet(workbook, sheet_name)
        else:
            hide_sheet(workbook, sheet_name)


def write_logs(logs: list[ProcessingLog]) -> None:
    LOG_FILE.parent.mkdir(parents=True, exist_ok=True)
    fieldnames = list(ProcessingLog("", "").__dict__.keys())
    with LOG_FILE.open("w", newline="", encoding="utf-8-sig") as csv_file:
        writer = csv.DictWriter(csv_file, fieldnames=fieldnames, delimiter=";")
        writer.writeheader()
        for row in logs:
            writer.writerow(asdict(row))


#Main

def process_dpt_file(excel_app, source_workbook, source_format_file: Path, input_file: Path, is_retry: bool = False) -> ProcessingLog:
    relative_path = input_file.relative_to(INPUT_DIR)
    output_file = OUTPUT_DIR / relative_path
    output_file.parent.mkdir(parents=True, exist_ok=True)
    log = ProcessingLog(input_file.name, str(relative_path.parent), archivo_formato_origen=source_format_file.name)
    workbook = None
    observations = []
    
    if is_retry:
        observations.append("[REINTENTO]")

    try:
        shutil.copy2(input_file, output_file)
        workbook = excel_open_workbook(excel_app, output_file, read_only=False)
        description_sheet = get_sheet(workbook, DESCRIPTION_SHEET)

        set_cell_value(description_sheet, "A2", A2_EXPECTED_VALUE)
        log.cambio_a2_exitoso = "SI" if get_cell_value(description_sheet, "A2") == A2_EXPECTED_VALUE else "NO"

        original_job_title = get_cell_value(description_sheet, "C6")
        uppercase_job_title = str(original_job_title or "").upper()
        set_cell_value(description_sheet, "C6", uppercase_job_title)

        role = detect_role(uppercase_job_title)
        if role:
            log.rol_encontrado = "SI"
            log.tipo_rol = role
            set_cell_value(description_sheet, "C9", role)
            log.cambio_c9_exitoso = "SI" if str(get_cell_value(description_sheet, "C9")).strip().upper() == role else "NO"
        else:
            log.rol_encontrado = "NO"
            log.tipo_rol = "NO ENCONTRADO"
            observations.append(f"No se encontró rol para el cargo en C6: {uppercase_job_title}")

        delete_all_sheets_except(workbook, [DESCRIPTION_SHEET, DROPDOWN_LIST_SHEET])

        copied_sheets = {}
        for sheet_name in ALL_SHEETS_TO_COPY:
            copied, message = copy_sheet_from_source(source_workbook, workbook, sheet_name)
            copied_sheets[sheet_name] = copied
            if message:
                observations.append(message)

        if copied_sheets.get(CHANGE_CONTROL_SHEET):
            hide_sheet(workbook, CHANGE_CONTROL_SHEET)
            log.control_de_cambios_pegado = "SI"

        competencies_copied = all(copied_sheets.get(sheet_name, False) for sheet_name in COMPETENCY_SHEETS.values())
        log.competencias_pegadas = "SI" if competencies_copied else "NO"

        if competencies_copied:
            configure_competency_visibility(workbook, role)
            log.enlaces_competencias_correctos = "SI" if update_competency_formulas(workbook) else "NO"

        excel_save_workbook(workbook)
        time.sleep(SAVE_PAUSE_SECONDS)

        validations = [
            log.cambio_a2_exitoso == "SI",
            log.rol_encontrado == "SI",
            log.cambio_c9_exitoso == "SI",
            log.control_de_cambios_pegado == "SI",
            log.competencias_pegadas == "SI",
            log.enlaces_competencias_correctos == "SI",
        ]

        log.estado = "EXITOSO" if all(validations) else "PROCESADO CON NOVEDADES"
        log.observaciones = " | ".join(observations)

    except Exception as exc:
        log.estado = "FALLIDO"
        observations.append(str(exc))
        log.observaciones = " | ".join(observations)

    finally:
        if workbook is not None:
            try:
                excel_close_workbook(workbook, True)
            except Exception:
                pass
        workbook = None
        gc.collect()

    return log


def process_batch(files_batch: list[Path], source_format_file: Path, existing_logs: list[ProcessingLog], is_retry: bool = False) -> list[Path]:
    excel_app = None
    source_workbook = None
    failed_files = []
    try:
        excel_app = create_excel_app()
        source_workbook = excel_open_workbook(excel_app, source_format_file, read_only=True)
        print(f"Archivo Formato DPT V3 usado: {source_format_file.name}")
        print(f"Hojas detectadas: {workbook_sheet_names(source_workbook)}")

        for input_file in files_batch:
            print(f"{'[REINTENTO] ' if is_retry else ''}Procesando: {input_file.name}")
            log = process_dpt_file(excel_app, source_workbook, source_format_file, input_file, is_retry)
            
            if log.estado == "FALLIDO":
                failed_files.append(input_file)
                
            existing_logs.append(log)
            write_logs(existing_logs)  # Guarda avance incremental por seguridad.

    finally:
        close_excel_app(excel_app, source_workbook)

    return failed_files


def run() -> None:
    if not INPUT_DIR.exists():
        raise FileNotFoundError(f"No existe la carpeta de entrada: {INPUT_DIR}")

    source_format_file = find_source_format_file()
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    files_to_process = [path for path in INPUT_DIR.rglob("*") if is_excel_file(path)]

    if not files_to_process:
        print("No se encontraron archivos Excel para procesar.")
        write_logs([])
        return

    logs: list[ProcessingLog] = []
    pythoncom.CoInitialize()
    all_failed_files = []

    try:
        total = len(files_to_process)
        for start in range(0, total, BATCH_SIZE):
            end = min(start + BATCH_SIZE, total)
            print(f"\nProcesando bloque {start + 1}-{end} de {total}")
            failed_in_batch = process_batch(files_to_process[start:end], source_format_file, logs)
            all_failed_files.extend(failed_in_batch)

        # Para reintentos
        if all_failed_files:
            print(f"\n{'='*50}")
            print(f"[{len(all_failed_files)} ARCHIVOS FALLIDOS] Iniciando fase de reintentos...")
            print(f"{'='*50}")
            total_retries = len(all_failed_files)
            for start in range(0, total_retries, BATCH_SIZE):
                end = min(start + BATCH_SIZE, total_retries)
                print(f"\nReintentando bloque {start + 1}-{end} de {total_retries}")
                process_batch(all_failed_files[start:end], source_format_file, logs, is_retry=True)

    finally:
        pythoncom.CoUninitialize()
        write_logs(logs)

    print(f"\nProceso finalizado. Archivos procesados en primera pasada: {total}. Reintentos ejecutados: {len(all_failed_files)}")
    print(f"Log generado en: {LOG_FILE}")
    print(f"Salida generada en: {OUTPUT_DIR}")


if __name__ == "__main__":
    start_time = time.time()
    try:
        run()
    except Exception as error:
        print(f"Error crítico: {error}", file=sys.stderr)
        sys.exit(1)
    finally:
        elapsed_time = time.time() - start_time
        formatted_time = timedelta(seconds=int(elapsed_time))
        print(f"\n[INFO] Tiempo total de ejecución: {formatted_time}\n")

        # Mantener la consola abierta cuando el usuario ejecuta el .exe por doble clic.
        # - Si la variable de entorno `DPT_EDITOR_PAUSE` está definida (1/true), siempre pausa.
        # - Si se ejecuta como binario congelado (PyInstaller) y no hay TTY (doble clic), pausa.
        try:
            pause_env = os.environ.get("DPT_EDITOR_PAUSE", "")
            if pause_env.lower() in ("1", "true", "yes"):
                input("Presiona Enter para salir...")
            elif getattr(sys, "frozen", False) and not sys.stdin.isatty():
                input("Presiona Enter para salir...")
        except Exception:
            pass