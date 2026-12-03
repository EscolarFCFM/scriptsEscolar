import re
import os
from collections import defaultdict
import openpyxl
from PySide6.QtWidgets import (
    QApplication, QWidget, QVBoxLayout, QPushButton,
    QFileDialog, QTextEdit, QLabel, QProgressDialog
)
from PySide6.QtCore import Qt
from datetime import datetime, timedelta

# --- Funciones auxiliares ---

def normalizar_empleado_nombre(nombre_empleado):
    """Normaliza el nombre del empleado para la ordenación alfabética."""
    return str(nombre_empleado).strip().upper()

def normalizar_dias(dias_str):
    """
    Normaliza los días de la semana (ej. '1' a 'LU', '12345' a ['LU', 'MA', 'MI', 'JU', 'VI']).
    Devuelve una lista de abreviaturas de días.
    """
    dias_mapa = {
        '1': 'LU', '2': 'MA', '3': 'MI', '4': 'JU', '5': 'VI', '6': 'SA', '7': 'DO'
    }

    if isinstance(dias_str, (int, float)):
        dias_str = str(int(dias_str))

    dias_str = dias_str.strip().upper()

    # Si es "12345" o "L-V", devuelve la lista de días individuales de Lunes a Viernes
    if dias_str == "12345" or dias_str == "L-V" or dias_str == "LU-VI":
        return ['LU', 'MA', 'MI', 'JU', 'VI']

    dias_list = []
    # Comprobar si ya está en formato abreviado (ej. "LU,MA")
    if re.match(r"^[A-Z]{2}(,[A-Z]{2})*$", dias_str):
        parts = dias_str.split(',')
        for part in parts:
            if part:
                dias_list.append(part.strip())
    else: # Asumir formato numérico (ej. "23", "4", "135")
        for char in dias_str:
            if char in dias_mapa:
                dias_list.append(dias_mapa[char])

    # Devolver una lista ordenada y sin duplicados de abreviaturas de días
    return sorted(list(set(dias_list)))

# --- Nueva lógica para consolidar horarios ---

def time_to_minutes(time_obj):
    """Convierte un objeto time a minutos desde la medianoche."""
    return time_obj.hour * 60 + time_obj.minute

def minutes_to_time(minutes):
    """Convierte minutos desde la medianoche a un objeto time."""
    hours = minutes // 60
    mins = minutes % 60
    return datetime(1, 1, 1, hours, mins).time()

def parse_time_str(time_str):
    """Parsea una cadena de hora (HH:MM o HH:M) a un objeto time."""
    try:
        # Intentar con HH:MM
        return datetime.strptime(time_str, '%H:%M').time()
    except ValueError:
        try:
            # Intentar con HH:M y añadir un '0' para el minuto si es necesario
            parts = time_str.split(':')
            if len(parts) == 2 and len(parts[1]) == 1:
                time_str = f"{parts[0]}:0{parts[1]}"
            return datetime.strptime(time_str, '%H:%M').time()
        except ValueError:
            return None

def calculate_duration_in_hours(start_time_str, end_time_str):
    """
    Calcula la duración en horas entre dos cadenas de tiempo (HH:MM).
    Retorna 0.5 si es un bloque de 30 minutos, o la duración real en horas.
    """
    start_time_obj = parse_time_str(start_time_str)
    end_time_obj = parse_time_str(end_time_str)

    if start_time_obj and end_time_obj:
        start_minutes = time_to_minutes(start_time_obj)
        end_minutes = time_to_minutes(end_time_obj)

        duration_minutes = end_minutes - start_minutes
        if duration_minutes < 0: # Manejar casos donde la hora de fin es al día siguiente (ej. 23:00-01:00)
            duration_minutes += 24 * 60 # Sumar un día en minutos

        return duration_minutes / 60.0
    return 0.0

def consolidate_time_ranges(time_entries):
    """
    Consolida una lista de entradas de tiempo (hora_inicio_str, hora_fin_str) en rangos fusionados.
    Ej: [('13:00', '13:30'), ('13:30', '14:00'), ('15:00', '15:30')] -> [('13:00', '14:00'), ('15:00', '15:30')]
    """
    if not time_entries:
        return [], 0.0 # Retorna rangos y duración total

    # Convertir a minutos para facilitar la aritmética
    parsed_entries = []
    for start_str, end_str in time_entries:
        start_min_obj = parse_time_str(start_str)
        end_min_obj = parse_time_str(end_str)
        if start_min_obj and end_min_obj:
            parsed_entries.append((time_to_minutes(start_min_obj), time_to_minutes(end_min_obj)))
        else:
            # Si no se puede parsear, ignorar o manejar como error
            continue

    if not parsed_entries: # Podría estar vacía si ninguna entrada pudo parsearse
        return [], 0.0

    parsed_entries.sort() # Ordenar por hora de inicio

    merged_ranges = []
    current_start, current_end = parsed_entries[0]

    for i in range(1, len(parsed_entries)):
        next_start, next_end = parsed_entries[i]
        # Si el siguiente rango se superpone o es contiguo (media hora de diferencia)
        if next_start <= current_end + 30: # 30 minutos es el tamaño de un bloque
            current_end = max(current_end, next_end)
        else:
            merged_ranges.append((current_start, current_end))
            current_start, current_end = next_start, next_end
    merged_ranges.append((current_start, current_end)) # Añadir el último rango

    # Calcular la duración total de los rangos consolidados
    total_duration_minutes = 0
    for start_min, end_min in merged_ranges:
        duration = end_min - start_min
        if duration < 0: # Manejar rangos que cruzan la medianoche
            duration += 24 * 60
        total_duration_minutes += duration

    # Convertir de nuevo a formato HH:MM
    formatted_ranges = []
    for start_min, end_min in merged_ranges:
        start_time = minutes_to_time(start_min)
        end_time = minutes_to_time(end_min)
        
        # Si el rango es de 30 minutos (bloque de tiempo único), se muestra como un rango
        if (end_min - start_min) == 30:
             formatted_ranges.append(f"{start_time.strftime('%H:%M')}-{end_time.strftime('%H:%M')}")
        # Si el inicio y fin son el mismo punto (no un rango de tiempo, solo un instante)
        elif start_min == end_min:
            formatted_ranges.append(f"{start_time.strftime('%H:%M')}")
        # Si es un rango más largo
        else:
            formatted_ranges.append(f"{start_time.strftime('%H:%M')}-{end_time.strftime('%H:%M')}")
    
    return formatted_ranges, total_duration_minutes / 60.0 # Retorna rangos y duración total en horas

def consolidate_materia_entries(materia_entries):
    """
    Consolida múltiples entradas de la misma materia/grupo/maestro/salón/plan
    en una única entrada con un horario consolidado, incluyendo la consolidación LU-VI.
    También calcula las "Horas Clase" para la materia.
    """
    if not materia_entries:
        return None

    # Tomar los datos base de la primera entrada (asumiendo que son consistentes)
    base_entry = materia_entries[0].copy()
    
    # Agrupar horarios por día de la semana
    horarios_por_dia = defaultdict(list) # {'LU': [('10:00', '10:30'), ('11:00', '11:30')], ...}

    for entry in materia_entries:
        # normalizar_dias ahora devuelve una lista de abreviaturas de días
        dias_normalizados = normalizar_dias(entry['dias']) 
        hora_inicio_str = entry['hora']
        
        # Calcular la hora de fin asumiendo bloques de 30 minutos
        hora_inicio_dt_obj = parse_time_str(hora_inicio_str)
        if hora_inicio_dt_obj:
            hora_inicio_dt = datetime.combine(datetime.min, hora_inicio_dt_obj)
            hora_fin_dt = hora_inicio_dt + timedelta(minutes=30) # Cada entrada es un bloque de 30 min
            hora_fin_str = hora_fin_dt.strftime('%H:%M')
        else:
            hora_fin_str = hora_inicio_str # Fallback si la hora no es válida
        
        for dia_abr in dias_normalizados:
            if dia_abr: # Asegurarse de que no sea una cadena vacía
                horarios_por_dia[dia_abr].append((hora_inicio_str, hora_fin_str))

    # Calcular los rangos consolidados para cada día individual primero
    temp_day_schedules = {}
    dias_ordenados = ['LU', 'MA', 'MI', 'JU', 'VI', 'SA', 'DO']
    total_class_hours = 0.0

    for dia_abr in dias_ordenados:
        if dia_abr in horarios_por_dia:
            ranges, duration_for_day = consolidate_time_ranges(horarios_por_dia[dia_abr])
            if ranges:
                temp_day_schedules[dia_abr] = ', '.join(ranges)
                total_class_hours += duration_for_day # Sumar la duración de cada día

    consolidated_horarios_str_list = []

    # Intentar consolidar LU-VI
    lu_vi_individual_days = ['LU', 'MA', 'MI', 'JU', 'VI']
    
    # Comprobar si todos los días LU-VI existen y tienen horarios idénticos
    can_consolidate_lu_vi = True
    consolidated_lu_vi_times = ""

    if all(day in temp_day_schedules for day in lu_vi_individual_days):
        first_day_schedule = temp_day_schedules[lu_vi_individual_days[0]]
        for day in lu_vi_individual_days:
            if temp_day_schedules[day] != first_day_schedule:
                can_consolidate_lu_vi = False
                break
        if can_consolidate_lu_vi:
            consolidated_lu_vi_times = first_day_schedule
    else:
        can_consolidate_lu_vi = False

    if can_consolidate_lu_vi:
        consolidated_horarios_str_list.append(f"LU-VI: {consolidated_lu_vi_times}")
        # Añadir los días restantes (SA, DO) si existen
        for day in ['SA', 'DO']:
            if day in temp_day_schedules:
                consolidated_horarios_str_list.append(f"{day}: {temp_day_schedules[day]}")
    else:
        # Si no se puede consolidar LU-VI, añadir todos los horarios de días individuales en orden
        for day in dias_ordenados:
            if day in temp_day_schedules:
                consolidated_horarios_str_list.append(f"{day}: {temp_day_schedules[day]}")


    # Normalizar salones, quitando espacios extra pero conservando separación
    salones_raw = [entry['salon'].strip().upper() for entry in materia_entries if entry['salon'].strip()]

    # Separar múltiples salones en una sola entrada (por espacios), y agrupar únicos
    salones_separados = set()
    for s in salones_raw:
        salones_separados.update(s.split())

    # Ordenar y unir en una cadena unificada
    base_entry['salon'] = ' '.join(sorted(salones_separados))

    

    base_entry['horario_consolidado'] = '; '.join(consolidated_horarios_str_list)
    base_entry['horas_clase'] = round(total_class_hours, 2) # Añadir las horas de clase

    # Eliminar campos originales que ahora están consolidados o no son necesarios
    del base_entry['hora']
    del base_entry['dias']
    
    return base_entry


# --- Funciones de parseo ---

def extraer_plan_de_nombre(filepath):
    """
    Obtiene el plan a partir del nombre del archivo.
      "420.txt"          -> "420"
      "440 NE.txt"       -> "440 NE"
      "Plan 420 Mod 1.txt" -> "420"   (formato anterior)
    Si no hay ningún número en el nombre devuelve "N/A".
    """
    stem = os.path.splitext(os.path.basename(filepath))[0].strip()

    # Formato anterior: "Plan 420 ..."
    m = re.search(r"Plan\s+(\d+)", stem, re.IGNORECASE)
    if m:
        return m.group(1)

    # Formato actual: número al inicio, con sufijo opcional (ej. "NE")
    m = re.match(r"^(\d+)(?:[\s_\-]+([A-Za-z]+))?", stem)
    if m:
        return f"{m.group(1)} {m.group(2).upper()}" if m.group(2) else m.group(1)

    return "N/A"

def parse_txt_file(filepath, output_widget=None):
    """
    Parsea un archivo TXT con el formato de horario docente especificado.
    Extrae el número y nombre del empleado, y los detalles de las materias.
    Además, extrae el "Plan" del nombre del archivo.
    Devuelve la data parseada y un set de todos los maestros detectados.
    """
    if output_widget:
        output_widget.append(f"DEBUG: Iniciando parseo de {os.path.basename(filepath)}")

    docentes_data = defaultdict(list)
    all_detected_maestros_info = set() # (nombre_empleado_full, num_empleado_raw, nombre_empleado_raw)

    current_num_empleado = None
    current_nombre_empleado_raw = None
    current_cve_materia = None
    current_nombre_materia = None
    
    plan = extraer_plan_de_nombre(filepath)

    try:
        with open(filepath, 'r', encoding='utf-8', errors='ignore') as file:
            lines = file.readlines()

        for line_num, line in enumerate(lines):
            original_line = line.strip('\r\n')

            # 1. Detectar "Numero de Empleado:"
            emp_match = re.search(r"Numero de Empleado:\s*([A-Z0-9]+)\s+(.+)", line, re.IGNORECASE)
            if emp_match:
                current_num_empleado = emp_match.group(1).strip().upper()
                current_nombre_empleado_raw = emp_match.group(2).strip()
                current_nombre_empleado_full = f"{current_nombre_empleado_raw} ({current_num_empleado})"
                all_detected_maestros_info.add((current_nombre_empleado_full, current_num_empleado, current_nombre_empleado_raw))
                # Resetear CVE y Nombre de Materia para un nuevo empleado
                current_cve_materia = None
                current_nombre_materia = None
                continue

            # 2. Saltar líneas de encabezado, separadores o pies de página irrelevantes
            if (
                "FASE CVE MATERIA" in line or
                "----------------" in line or
                "Dias: 1 =" in line or
                "Pag" in line or
                '\f' in line or
                "PERIODO:" in line or
                "DIRECTOR" in line.upper() or
                "FACULTAD DE CIENCIAS" in line.upper() or
                "HORARIO DOCENTE" in line.upper() or
                not line.strip()
            ):
                continue

            # 3. Intentar extraer datos de materia (puede ser una línea completa o una continuación)
            # Regex más flexible para la hora (\d{1,2}:\d{1,2})
            # CVE y Nombre de Materia son opcionales en el match para que capture líneas de continuación
            # Se ha mejorado para manejar la CVE y el nombre de la materia de forma más robusta,
            # y se usa re.IGNORECASE para la coincidencia de letras mayúsculas/minúsculas.
            line_data_match = re.match(
                r"^\s*(?:\d{2}\s+)?(?:([A-Z0-9]{3,}|[A-Z][0-9]{2})\s+)?(.*?)\s+([A-Z0-9]{2,4})\s+(\d{1,2}:\d{1,2})\s+([A-Z0-9]+)\s+(.+)$",
                line,
                re.IGNORECASE # <-- Nuevo: hace la regex insensible a mayúsculas/minúsculas
            )
            
            if line_data_match:
                # Los grupos se obtendrán según la nueva regex
                # Grupo 1: CVE (si está presente), Grupo 2: Nombre de la materia (si está presente)
                # Grupo 3: Grupo de la clase, Grupo 4: Hora, Grupo 5: Días, Grupo 6: Salón
                cve_candidate, nombre_candidate, grupo_raw, hora_raw, dias_raw, salon_raw = line_data_match.groups()
                
                # Actualizar current_cve_materia y current_nombre_materia SOLO si se encuentran nuevos valores
                # o si aún no se han establecido para la materia actual.
                if cve_candidate and cve_candidate.strip():
                    current_cve_materia = cve_candidate.strip()
                
                # Limpiar el nombre de la materia: quitar posibles números iniciales de fase y espacios
                nombre_materia_cleaned = re.sub(r"^\s*\d+\s*", "", (nombre_candidate or "")).strip()
                if nombre_materia_cleaned: # Solo actualizar si el nombre limpio no está vacío
                    current_nombre_materia = nombre_materia_cleaned

                # Si tenemos todos los datos necesarios para una entrada de materia
                # Usar current_cve_materia y current_nombre_materia para asegurar continuidad
                if current_num_empleado and current_nombre_empleado_raw and current_cve_materia and current_nombre_materia and grupo_raw and hora_raw:
                    docentes_data[f"{current_nombre_empleado_raw} ({current_num_empleado})"].append({
                        "num_empleado": current_num_empleado,
                        "cve_materia": current_cve_materia,
                        "nombre_materia": current_nombre_materia,
                        "grupo": grupo_raw.strip(),
                        "hora": hora_raw.strip(),
                        "dias": dias_raw.strip(),
                        "salon": salon_raw.strip(),
                        "plan": plan
                    })
                else:
                    if output_widget:
                        output_widget.append(f"DEBUG: LÍNEA NO AÑADIDA (faltan datos o contexto previo): '{original_line}' -> Maestro='{current_nombre_empleado_raw}' CVE='{current_cve_materia}', Nombre='{current_nombre_materia}'")

            else: # Si no coincide con el patrón de datos, es una línea no reconocida
                if output_widget:
                    #output_widget.append(f"DEBUG: LÍNEA NO RECONOCIDA: '{original_line}'")
                    pass

    except Exception as e:
        if output_widget:
            output_widget.append(f"ERROR: Fallo al leer o parsear el archivo {filepath}: {e}")
        return [], [] # Devolver listas vacías en caso de error

    flattened_data = []
    for nombre_emp_full_key, materias_list in docentes_data.items():
        for materia in materias_list:
            materia_copy = materia.copy()
            materia_copy["nombre_empleado_full"] = nombre_emp_full_key # Ya está en el formato completo
            flattened_data.append(materia_copy)

    if output_widget:
        output_widget.append(f"DEBUG: Parseo de {os.path.basename(filepath)} completado. Registros de materia encontrados: {len(flattened_data)}")
    return flattened_data, list(all_detected_maestros_info)


# --- Resto del código (consolidate_and_organize_data y HorariosApp) ---
def consolidate_and_organize_data(txt_files_paths, output_filename="Horarios_Consolidados_Maestros.xlsx", output_widget=None, progress_dialog=None):
    """
    Toma una lista de rutas de archivos TXT, los analiza, consolida,
    ordena por nombre de maestro y los organiza para un nuevo archivo Excel.
    Acepta un widget QTextEdit opcional para mostrar el progreso.
    También acepta un QProgressDialog opcional para actualizar el progreso.
    """
    if output_widget:
        output_widget.append("Iniciando consolidación de horarios...")

    all_horarios = []
    all_unique_maestros_seen = set() # Para almacenar (nombre_full, num_empleado_raw, nombre_empleado_raw)

    total_files = len(txt_files_paths)

    if progress_dialog:
        progress_dialog.setRange(0, total_files)
        progress_dialog.setValue(0)
        progress_dialog.setLabelText("Iniciando consolidación de horarios...")
        QApplication.processEvents() # Asegura que el diálogo se muestre

    for i, filepath in enumerate(txt_files_paths):
        if progress_dialog:
            progress_dialog.setValue(i)
            progress_dialog.setLabelText(f"Procesando archivo {i + 1} de {total_files}: {os.path.basename(filepath)}")
            QApplication.processEvents()
            if progress_dialog.wasCanceled():
                if output_widget:
                    output_widget.append("Consolidación cancelada por el usuario.")
                return

        if output_widget:
            output_widget.append(f"Analizando archivo: {os.path.basename(filepath)}")
        data, detected_maestros = parse_txt_file(filepath, output_widget) # Obtener ambos
        all_horarios.extend(data)
        all_unique_maestros_seen.update(detected_maestros) # Añadir al set de maestros únicos

    if not all_horarios and not all_unique_maestros_seen: # Si no hay ni materias ni maestros detectados
        if output_widget:
            output_widget.append("No se encontraron datos ni maestros en los archivos TXT proporcionados. No se generará el archivo de salida.")
        if progress_dialog:
            progress_dialog.cancel() # Cerrar el diálogo si no hay datos
        return

    if output_widget:
        output_widget.append("Consolidando y ordenando datos...")
    if progress_dialog:
        progress_dialog.setValue(total_files) # Marcar como completo el procesamiento de archivos
        progress_dialog.setLabelText("Consolidando y organizando datos para Excel...")
        QApplication.processEvents()

    # --- Nueva lógica para agrupar y consolidar materias ---
    grouped_materias = defaultdict(list)
    for horario in all_horarios:
        # La clave de agrupación es Maestro, CVE, Nombre Materia, Grupo, Salón, Plan
        # Ya que la hora y los días son los que se van a consolidar.
        key = (
            horario["nombre_empleado_full"],
            horario["cve_materia"],
            horario["nombre_materia"],
            horario["grupo"],
            horario["plan"]
        )

        grouped_materias[key].append(horario)
    
    consolidated_horarios_list = []
    for key, entries in grouped_materias.items():
        consolidated_entry = consolidate_materia_entries(entries)
        if consolidated_entry:
            consolidated_horarios_list.append(consolidated_entry)

    maestros_horarios_final = defaultdict(list)
    for entry in consolidated_horarios_list:
        maestros_horarios_final[entry["nombre_empleado_full"]].append(entry)


    # Crear una lista maestra de maestros para la ordenación, incluyendo aquellos sin entradas de materias.
    # El orden en el set puede variar, así que lo convertimos a lista y ordenamos.
    final_maestro_list_for_excel = sorted(list(all_unique_maestros_seen), key=lambda x: normalizar_empleado_nombre(x[0])) # Ordenar por nombre completo normalizado

    output_wb = openpyxl.Workbook()
    output_ws = output_wb.active
    output_ws.title = "Horarios Consolidados"

    # Cambiar encabezados para reflejar el campo "Horario" consolidado y añadir "Horas Clase"
    headers = ["Clave", "Nombre", "Grupo", "Horario", "Aula", "Plan", "Horas Clase"]
    output_ws.append(headers)

    for nombre_empleado_full, _, _ in final_maestro_list_for_excel:
        total_horas_maestro = 0.0
        # Añadir el encabezado del maestro
        # Dejar la columna Horas Clase en blanco por ahora, se rellenará después de sumar
        maestro_header_row = [nombre_empleado_full, "", "", "", "", "", ""] 
        output_ws.append(maestro_header_row)

        if nombre_empleado_full in maestros_horarios_final: # Comprobar si este maestro tiene materias
            # Ordenar las materias consolidadas por CVE
            horarios_maestro_ordenados = sorted(maestros_horarios_final[nombre_empleado_full], key=lambda x: x["cve_materia"])

            for horario in horarios_maestro_ordenados:
                output_ws.append([
                    horario["cve_materia"],
                    horario["nombre_materia"],
                    horario["grupo"],
                    horario["horario_consolidado"], # Usar el campo consolidado
                    horario["salon"],
                    horario["plan"],
                    horario["horas_clase"] # Añadir las horas de clase de la materia
                ])
                total_horas_maestro += horario["horas_clase"]
        
        # Después de procesar todas las materias del maestro, actualizar la fila del encabezado del maestro
        # para incluir el total de horas.
        # Encontrar la fila del encabezado del maestro (la última fila añadida antes de las materias de este maestro)
        # Esto asume que la fila del maestro se añadió inmediatamente antes de sus materias.
        # Si hay muchos maestros, se podría necesitar un enfoque más robusto (ej. guardar la referencia de la fila).
        # Para este caso, como se añade maestro, luego sus materias, luego fila en blanco, esto funciona.
        if output_ws.max_row > 0:
            # La fila del maestro es la que acabamos de añadir y está antes de las materias
            # Si no hay materias, es la última fila. Si hay materias, es la fila antes de la primera materia.
            # Aquí, la lógica es que la fila del maestro es la que tiene el nombre del maestro.
            # Necesitamos encontrarla y actualizarla.
            # Una forma simple es encontrar la fila donde se puso el nombre del maestro.
            # Como se añade en el bucle, la fila del maestro es la que se añadió justo antes de sus clases.
            # Si no hay clases, es la última fila.
            
            # Para simplificar y asegurar que se actualiza la fila correcta:
            # Se puede re-leer la celda A de la fila actual y si es el nombre del maestro, actualizar.
            # O, más robusto, guardar la referencia de la fila cuando se añade el nombre del maestro.
            # Para este ejemplo, asumiremos que la fila del maestro es la que se acaba de añadir
            # y que la columna G es donde va el total.
            
            # La fila del maestro es la que tiene el nombre del maestro en la primera columna.
            # Si el maestro no tiene materias, la fila con su nombre es la última añadida.
            # Si tiene materias, es la fila anterior a la primera materia.
            
            # Una forma más sencilla para el caso actual:
            # La fila del maestro es la que tiene el nombre del maestro en la columna A.
            # Podemos buscarla desde el final.
            for r_idx in range(output_ws.max_row, 0, -1):
                if output_ws.cell(row=r_idx, column=1).value == nombre_empleado_full:
                    output_ws.cell(row=r_idx, column=7).value = round(total_horas_maestro, 2)
                    break
            
        output_ws.append([]) # Fila en blanco después de cada maestro (o maestro sin materias)

    try:
        output_wb.save(output_filename)
        if output_widget:
            output_widget.append(f"Archivo '{output_filename}' creado exitosamente.")
        if progress_dialog:
            progress_dialog.setValue(total_files) # Asegurarse de que esté en el 100%
            progress_dialog.setLabelText("Archivo Excel generado exitosamente.")
            QApplication.processEvents()
    except Exception as e:
        if output_widget:
            output_widget.append(f"Error al guardar el archivo Excel '{output_filename}': {e}")
    finally:
        if progress_dialog:
            progress_dialog.close() # Asegurarse de que se cierra el diálogo


class HorariosApp(QWidget):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Consolidar Horarios Docentes (TXT)")
        self.setGeometry(100, 100, 700, 500) # Tamaño de la ventana

        self.selected_files = []

        self.layout = QVBoxLayout()

        self.label_files = QLabel("Archivos TXT seleccionados:")
        self.layout.addWidget(self.label_files)

        self.file_list_display = QTextEdit()
        self.file_list_display.setReadOnly(True)
        self.file_list_display.setFixedHeight(100) # Altura fija para la lista de archivos
        self.layout.addWidget(self.file_list_display)

        self.btn_select_files = QPushButton("Seleccionar Archivos TXT de Horarios")
        self.btn_select_files.clicked.connect(self.select_txt_files)
        self.layout.addWidget(self.btn_select_files)

        self.btn_process = QPushButton("Consolidar y Generar Excel")
        self.btn_process.clicked.connect(self.process_files)
        self.layout.addWidget(self.btn_process)

        self.output_log = QTextEdit()
        self.output_log.setReadOnly(True)
        self.layout.addWidget(self.output_log)

        self.setLayout(self.layout)

    def select_txt_files(self):
        """Abre un diálogo para que el usuario seleccione múltiples archivos TXT."""
        self.output_log.clear()
        self.file_list_display.clear()

        files, _ = QFileDialog.getOpenFileNames(
            self,
            "Seleccionar Archivos TXT de Horarios",
            "",
            "Archivos de Texto (*.txt)"
        )
        self.selected_files = list(files)

        if self.selected_files:
            self.output_log.append(f"Archivos seleccionados: {len(self.selected_files)}")
            for f in self.selected_files:
                self.file_list_display.append(os.path.basename(f))
        else:
            self.output_log.append("No se seleccionaron archivos.")
            self.file_list_display.clear()

    def process_files(self):
        """Inicia el proceso de consolidación de datos con los archivos seleccionados."""
        self.output_log.clear()
        if not self.selected_files:
            self.output_log.append("Por favor, selecciona al menos un archivo TXT primero.")
            return

        output_filename, _ = QFileDialog.getSaveFileName(
            self,
            "Guardar Horarios Consolidados Como",
            "Horarios_Consolidados_Final.xlsx",
            "Archivos Excel (*.xlsx)"
        )

        if output_filename:
            # Confirmado: Ya se utiliza QProgressDialog
            progress_dialog = QProgressDialog("Procesando archivos...", "Cancelar", 0, len(self.selected_files), self)
            progress_dialog.setWindowTitle("Progreso de Consolidación")
            progress_dialog.setWindowModality(Qt.WindowModal)
            progress_dialog.show()

            consolidate_and_organize_data(self.selected_files, output_filename, self.output_log, progress_dialog)

            if progress_dialog.wasCanceled():
                self.output_log.append("La operación fue cancelada por el usuario.")
            else:
                self.output_log.append("Proceso de consolidación finalizado.")
            progress_dialog.close() # Asegurarse de que se cierra al finalizar

        else:
            self.output_log.append("Operación de guardado cancelada.")


if __name__ == "__main__":
    app = QApplication([])
    window = HorariosApp()
    window.show()
    app.exec()
