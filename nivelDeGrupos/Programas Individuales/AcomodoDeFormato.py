import pandas as pd
from tkinter import filedialog
from tkinter import Tk

# Función para cargar archivo mediante un explorador de archivos
def cargar_archivo():
    root = Tk()
    root.withdraw()  # Ocultar ventana principal
    archivo = filedialog.askopenfilename(title="Seleccionar archivo", filetypes=[("Archivos de Excel", "*.xlsx;*.xls")])
    return archivo

# Cargar archivo de Excel (Hoja 2)
archivo = cargar_archivo()

# Leer el archivo de Excel sin encabezado
hoja2 = pd.read_excel(archivo, header=None)

# Asignar nombres de columnas
hoja2.columns = ['Clave', 'Nombre', 'Grupo', 'Horario_Frecuencia', 'Días', 'Aula', 'Plan']

# Función para dividir las filas solo cuando haya múltiples horarios
def normalizar_filas(df):
    filas_normalizadas = []
    
    for _, fila in df.iterrows():
        # Asegurarse de que 'Horario_Frecuencia' sea una cadena (si no lo es, convertirlo a cadena vacía)
        horario_frecuencia = str(fila['Horario_Frecuencia']) if isinstance(fila['Horario_Frecuencia'], str) else ''
        
        # Si hay múltiples horarios (separados por coma), procesarlos
        if ',' in horario_frecuencia:
            horarios = horario_frecuencia.split(', ')  # Separar los horarios
            dias = fila['Días'].replace(' y ', ', ').split(', ')  # Separar los días

            # Si hay más horarios que días, asignar el mismo conjunto de días a cada horario
            if len(horarios) > len(dias):
                dias = dias * (len(horarios) // len(dias)) + dias[:len(horarios) % len(dias)]  # Rellenar con los días

            # Asignar días a horarios
            for i, horario in enumerate(horarios):
                nueva_fila = fila.copy()
                nueva_fila['Horario_Frecuencia'] = horario.strip()
                nueva_fila['Días'] = dias[i].strip()  # Asignar el día correspondiente
                filas_normalizadas.append(nueva_fila)
        else:
            # Si solo hay un horario, mantener la fila original
            filas_normalizadas.append(fila)
    
    # Crear un nuevo DataFrame con las filas normalizadas
    return pd.DataFrame(filas_normalizadas)

# Normalizar las filas
hoja2_normalizada = normalizar_filas(hoja2)

# Reemplazar los valores de 'Clave' para convertir a años con un mapa
def convertir_clave_a_ano(clave):
    if clave == 1:
        return 2015
    elif clave == 4:
        return 2021
    elif clave == 5:
        return 2022
    else:
        return clave  # Si no es uno de los valores, dejamos la clave original

# Aplicar la función para convertir la clave a año
hoja2_normalizada['Plan'] = hoja2_normalizada['Plan'].apply(convertir_clave_a_ano)

# Guardar el archivo con las diferencias en un nuevo archivo Excel
output_file = filedialog.asksaveasfilename(defaultextension='.xlsx', filetypes=[("Archivos de Excel", "*.xlsx")])
hoja2_normalizada.to_excel(output_file, index=False)

print("Proceso completado. El archivo ha sido guardado.")
