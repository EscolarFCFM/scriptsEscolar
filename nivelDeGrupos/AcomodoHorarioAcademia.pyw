import pandas as pd
import tkinter as tk
from tkinter import filedialog

# Función para clasificar los valores en la columna "GPO"
def clasificar_gpo(gpo):
    if pd.isna(gpo):  # Si el valor está vacío, devolvemos un valor vacío
        return ''
    elif gpo.isdigit():  # Solo procesamos si el valor es un número
        gpo_int = int(gpo)
        if 1 <= gpo_int <= 9:
            return 'FOGU'
        elif 10 <= gpo_int <= 19:
            return 'LM'
        elif 20 <= gpo_int <= 29:
            return 'LF'
        elif 30 <= gpo_int <= 39:
            return 'LCC'
        elif 40 <= gpo_int <= 49:
            return 'LA'
        elif 50 <= gpo_int <= 59:
            return 'LMAD'
        elif 60 <= gpo_int <= 69:
            return 'LSTI'
        else:
            return 'EXT'  # Para números fuera del rango
    else:
        return 'EXT'  # Si el valor no es un número, se marca como EXT

# Función para elegir el archivo
def elegir_archivo():
    root = tk.Tk()
    root.withdraw()  # Oculta la ventana principal de Tkinter
    archivo = filedialog.askopenfilename(
        title="Seleccionar archivo de Excel",
        filetypes=[("Archivos de Excel", "*.xlsx;*.xls")]
    )
    return archivo

# Solicitar al usuario que seleccione el archivo de Excel
archivo_excel = elegir_archivo()

if archivo_excel:
    # Cargar el archivo de Excel seleccionado
    df = pd.read_excel(archivo_excel)

    # Aplicamos la función sobre la columna 'GPO' y creamos una nueva columna 'Clasificacion'
    df['Clasificacion'] = df['Grupo'].apply(clasificar_gpo)

    # Guardamos el resultado en un nuevo archivo Excel
    archivo_guardado = 'archivo_clasificado.xlsx'
    df.to_excel(archivo_guardado, index=False)

    print(f"Archivo procesado y guardado como '{archivo_guardado}'.")
else:
    print("No se seleccionó ningún archivo.")
