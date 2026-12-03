import pandas as pd
from tkinter import filedialog
from tkinter import Tk
import difflib  # Para comparación más flexible de texto

# Función para cargar archivo mediante un explorador de archivos
def cargar_archivo():
    root = Tk()
    root.withdraw()  # Ocultar ventana principal
    archivo = filedialog.askopenfilename(title="Seleccionar archivo", filetypes=[("Archivos de Excel", "*.xlsx;*.xls")])
    return archivo

# Función para comparar dos textos de manera flexible
def comparar_texto(texto1, texto2):
    texto1 = str(texto1)  # Convertir a cadena de texto
    texto2 = str(texto2)  # Convertir a cadena de texto
    return difflib.SequenceMatcher(None, texto1, texto2).ratio()

# Cargar archivo de Excel (Hoja 1 y Hoja 2)
# Hoja 1 es el horario de maestros
# Hoja 2 es el archivo resultante de la normalización de horarios

archivo_hoja1 = cargar_archivo()
archivo_hoja2 = cargar_archivo()

# Leer las hojas sin encabezado, ignorando la octava columna
hoja1 = pd.read_excel(archivo_hoja1, header=None)
hoja2 = pd.read_excel(archivo_hoja2, header=None)

# Tomar solo las primeras 7 columnas de la Hoja 1, ignorando la octava columna
hoja1 = hoja1.iloc[:, :7]
hoja2 = hoja2.iloc[:, :7]

# Asignar nombres de columnas para ambas hojas
hoja1.columns = ['Clave', 'Nombre', 'Grupo', 'Horario_Frecuencia', 'Días', 'Aula', 'Plan']
hoja2.columns = ['Clave', 'Nombre', 'Grupo', 'Horario_Frecuencia', 'Días', 'Aula', 'Plan']

# Comparar solo la columna 'Clave'
diferencias = []

# Recorrer cada fila de la hoja 1
for index_hoja1, fila_hoja1 in hoja1.iterrows():
    # Buscar la fila similar en la hoja 2 basándonos solo en la 'Clave'
    fila_encontrada = hoja2.apply(lambda fila_hoja2: comparar_texto(fila_hoja1['Clave'], fila_hoja2['Clave']) > 0.8, axis=1)
    
    # Si no se encuentra una fila similar en hoja 2, la agregamos a las diferencias
    if not fila_encontrada.any():
        print(f"Diferencia encontrada en la Hoja 1, fila {index_hoja1 + 1}:")  # Corregido: ahora usamos index_hoja1 sin sumar 1
        print(fila_hoja1)  # Imprimir fila de hoja1 para depuración
        diferencia_dict = {'Hoja': 'Hoja 1', 'Línea': index_hoja1 + 1}
        for col in hoja1.columns:
            diferencia_dict[col] = fila_hoja1[col]
        diferencias.append(diferencia_dict)

# Recorrer cada fila de la hoja 2
for index_hoja2, fila_hoja2 in hoja2.iterrows():
    # Buscar la fila similar en la hoja 1 basándonos solo en la 'Clave'
    fila_encontrada = hoja1.apply(lambda fila_hoja1: comparar_texto(fila_hoja2['Clave'], fila_hoja1['Clave']) > 0.8, axis=1)
    
    # Si no se encuentra una fila similar en hoja 1, la agregamos a las diferencias
    if not fila_encontrada.any():
        print(f"Diferencia encontrada en la Hoja 2, fila {index_hoja2 + 1}:")  # Corregido: ahora usamos index_hoja2 sin sumar 1
        print(fila_hoja2)  # Imprimir fila de hoja2 para depuración
        diferencia_dict = {'Hoja': 'Hoja 2', 'Línea': index_hoja2 + 1}
        for col in hoja2.columns:
            diferencia_dict[col] = fila_hoja2[col]
        diferencias.append(diferencia_dict)

# Convertir las diferencias a un DataFrame para guardar como Excel
diferencias_df = pd.DataFrame(diferencias)

# Verificar si existen diferencias antes de guardar el archivo
if not diferencias_df.empty:
    output_file = filedialog.asksaveasfilename(defaultextension='.xlsx', filetypes=[("Archivos de Excel", "*.xlsx")])
    diferencias_df.to_excel(output_file, index=False)
    print(f"Proceso completado. El archivo con las diferencias ha sido guardado en: {output_file}")
else:
    print("No se encontraron diferencias entre las hojas.")
