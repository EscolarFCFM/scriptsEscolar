import pandas as pd
import re
import tkinter as tk
from tkinter import filedialog

def txt_a_excel_ingresados():
    # Configurar la ventana de Tkinter (no la mostramos, solo la usamos para el diálogo de archivo)
    root = tk.Tk()
    root.withdraw()  # Ocultar la ventana principal de Tkinter

    # Mostrar el cuadro de diálogo para seleccionar el archivo
    file_path = filedialog.askopenfilename(title="Seleccionar archivo de texto", filetypes=[("Archivos de texto", "*.txt")])

    # Verificar si se ha seleccionado un archivo
    if not file_path:
        print("No se seleccionó ningún archivo.")
        return

    # Abrir el archivo .txt
    with open(file_path, 'r', encoding='utf-8') as file:
        lines = file.readlines()

    # Preprocesar el archivo
    data = []

    # Recorrer cada línea del archivo
    for line in lines:
        # Intentar encontrar las líneas que contienen los datos de los alumnos
        # La expresión regular permite guiones en los nombres y captura nombres y apellidos con espacios
        match = re.match(r'^\s*([,\d]+)\s+(\d{7})\s+([A-ZÑÁÉÍÓÚ\s-]+)\s+(\d+)\s*$', line.strip())
        
        if match:
            # Extraer matrícula, nombre y semestre
            matricula = match.group(2)
            nombre = match.group(3).strip()
            semestre = match.group(4)
            data.append([matricula, nombre, semestre])

    # Verificar si se encontraron datos de alumnos
    if data:
        # Convertir los datos a un DataFrame de pandas
        df = pd.DataFrame(data, columns=["Matrícula", "Nombre", "Semestre"])

        # Pedir al usuario que seleccione la ubicación y nombre del archivo de salida
        output_file = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Archivos Excel", "*.xlsx")], title="Guardar archivo como")

        # Verificar si se seleccionó una ubicación para guardar
        if output_file:
            # Escribir el DataFrame a un archivo Excel
            df.to_excel(output_file, index=False)
            print(f"Archivo guardado exitosamente como {output_file}")
        else:
            print("No se seleccionó un archivo para guardar.")
    else:
        print("No se encontraron datos de alumnos en el archivo.")

# Llamar a la función si se ejecuta este archivo directamente
if __name__ == "__main__":
    txt_a_excel_ingresados()