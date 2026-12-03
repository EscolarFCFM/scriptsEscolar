import pandas as pd
import re
import tkinter as tk
from tkinter import filedialog

def txt_a_excel_reprobados():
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

    # Variable de control para asegurarse de que solo procesamos las líneas de alumnos
    capturing = False

    # Recorrer cada línea del archivo
    for line in lines:
        line = line.strip()  # Eliminar espacios extra al principio y final de la línea

        # Depuración: imprimir cada línea procesada
        print(f"Línea procesada: {line}")

        # Ignorar líneas que no contienen datos de alumnos (líneas de título y separación)
        if line.startswith("No.") or line.startswith("LICENCIADO") or "------------------------------------------------------------------------------------------------" in line:
            continue

        # Verificar si la línea contiene una matrícula y nombre
        match = re.match(r'^\s*\d+\s+(\d{7})\s+([A-ZÑÁÉÍÓÚ\s-]+\s)', line)    
        # Depuración: Verificar si se ha encontrado una matrícula y nombre
        if match:
            print(f"Coincidencia encontrada: Matrícula: {match.group(1)}, Nombre: {match.group(2)}")
            # Extraer matrícula y nombre
            matricula = match.group(1)
            nombre = match.group(2).strip()

            # Agregar el alumno a la lista
            data.append([matricula, nombre])
            capturing = True
        elif capturing and not re.match(r'^\s*\d{7}', line):
            # Si hemos comenzado a capturar datos de los alumnos, pero esta línea no contiene una matrícula,
            # significa que son materias, por lo que dejamos de capturar.
            capturing = False

    # Verificar si se encontraron datos de alumnos
    if data:
        # Convertir los datos a un DataFrame de pandas
        df = pd.DataFrame(data, columns=["Matrícula", "Nombre"])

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
    txt_a_excel_reprobados()