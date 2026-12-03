import pandas as pd
from tkinter.filedialog import askdirectory, askopenfilename, askopenfilenames
from tkinter import filedialog
import tkinter as tk
from tkinter import simpledialog
import re
import easygui
import openpyxl
from openpyxl import Workbook
import pyautogui



def txt_a_excel_egresados(ruta, plan):
    # Configurar la ventana de Tkinter (no la mostramos, solo la usamos para el diálogo de archivo)
    root = tk.Tk()
    root.withdraw()  # Ocultar la ventana principal de Tkinter

    # Mostrar el cuadro de diálogo para seleccionar el archivo
    easygui.msgbox("Ingrese la ubicacion del Archivo de Egresados", title="Seleccion de Archivo", ok_button="Listo")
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
        # La expresión regular permite capturar las columnas relevantes
        match = re.match(r'^\s*(\d{7})\s+([A-ZÑÁÉÍÓÚ\s-]+(?:[A-ZÑÁÉÍÓÚ\s]+)*)\s+', line.strip())
        
        if match:
            # Extraer matrícula, nombre, carrera, materias, exámenes y promedio
            matricula = match.group(1)
            nombre = match.group(2).strip()
            data.append([matricula, nombre])

    # Verificar si se encontraron datos de alumnos
    if data:
        # Convertir los datos a un DataFrame de pandas
        df = pd.DataFrame(data, columns=["Matrícula", "Nombre"])

        # Pedir al usuario que seleccione la ubicación y nombre del archivo de salida usar la ruta pedida al principio y pon el plan que se esta trabajando y que se paso como parametro
        output_file = f"{ruta}/Egresados {plan}.xlsx"
        # Verificar si se seleccionó una ubicación para guardar
        if output_file:
            # Escribir el DataFrame a un archivo Excel
            df.to_excel(output_file, index=False)
            print(f"Archivo guardado exitosamente como {output_file}")
        else:
            print("No se seleccionó un archivo para guardar.")
    else:
        print("No se encontraron datos de alumnos en el archivo.")
def txt_a_excel_ingresados(ruta, plan):
    # Configurar la ventana de Tkinter (no la mostramos, solo la usamos para el diálogo de archivo)
    root = tk.Tk()
    root.withdraw()  # Ocultar la ventana principal de Tkinter

    # Mostrar el cuadro de diálogo para seleccionar el archivo
    easygui.msgbox("Ingrese la ubicacion del Archivo de Ingresados", title="Seleccion de Archivo", ok_button="Listo")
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
        match = re.match(r'^\s*([,\d]+)\s+(\d{7})\s+([A-ZÑÁÉÍÓÚÌ\s-]+)\s+(\d+)\s*$', line.strip())
        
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
        output_file = f"{ruta}/Ingresados {plan}.xlsx"
        # Verificar si se seleccionó una ubicación para guardar
        if output_file:
            # Escribir el DataFrame a un archivo Excel
            df.to_excel(output_file, index=False)
            print(f"Archivo guardado exitosamente como {output_file}")
        else:
            print("No se seleccionó un archivo para guardar.")
    else:
        print("No se encontraron datos de alumnos en el archivo.")
def txt_a_excel_reprobados(ruta, plan):
    # Configurar la ventana de Tkinter (no la mostramos, solo la usamos para el diálogo de archivo)
    root = tk.Tk()
    root.withdraw()  # Ocultar la ventana principal de Tkinter

    # Mostrar el cuadro de diálogo para seleccionar el archivo
    easygui.msgbox("Ingrese la ubicacion del Archivo de Reprobados", title="Seleccion de Archivo", ok_button="Listo")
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
        # Ignorar líneas que no contienen datos de alumnos (líneas de título y separación)
        if line.startswith("No.") or line.startswith("LICENCIADO") or "------------------------------------------------------------------------------------------------" in line:
            continue

        # Verificar si la línea contiene una matrícula y nombre
        match = re.match(r'^\s*\d+\s+(\d{7})\s+([A-ZÑÁÉÍÓÚ\s-]+\s)', line)    
        # Depuración: Verificar si se ha encontrado una matrícula y nombre
        if match:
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
        output_file = f"{ruta}/Reprobados {plan}.xlsx"
        # Verificar si se seleccionó una ubicación para guardar
        if output_file:
            # Escribir el DataFrame a un archivo Excel
            df.to_excel(output_file, index=False)
            print(f"Archivo guardado exitosamente como {output_file}")
        else:
            print("No se seleccionó un archivo para guardar.")
    else:
        print("No se encontraron datos de alumnos en el archivo.")

# Configurar la ventana de Tkinter (no la mostramos, solo la usamos para el diálogo de entrada)
root = tk.Tk()
root.withdraw()

# Pedir al usuario que ingrese el plan de estudio
plan_estudio = simpledialog.askstring("Plan de estudio", "Ingresa el plan de estudio (420, 430, 440): ")

# Validar la entrada del usuario
while plan_estudio not in ["420", "430", "440"]:
    plan_estudio = simpledialog.askstring("Plan de estudio", "Ingresa el plan de estudio (420, 430, 440): ")

# Pedir al usuario si desea procesar egresados
egresados = easygui.ynbox("¿Deseas procesar egresados?", title="Egresados", choices=("Sí", "No"))

easygui.msgbox("Ingrese la ubicacion de la carpeta donde se guardaran los archivos", title="Seleccion de Carpeta", ok_button="Listo")
ruta = filedialog.askdirectory()


# Llamar a la función
if egresados == True:
    txt_a_excel_egresados(ruta, plan_estudio)

txt_a_excel_ingresados(ruta, plan_estudio)
txt_a_excel_reprobados(ruta, plan_estudio)

#crear excel para resultados de alumnos
wbnuevo_obj = Workbook()
sheet_objnuevo = wbnuevo_obj.active
sheet_objnuevo.title = "Resultados"
sheet_objnuevo.append(["Matricula", "Nombre", "Resultado"])



# Leer los archivos de datos
pyautogui.alert("Ingrese la ubicacion del Archivo de Excel")
path = askopenfilename(filetypes=[("Excel files", ".xlsx .xls")])
wb_obj = openpyxl.load_workbook(path)
sheet_obj = wb_obj.active
m_row = sheet_obj.max_row
m_col = sheet_obj.max_column
#excel reprobados
wb_obj1 = openpyxl.load_workbook(f"{ruta}/Reprobados {plan_estudio}.xlsx")
sheet_obj1 = wb_obj1.active
m_row1 = sheet_obj1.max_row
m_col1 = sheet_obj1.max_column
#excel ingresados
wb_obj2 = openpyxl.load_workbook(f"{ruta}/Ingresados {plan_estudio}.xlsx")
sheet_obj2 = wb_obj2.active
m_row2 = sheet_obj2.max_row
m_col2 = sheet_obj2.max_column
#excel egresados
if egresados == True:
    wb_obj3 = openpyxl.load_workbook(f"{ruta}/Egresados {plan_estudio}.xlsx")
    sheet_obj3 = wb_obj3.active
    m_row3 = sheet_obj3.max_row
    m_col3 = sheet_obj3.max_column
    matriculas_egresados = {str(sheet_obj3.cell(row = l, column = 1).value) for l in range(1, m_row3 + 1)}


matriculas_reprobados = {str(sheet_obj1.cell(row = j, column = 1).value) for j in range(1, m_row1 + 1)}
matriculas_ingresados = {str(sheet_obj2.cell(row = k, column = 1).value) for k in range(1, m_row2 + 1)}

# Iterar sobre el archivo del semestre viejo
for i in range(1, m_row + 1):
    matricula = str(sheet_obj.cell(row = i, column = 3).value)
    nombre = str(sheet_obj.cell(row = i, column = 2).value)
    plan = str(sheet_obj.cell(row = i, column = 6).value)

    # Solo procesamos las matrículas que pertenecen al plan de estudio seleccionado
    if plan_estudio == "420":
        if plan == plan_estudio:
        # Depuración: Verificar que estamos procesando la matrícula y nombre correctos
            print(f"Procesando matrícula: {matricula}, Nombre: {nombre}, Plan: {plan}")
        # Verificar si la matrícula no está en ninguno de los tres sets
            if matricula not in matriculas_reprobados and matricula not in matriculas_ingresados and matricula not in matriculas_egresados:
            # Depuración: Imprimir si el estudiante no está inscrito en el semestre nuevo
                print(f"Matrícula no inscrita: {matricula} | Nombre: {nombre}")
                sheet_objnuevo.append([matricula, nombre, "No inscrito"])

    else:
        if plan == plan_estudio:
        # Depuración: Verificar que estamos procesando la matrícula y nombre correctos
            print(f"Procesando matrícula: {matricula}, Nombre: {nombre}, Plan: {plan}")
        # Verificar si la matrícula no está en ninguno de los tres sets
            if matricula not in matriculas_reprobados and matricula not in matriculas_ingresados:
            # Depuración: Imprimir si el estudiante no está inscrito en el semestre nuevo
                print(f"Matrícula no inscrita: {matricula} | Nombre: {nombre}")
                sheet_objnuevo.append([matricula, nombre, "No inscrito"])

# Guardar el archivo de resultados
wbnuevo_obj.save(f"{ruta}/Resultados {plan_estudio}.xlsx")