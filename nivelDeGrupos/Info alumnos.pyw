import re
import pyautogui
import openpyxl 
import easygui
from tkinter.filedialog import askopenfilename
from openpyxl.styles import Font

pyautogui.alert("Ingrese la ubicación del Archivo de TEXTO donde vienen las matrículas")
pathtxt = askopenfilename(filetypes=[("Text files", ".txt")])

listaMatriculas = []

with open(pathtxt, 'r', encoding="utf8") as file1:
    lines = file1.readlines()
    patron = r'\b\d{7}\b'

    for line in lines:
        matriculas = re.findall(patron, line)
        listaMatriculas.extend(matriculas)

pyautogui.alert("Ingrese la ubicación del Archivo de Excel con los datos de alumnos")
path = askopenfilename(filetypes=[("Excel files", ".xlsx .xls")])
wb_obj = openpyxl.load_workbook(path) 

sheet_obj = wb_obj['TODOS']

m_row = sheet_obj.max_row 

datos_alumnos = {}

for i in range(2, m_row + 1):
    matricula = str(sheet_obj.cell(row=i, column=2).value)
    nombre = str(sheet_obj.cell(row=i, column=6).value)
    grupo = str(sheet_obj.cell(row=i, column=12).value)
    sexo = str(sheet_obj.cell(row=i, column=14).value)
    carrera = str(sheet_obj.cell(row=i, column=8).value)
    preparatoria = str(sheet_obj.cell(row=i, column=40).value)
    
    datos_alumnos[matricula] = (nombre, grupo, sexo, carrera, preparatoria)

newExcel = easygui.enterbox("Nombre del archivo de Excel a generar", title="Nombre")
wb_objDATOS = openpyxl.Workbook()
sheet_objDATOS = wb_objDATOS.active 
sheet_objDATOS.append(["MATRICULA", "NOMBRE", "GRUPO", "SEXO", "CARRERA", "ESCUELA DE PROCEDENCIA"])

for matricula in listaMatriculas:
    if matricula in datos_alumnos:
        datos_alumno = datos_alumnos[matricula]
        sheet_objDATOS.append([matricula] + list(datos_alumno))

for cell in sheet_objDATOS[1]:
    cell.font = Font(italic=True, bold=True, size=13)

wb_objDATOS.save(f"{newExcel}.xlsx")
pyautogui.alert("Archivo generado")
