import re
import openpyxl 
from tkinter.filedialog import askopenfilename
from openpyxl.styles import PatternFill, Font
from datetime import datetime, timedelta
import os

# pyautogui.alert("Ingrese la ubicación del Archivo de TEXTO de Horarios de Docentes")
pathTxt = askopenfilename(filetypes=[("Text files", ".txt")])
filename = os.path.basename(pathTxt)
if filename.startswith("Kardex "):
    filename = filename.replace('Kardex ', '')
if (".txt") in filename:
    filename = filename.replace('.txt', '')

excelRevalidaciones = openpyxl.Workbook()
sheet_Revalidaciones = excelRevalidaciones.active 


nombredeRevalidado = ''
objetoRevalidado = []
rowsExcel = 1

#Barrido del txt
with open(pathTxt, 'r', encoding="utf8") as txtRevalidaciones:
    lines = txtRevalidaciones.readlines()

    #Expresiones regulares
    matriculaNombre = r'^Matricula:\d+\s+\S.*?(?=\s{2,})'
    for line in lines:
        if line.startswith("\x0c"):
            line = line.replace('\x0c', '')
        line = line.replace('\n', '')
        if line == '':
            continue
        if line.startswith("                 "):
            continue
        if ("SEMESTRE") in line:
            continue
        if ("OPTATIVAS") in line:
            continue

        matchAlumno = re.match(matriculaNombre, line)
        #matchRevalidacion = re.match(fechaAsterisco, line)

        if ("Matricula") in line:
            if not (len(objetoRevalidado) == 0):
                for info in objetoRevalidado:
                    sheet_Revalidaciones.cell(row = rowsExcel, column = 1).value = filename
                    sheet_Revalidaciones.cell(row = rowsExcel, column = 2).value = info
                    rowsExcel += 1
                rowsExcel += 1
                objetoRevalidado = []
            if matchAlumno:
                name_and_id = matchAlumno.group()
                nombredeRevalidado = name_and_id
        if ("*") in line:   
            if not (nombredeRevalidado in objetoRevalidado):
                objetoRevalidado.append(nombredeRevalidado)

excelRevalidaciones.save(f"{filename} Revalidaciones.xlsx")
m_row = sheet_Revalidaciones.max_row 

print("Listo")
