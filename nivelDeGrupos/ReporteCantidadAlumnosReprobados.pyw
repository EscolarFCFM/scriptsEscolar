#Reporte de cantidad de alumnos reprobados por plan por oportunidad
from tkinter.filedialog import askdirectory, askopenfilename, askopenfilenames
import pyautogui, sys
import openpyxl
from openpyxl.styles import PatternFill, Font
from openpyxl import load_workbook, Workbook
import time
import easygui
import os
from tkinter import messagebox
from datetime import datetime
from tkinter import Tk
import tkinter.filedialog as fd

k=1
p=1
oportunidad=str(easygui.enterbox("Oportunidad (Primera, Segunda, etc.):", title="Oportunidad"))

while p == 1:
    if k >= 2:
        pyautogui.alert("Ingrese la ubicacion del siguiente archivo")
    else:
        pyautogui.alert("Ingrese la ubicacion del Archivo de Excel")
    path = askopenfilename(filetypes=[("Excel files", ".xlsx .xls")])
    wb_obj = openpyxl.load_workbook(path)
    sheet_obj = wb_obj.active #guardamos la hoja de trabajo activa
    m_row = sheet_obj.max_row #maximo numero de Filas del archivo a trabajar
    m_col = sheet_obj.max_column #maximo numero de Columnas del archivo a trabajar
    dir_path = os.path.dirname(path)
    plan=str(easygui.enterbox("Plan de estudios (420, 430, etc.):", title="Plan de estudios"))
    print("este es el plan que se va a analizar:", plan)
    sheetHoja1 = wb_obj['Hoja1']
    sheetHoja1.title = f'Alumnos {plan}'

    conteoMateriasTotal = 0
    cellsErase = 0
    materiasNmbre = []
    lista = []
    finCounter = 0
    totalTotal = 0

    #ESTE FOR BORRA LAS SEPARACIONES QUE HAY DE PAGINA A PAGINA DONDE VIENE UANL FCFM PLAN
    #BORRAR SEPARACIONES
    for i in range(9, m_row + 1):
        cellTest = sheet_obj.cell(row = i, column = 4)
        cellValue = str(cellTest.value)

        if 'UNIVERSIDAD' in cellValue:
            sheet_obj.delete_rows(i,8)

    #ESTE FOR CAMBIA EL NOMBRE DE LAS CARRERAS PARA QUE SEA MAS LEGIBLE
    #NOMBRE DE CARRERA
    for i in range(10, m_row + 1):
        cellTest = sheet_obj.cell(row = i, column = 3)
        cellValue = str(cellTest.value)
        cellTest2 = sheet_obj.cell(row = i, column = 2)
        cellValue2 = str(cellTest2.value)

        if cellValue2 == 'None':
            if '01' in cellValue:
                carrera = "LM"
                sheet_obj.cell(row = i, column = 4).value = f"(01) - {carrera}"
                sheet_obj.cell(row = i, column = 3).value = ''
                sheet_obj.cell(row = i, column = 4).font = Font(bold=True, size=12)
                sheet_obj.cell(row = i, column = 4).fill = PatternFill(start_color="ADD8E6", end_color="ADD8E6", fill_type="solid")
            elif '02' in cellValue:
                carrera = "LF"
                sheet_obj.cell(row = i, column = 4).value = f"(02) - {carrera}"
                sheet_obj.cell(row = i, column = 3).value = ''
                sheet_obj.cell(row = i, column = 4).font = Font(bold=True, size=12)
                sheet_obj.cell(row = i, column = 4).fill = PatternFill(start_color="ADD8E6", end_color="ADD8E6", fill_type="solid")
            elif '03' in cellValue:
                carrera = "LCC"
                sheet_obj.cell(row = i, column = 4).value = f"(03) - {carrera}"
                sheet_obj.cell(row = i, column = 3).value = ''
                sheet_obj.cell(row = i, column = 4).font = Font(bold=True, size=12)
                sheet_obj.cell(row = i, column = 4).fill = PatternFill(start_color="ADD8E6", end_color="ADD8E6", fill_type="solid")
            elif '04' in cellValue:
                carrera = "LA"
                sheet_obj.cell(row = i, column = 4).value = f"(04) - {carrera}"
                sheet_obj.cell(row = i, column = 3).value = ''
                sheet_obj.cell(row = i, column = 4).font = Font(bold=True, size=12)
                sheet_obj.cell(row = i, column = 4).fill = PatternFill(start_color="ADD8E6", end_color="ADD8E6", fill_type="solid")
            elif '05' in cellValue:
                carrera = "LMAD"
                sheet_obj.cell(row = i, column = 4).value = f"(05) - {carrera}"
                sheet_obj.cell(row = i, column = 3).value = ''
                sheet_obj.cell(row = i, column = 4).font = Font(bold=True, size=12)
                sheet_obj.cell(row = i, column = 4).fill = PatternFill(start_color="ADD8E6", end_color="ADD8E6", fill_type="solid")
            elif '06' in cellValue:
                carrera = "LSTI"
                sheet_obj.cell(row = i, column = 4).value = f"(06) - {carrera}"
                sheet_obj.cell(row = i, column = 3).value = ''
                sheet_obj.cell(row = i, column = 4).font = Font(bold=True, size=12)
                sheet_obj.cell(row = i, column = 4).fill = PatternFill(start_color="ADD8E6", end_color="ADD8E6", fill_type="solid")

    #ESTE FOR RELLENA LOS VALORES DE NOMBRES Y CLAVES DE MATERIA PARA QUE SEAN MAS LEGIBLES
    #RELLENAR NOMBRES Y CLAVES
    for i in range(11, m_row + 1):
        cellTest = sheet_obj.cell(row = i, column = 2)
        cellValue = str(cellTest.value)
        cellTest2 = sheet_obj.cell(row = i, column = 3)
        cellValue2 = str(cellTest2.value)
        cellTest3 = sheet_obj.cell(row = i, column = 4)
        cellValue3 = str(cellTest3.value)
        cellTest4 = sheet_obj.cell(row = i, column = 6)
        cellValue4 = str(cellTest4.value)

        if not (cellValue4 == 'None'):
            if not (cellValue == 'None'):
                numero = cellValue
            if cellValue == 'None':
                sheet_obj.cell(row = i, column = 2).value = int(numero)

            if not (cellValue2 == 'None'):
                matricula = cellValue2
            if cellValue2 == 'None':
                sheet_obj.cell(row = i, column = 3).value = int(matricula)

            if not (cellValue3 == 'None'):
                nombre = cellValue3
            if cellValue3 == 'None':
                sheet_obj.cell(row = i, column = 4).value = nombre

    #ESTE FOR INSERTA EL FIN AL FINAL DE TODOS LOS NOMBRES PARA FACILITAR SUS CALCULOS
    #INSERTAR FIN    
    for i in range(11, m_row + 2):
        checkEnd = sheet_obj.cell(row=i + 2, column=4)
        checkEndValue = str(checkEnd.value)
        cellTest3 = sheet_obj.cell(row = i, column = 4)
        cellValue3 = str(cellTest3.value)
                
        if (cellValue3 == 'None') and (checkEndValue == 'None'):
            sheet_obj.cell(row = i+3, column = 4).value = "FIN"
                


    wb_obj.create_sheet(f'Totales {plan}')
    sheet_obj_Totales = wb_obj[f'Totales {plan}']

    fila_inicio_seccion_carrera= 2

    #ESTE FOR HACE EL CONTEO DE TODAS LAS MATERIAS Y LA CANTIDAD DE ALUMNOS QUE LAS REPROBARON
    #CONTEO DE MATERIAS REPROBRADAS
    for i in range(10, m_row + 2):
        cellTest = sheet_obj.cell(row=i, column=4)
        cellValue = str(cellTest.value)
        checkEnd = sheet_obj.cell(row=i + 2, column=4)
        checkEndValue = str(checkEnd.value)
        cellNmbre = sheet_obj.cell(row=i, column=6)
        nmbre = str(cellNmbre.value)
        checkfinalCell = sheet_obj.cell(row=i + 3, column=4)
        checkfinalCellValue = str(checkfinalCell.value)

        if (') - L' in cellValue):
            carr = cellValue
            fila_inicio_seccion_carrera += (len(lista)) + 4  # Incrementar la fila de inicio para la siguiente carrera
            x = fila_inicio_seccion_carrera 
        
        if not (') - L' in cellValue) and not (cellValue == 'None'):
            conteoMateriasTotal += 1
            materiasNmbre.append(nmbre)

        if (cellValue == 'None'):
            # Insertar en la segunda hoja con un espaciado uniforme
            sheet_obj_Totales.cell(row=x, column=3).value = carr
            sheet_obj_Totales.cell(row=x, column=3).font = Font(bold=True, size=14, italic=True, color="008000")
            sheet_obj_Totales.cell(row=x + 1, column=3).value = f"TOTAL DE MATERIAS REPROBADAS EN CARRERA"
            sheet_obj_Totales.cell(row=x + 1, column=3).font = Font(italic=True, bold=True)
            sheet_obj_Totales.cell(row=x + 1, column=4).value = conteoMateriasTotal
            lista = list(set(materiasNmbre))
            for y in lista:
                sheet_obj_Totales.cell(row=x + 3, column=3).value = y
                sheet_obj_Totales.cell(row=x + 3, column=3).font = Font(bold=True, italic=True)
                sheet_obj_Totales.cell(row=x + 3, column=4).value = materiasNmbre.count(y)
                x += 1
            if not (checkEndValue == 'None'):
                conteoMateriasTotal = 0
                materiasNmbre.clear()
            if (checkfinalCellValue == 'FIN'):
                break

    #ESTE FOR BORRA LOS 'FIN' EXTRA
    #BORRAR 'FIN's EXTRA
    for i in range(10, m_row + 10):
        cellTest = sheet_obj.cell(row=i, column=4)
        cellValue = str(cellTest.value)

        if (cellValue == 'FIN'):
            if (finCounter > 0):
                sheet_obj.cell(row=i, column=4).value = ''
            finCounter += 1

    #ESTE FOR HACE EL CALCULO DE LA SUMA TOTAL DE TODOS LOS REPROBADOS
    #SUMA DE TOTALES
    for i in range(1, m_row + 1):
        totalesCelda = sheet_obj_Totales.cell(row=i, column=3)
        totalesCeldaValue = str(totalesCelda.value)
        totalesCeldaNum = sheet_obj_Totales.cell(row=i, column=4)
        totalesCeldaNumValue = str(totalesCeldaNum.value)

        if ('TOTAL' in totalesCeldaValue):
            totalTotal += int(totalesCeldaNumValue)

    sheet_obj_Totales.cell(row=2, column=3).value = f"Total de alumnos que reprobaron en {oportunidad} Oportunidad plan {plan}"
    sheet_obj_Totales.cell(row=2, column=3).font = Font(italic=True, bold=True, size=13)
    sheet_obj_Totales.cell(row=x+5, column=3).value = f"TOTAL DE MR en plan {plan}, {oportunidad} Oportunidad"
    sheet_obj_Totales.cell(row=x+5, column=3).font = Font(italic=True, bold=True, size=13)
    sheet_obj_Totales.cell(row=x+5, column=4).value = totalTotal

    modified_filename = os.path.join(dir_path, f"Alumnos_Reprobados_{plan}_{oportunidad}_OP.xlsx")
    wb_obj.save(modified_filename)
    k += 1
    p = int(easygui.enterbox("¿Agregar otro plan? ('1' para SI, '2' para NO):", title="¿Continuar?"))


def copiar_segunda_hoja(archivo_origen, archivo_destino):
    # Cargar el libro de trabajo (workbook) original
    libro_origen = load_workbook(archivo_origen, read_only=True)
    
    # Obtener el nombre de la segunda hoja (en este caso, asumimos que siempre se llama "Totales {plan}")
    nombre_segunda_hoja = libro_origen.sheetnames[1]
    
    # Obtener la segunda hoja
    segunda_hoja = libro_origen[nombre_segunda_hoja]
    
    # Crear el libro de trabajo (workbook) de destino si no existe
    if not os.path.exists(archivo_destino):
        libro_destino = Workbook()
    else:
        # Cargar el libro de trabajo (workbook) de destino si ya existe
        libro_destino = load_workbook(archivo_destino)
    
    # Copiar la segunda hoja al libro de destino
    nueva_hoja = libro_destino.create_sheet(title=nombre_segunda_hoja)
    
    for fila in segunda_hoja.iter_rows(min_row=1, max_col=segunda_hoja.max_column, max_row=segunda_hoja.max_row):
        nueva_hoja.append([c.value for c in fila])
    
    # Guardar el libro de destino
    libro_destino.save(archivo_destino)
    
    # Eliminar la primera hoja ("Sheet") si existe
    if "Sheet" in libro_destino.sheetnames:
        del libro_destino["Sheet"]
        libro_destino.save(archivo_destino)

    # Recorrer todas las hojas y cambiar el tamaño de letra en la columna 3 si contiene "total"
    for hoja in libro_destino.sheetnames:
        sheet = libro_destino[hoja]
        for fila in sheet.iter_rows(min_row=1, max_col=sheet.max_column, max_row=sheet.max_row+5):
            for celda in fila:
                if celda.column == 3:
                    celda.font = Font(italic=True, bold=True)
                if celda.column == 3 and celda.value and "total de " in str(celda.value).lower():
                    celda.font = Font(size=13, italic=True, bold=True)
                if celda.column == 3 and celda.value and ") - L" in str(celda.value):
                    celda.font = Font(bold=True, size=14, italic=True, color="008000")

    # Guardar el libro de destino después de realizar cambios en las demás hojas
    libro_destino.save(archivo_destino)

pyautogui.alert("Seleccione los archivos para crear el reporte final")
# Lista de archivos de origen
archivos_origen = askopenfilenames(filetypes=[("Excel files", ".xlsx .xls")])
# Archivo de destino
archivo_destino = f"Alumnos_Reprobados_{oportunidad}_OP.xlsx"

def rutaGuardar():
    global rutaGuardado
    rutaGuardado = fd.askdirectory()
    print(rutaGuardado)

# Copiar la segunda hoja de cada archivo de origen al archivo de destino
for archivo_origen in archivos_origen:
    copiar_segunda_hoja(archivo_origen, archivo_destino)


pyautogui.alert("Archivo Generado")


