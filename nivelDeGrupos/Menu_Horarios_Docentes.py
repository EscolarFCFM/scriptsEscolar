#Aqui vamos a empezar el menú de Horarios de Docentes, vamos a ver q pex
#Crear horario inicial, luego archivo de comparacion y luego grupos equivalentes
import re
import pyautogui
import openpyxl 
from tkinter.filedialog import askopenfilenames, askopenfilename
from openpyxl.styles import PatternFill, Font
from datetime import datetime, timedelta
import os
from openpyxl import load_workbook
from collections import Counter
import tkinter
import tkinter.filedialog as fd
from tkinter import ttk, messagebox
from tkinter import *
from os import path

#Variables iniciales
excel_files = []

#Funcion para convertir los dias de la semana de números a su respectivo día
def convertir_a_dias(string):
    dias = {
        '1': 'LU',
        '2': 'MA',
        '3': 'MI',
        '4': 'JU',
        '5': 'VI',
        '6': 'SA',
        '7': 'DO'
    }
    resultado = []
    for char in string:
        if char in dias:
            resultado.append(dias[char])
    return ','.join(resultado)

#Ordenar por grupo
def myFunc(e):
    return e['grupo']

#Ordenar por clave de materia
def myFunce(e):
    return e['cveMateria']

#funcion principal de la creacion de los archivos de excel horarios docentes
def funcionPrincipal():

    
    pyautogui.alert("Ingrese la ubicación de los archivos de TEXTO de Horarios de Docentes", title="Seleccionar archivos")
    pathTxt = askopenfilenames(filetypes=[("Text files", ".txt")])
    
    for txt in pathTxt:
        filename = os.path.basename(txt)
        if (".txt") in filename:
            filename = filename.replace('.txt', '')
        fileNameRegex = r'^(\w+)\s(\w+)\s(\w+)\s(\w+)\s?(\w+)?$'
        matchFileName = re.match(fileNameRegex, filename)

        if matchFileName:
            nombreArchivoString = f"{matchFileName.group(3)} {matchFileName.group(4)}" 

        lineasTxt = []
        skip_count = 0
        rowI = 2
        horasdeGrupo = []
        diasdeGrupo = []
        materiasArray = []
        m=0

        excelHorarios = openpyxl.Workbook()
        sheet_Horarios = excelHorarios.active 


        #Barrido del txt
        with open(txt, 'r', encoding="utf8") as txtHorarios:
            lines = txtHorarios.readlines()[10:]

            workerData = r'^([a-zA-Z0-9]+)\s+(.*)$'
            materiasData = r'^(\w+)\s+(.*?)\s+(\w+)\s+(\d+:\d+)\s+(\d+)\s?+(.+)?$'
            matData = r'^(\w+)\s+(\d+:\d+)\s+(\d+)\s?+(.+)?$'


            sheet_Horarios.cell(row = 1, column = 1).value = "Clave"
            sheet_Horarios.cell(row = 1, column = 2).value = "Nombre"
            sheet_Horarios.cell(row = 1, column = 3).value = "Grupo"
            sheet_Horarios.cell(row = 1, column = 4).value = "Horario"
            sheet_Horarios.cell(row = 1, column = 5).value = "Frecuencia"
            sheet_Horarios.cell(row = 1, column = 6).value = "Aula"
            sheet_Horarios.cell(row = 1, column = 7).value = "Plan"
            sheet_Horarios.cell(row = 1, column = 8).value = "Modalidad"
            sheet_Horarios.cell(row = 1, column = 1).font = Font(bold=True, size=13)
            sheet_Horarios.cell(row = 1, column = 2).font = Font(bold=True, size=13)
            sheet_Horarios.cell(row = 1, column = 3).font = Font(bold=True, size=13)
            sheet_Horarios.cell(row = 1, column = 4).font = Font(bold=True, size=13)
            sheet_Horarios.cell(row = 1, column = 5).font = Font(bold=True, size=13)
            sheet_Horarios.cell(row = 1, column = 6).font = Font(bold=True, size=13)
            sheet_Horarios.cell(row = 1, column = 7).font = Font(bold=True, size=13)
            sheet_Horarios.cell(row = 1, column = 8).font = Font(bold=True, size=13)
            sheet_Horarios.cell(row = 1, column = 1).fill = PatternFill(start_color="C1E1C1", end_color="C1E1C1", fill_type="solid")
            sheet_Horarios.cell(row = 1, column = 2).fill = PatternFill(start_color="C1E1C1", end_color="C1E1C1", fill_type="solid")
            sheet_Horarios.cell(row   = 1, column = 3).fill = PatternFill(start_color="C1E1C1", end_color="C1E1C1", fill_type="solid")
            sheet_Horarios.cell(row = 1, column = 4).fill = PatternFill(start_color="C1E1C1", end_color="C1E1C1", fill_type="solid")
            sheet_Horarios.cell(row = 1, column = 5).fill = PatternFill(start_color="C1E1C1", end_color="C1E1C1", fill_type="solid")
            sheet_Horarios.cell(row = 1, column = 6).fill = PatternFill(start_color="C1E1C1", end_color="C1E1C1", fill_type="solid")
            sheet_Horarios.cell(row = 1, column = 7).fill = PatternFill(start_color="C1E1C1", end_color="C1E1C1", fill_type="solid")
            sheet_Horarios.cell(row = 1, column = 8).fill = PatternFill(start_color="C1E1C1", end_color="C1E1C1", fill_type="solid")

            #Insertar lineas en nuevo Excel
            for line in lines:
                if not (skip_count == 0):
                    skip_count -= 1
                    continue
                line = line.replace('\n', '')
                if line == '':
                    continue
                if "** Dias: 1 =" in line:
                    skip_count = 15
                    continue
                if "----" in line:
                    skip_count = 2
                    continue
                if line.startswith("      01   "):
                    line = line.replace('      01   ', '           ')
                    line = line.lstrip()
                elif line.startswith("           "):
                    line = line.lstrip()
                if ("Numero de Empleado") in line:
                    line = line.replace('      ', '')
                    line = line.replace('Numero de Empleado: ', '')
                    matchEmpleado = re.match(workerData, line)
                    if matchEmpleado:
                        nombreEmpleado = matchEmpleado.group(2)
                        noEmpleado = matchEmpleado.group(1)
                        sheet_Horarios.cell(row = rowI, column = 1).value = noEmpleado
                        sheet_Horarios.cell(row = rowI, column = 1).font = Font(bold=True, size=11)
                        sheet_Horarios.cell(row = rowI, column = 2).value = nombreEmpleado
                        sheet_Horarios.cell(row = rowI, column = 2).font = Font(bold=True, size=11)
                    else:
                        sheet_Horarios.cell(row = rowI, column = 1).value = line
                    rowI += 2
                else:     
                    matchMaterias = re.match(materiasData, line)
                    matchMats = re.match(matData, line)

                    if matchMaterias:
                        claveMateria = matchMaterias.group(1)
                        nombreMateria = matchMaterias.group(2)
                        grupo = matchMaterias.group(3)
                        hora = matchMaterias.group(4)
                        dias = matchMaterias.group(5)
                        aula = matchMaterias.group(6)
                        if not (aula == None):
                            aula = aula.strip()

                        sheet_Horarios.cell(row = rowI-1, column = 3).value = claveMateria
                        sheet_Horarios.cell(row = rowI-1, column = 4).value = nombreMateria
                        sheet_Horarios.cell(row = rowI-1, column = 5).value = grupo
                        sheet_Horarios.cell(row = rowI-1, column = 6).value = hora
                        sheet_Horarios.cell(row = rowI-1, column = 7).value = dias
                        sheet_Horarios.cell(row = rowI-1, column = 8).value = aula

                    elif matchMats:
                        grupo = matchMats.group(1)
                        hora = matchMats.group(2)
                        dias = matchMats.group(3)
                        aula = matchMats.group(4)
                        if not (aula == None):
                            aula = aula.strip()
                        sheet_Horarios.cell(row = rowI-1, column = 5).value = grupo
                        sheet_Horarios.cell(row = rowI-1, column = 6).value = hora
                        sheet_Horarios.cell(row = rowI-1, column = 7).value = dias
                        sheet_Horarios.cell(row = rowI-1, column = 8).value = aula


                    else:
                        sheet_Horarios.cell(row = rowI-1, column = 1).value = line

                    rowI += 1
        excelHorarios.save(f"Horarios_Maestros_{nombreArchivoString}.xlsx")
        m_row = sheet_Horarios.max_row 

        #Conversion dias de la semana
        for i in range(2, m_row + 1):
            nomMateria = str(sheet_Horarios.cell(row=i, column=4).value)
            cveMateria = str(sheet_Horarios.cell(row=i, column=3).value)
            grupo = str(sheet_Horarios.cell(row=i, column=5).value)
            dias = str(sheet_Horarios.cell(row=i, column=7).value)
            
            if not (dias == 'None'):
                sheet_Horarios.cell(row=i, column=7).value = convertir_a_dias(dias)


            if (nomMateria == 'None') and not (grupo == 'None'):
                sheet_Horarios.cell(row=i, column=4).value = str(sheet_Horarios.cell(row=i-1, column=4).value)
                sheet_Horarios.cell(row=i, column=3).value = str(sheet_Horarios.cell(row=i-1, column=3).value)
        excelHorarios.save(f"Horarios_Maestros_{nombreArchivoString}.xlsx")
        m_row = sheet_Horarios.max_row 

        #Ordenar materias por grupo (y hora)
        for i in range(2, m_row + 10):
            array = {}
            cveMateria = str(sheet_Horarios.cell(row=i, column=3).value)
            nomMateria = str(sheet_Horarios.cell(row=i, column=4).value)
            grupo = str(sheet_Horarios.cell(row=i, column=5).value)
            hora = str(sheet_Horarios.cell(row=i, column=6).value)
            dias = str(sheet_Horarios.cell(row=i, column=7).value)
            aula = str(sheet_Horarios.cell(row=i, column=8).value)

            if not (nomMateria == 'None') and not (grupo == 'None') and not (cveMateria == 'None') and not (hora == 'None'):
                array = {
                    "cveMateria": cveMateria,
                    "nomMateria": nomMateria,
                    "grupo": grupo,
                    "hora": hora,
                    "dias": dias,
                    "aula": aula
                }
                materiasArray.append(array)
            else:
                if not (materiasArray == []):
                    x = i - len(materiasArray)
                    materiasArray.sort(key=myFunc)
                    materiasArray.sort(key=myFunce)
                    for array in materiasArray:
                        sheet_Horarios.cell(row=x, column=3).value = array['cveMateria']
                        sheet_Horarios.cell(row=x, column=4).value = array['nomMateria']
                        sheet_Horarios.cell(row=x, column=5).value = array['grupo']
                        sheet_Horarios.cell(row=x, column=6).value = array['hora']
                        sheet_Horarios.cell(row=x, column=7).value = array['dias']
                        sheet_Horarios.cell(row=x, column=8).value = array['aula']
                        x+=1
                materiasArray = []
        excelHorarios.save(f"Horarios_Maestros_{nombreArchivoString}.xlsx")
        m_row = sheet_Horarios.max_row 

        #Funcion para agrupar los horarios de las materias impartidas según el grupo
        for i in range(2, m_row + 1):
            cveMateria = str(sheet_Horarios.cell(row=i, column=3).value)
            nomMateria = str(sheet_Horarios.cell(row=i, column=4).value)
            grupo = str(sheet_Horarios.cell(row=i, column=5).value)
            grupoNextRow = str(sheet_Horarios.cell(row=i+1, column=5).value)
            claveNextRow = str(sheet_Horarios.cell(row=i+1, column=3).value)
            diasNextRow = str(sheet_Horarios.cell(row=i+1, column=7).value)
            hora = str(sheet_Horarios.cell(row=i, column=6).value)
            #Fix para casos donde, por alguna razon, en el txt las 6pm sale incompleto
            if hora == '18:0':
                hora = '18:00'
            dias = str(sheet_Horarios.cell(row=i, column=7).value)
            aula = str(sheet_Horarios.cell(row=i, column=8).value)

            if not (nomMateria == 'None') and not (grupo == 'None') and not (cveMateria == 'None') and not (hora == 'None'):
                horasdeGrupo.append(hora)
                sheet_Horarios.cell(row=i, column=3).value = None
                sheet_Horarios.cell(row=i, column=4).value = None
                sheet_Horarios.cell(row=i, column=5).value = None
                sheet_Horarios.cell(row=i, column=6).value = None
                sheet_Horarios.cell(row=i, column=7).value = None
                sheet_Horarios.cell(row=i, column=8).value = None
                if not (grupo == grupoNextRow) or (cveMateria != claveNextRow) or (dias != diasNextRow):
                    primerHora = horasdeGrupo[0]
                    ultimaHora = horasdeGrupo[len(horasdeGrupo)-1]
                    x = len(horasdeGrupo)-1
                    sheet_Horarios.cell(row=i-x, column=3).value = cveMateria
                    sheet_Horarios.cell(row=i-x, column=4).value = nomMateria
                    sheet_Horarios.cell(row=i-x, column=5).value = grupo
                    ultimaHoraFinal = datetime.strptime(ultimaHora, '%H:%M')
                    ultimaHoraFinal += timedelta(minutes=30)
                    ultimaHoraFinal = ultimaHoraFinal.strftime('%H:%M')
                    sheet_Horarios.cell(row=i-x, column=6).value = f"{primerHora} - {ultimaHoraFinal}"
                    sheet_Horarios.cell(row=i-x, column=7).value = dias
                    sheet_Horarios.cell(row=i-x, column=8).value = aula
                    horasdeGrupo = []
        excelHorarios.save(f"Horarios_Maestros_{nombreArchivoString}.xlsx")
        m_row = sheet_Horarios.max_row 

        #Eliminar filas de materias vacías (toma tiempo)
        filas_para_eliminar = []
        for i in range(m_row+1, 1, -1):
            noEmpleado = str(sheet_Horarios.cell(row=i, column=1).value)
            nombreEmpleado = str(sheet_Horarios.cell(row=i, column=2).value)
            noEmpleadoArriba = str(sheet_Horarios.cell(row=i-1, column=1).value)
            nombreEmpleadoArriba = str(sheet_Horarios.cell(row=i-1, column=2).value)
            noEmpleadoAbajo = str(sheet_Horarios.cell(row=i+1, column=1).value)
            nombreEmpleadoAbajo = str(sheet_Horarios.cell(row=i+1, column=2).value)
            cveMateria = str(sheet_Horarios.cell(row=i, column=3).value)
            nomMateria = str(sheet_Horarios.cell(row=i, column=4).value)
            grupo = str(sheet_Horarios.cell(row=i, column=5).value)
            hora = str(sheet_Horarios.cell(row=i, column=6).value)
            dias = str(sheet_Horarios.cell(row=i, column=7).value)
            aula = str(sheet_Horarios.cell(row=i, column=8).value)

            if (noEmpleado =='None') and (nombreEmpleado == 'None') and (nomMateria == 'None') and (grupo == 'None') and (cveMateria == 'None') and (hora == 'None'):
                if (noEmpleadoArriba == 'None') and (nombreEmpleadoArriba == 'None') and (noEmpleadoAbajo == 'None') and (nombreEmpleadoAbajo == 'None'):
                    #sheet_Horarios.delete_rows(i,1)
                    filas_para_eliminar.append(i)
        for i in filas_para_eliminar:
            sheet_Horarios.delete_rows(i, 1)
        excelHorarios.save(f"Horarios_Maestros_{nombreArchivoString}.xlsx")
        m_row = sheet_Horarios.max_row 

        #Recorrer columnas de grupo a la izquierda (para darle formato al archivo final)
        for i in range(2, m_row + 1):
            cve = str(sheet_Horarios.cell(row=i, column=1).value)
            Nombre = str(sheet_Horarios.cell(row=i, column=2).value)
            cveMateria = str(sheet_Horarios.cell(row=i, column=3).value)
            nomMateria = str(sheet_Horarios.cell(row=i, column=4).value)
            grupo = str(sheet_Horarios.cell(row=i, column=5).value)
            hora = str(sheet_Horarios.cell(row=i, column=6).value)
            dias = str(sheet_Horarios.cell(row=i, column=7).value)
            aula = str(sheet_Horarios.cell(row=i, column=8).value)
            
            if not (cveMateria == 'None') and not (nomMateria == 'None') and (cve == 'None' and (Nombre == 'None')):
                #Valores
                sheet_Horarios.cell(row=i, column=1).value = sheet_Horarios.cell(row=i, column=3).value
                sheet_Horarios.cell(row=i, column=2).value = sheet_Horarios.cell(row=i, column=4).value
                sheet_Horarios.cell(row=i, column=3).value = sheet_Horarios.cell(row=i, column=5).value
                sheet_Horarios.cell(row=i, column=4).value = sheet_Horarios.cell(row=i, column=6).value
                sheet_Horarios.cell(row=i, column=5).value = sheet_Horarios.cell(row=i, column=7).value
                sheet_Horarios.cell(row=i, column=6).value = sheet_Horarios.cell(row=i, column=8).value
                sheet_Horarios.cell(row=i, column=7).value = None
                sheet_Horarios.cell(row=i, column=8).value = None

                #Estilos
                sheet_Horarios.cell(row=i, column=1).font = Font(italic=True, color="191919")
                sheet_Horarios.cell(row=i, column=2).font = Font(italic=True, color="191919")
                sheet_Horarios.cell(row=i, column=3).font = Font(italic=True, color="191919")
                sheet_Horarios.cell(row=i, column=4).font = Font(italic=True, color="191919")
                sheet_Horarios.cell(row=i, column=5).font = Font(italic=True, color="191919")
                sheet_Horarios.cell(row=i, column=6).font = Font(italic=True, color="191919")
                sheet_Horarios.cell(row=i, column=7).font = Font(italic=True, color="191919")
                sheet_Horarios.cell(row=i, column=8).font = Font(italic=True, color="191919")

        excelHorarios.save(f"Horarios_Maestros_{nombreArchivoString}.xlsx")
        m_row = sheet_Horarios.max_row 

        contador = 0

        hora1=""
        hora2=""
        hora1Next=""
        hora2Next=""

        #Acomodo de horarios segun el dia y sus horas cuando difieren (casos donde el horario del grupo cambia segun el día)
        for i in range(2, m_row + 1):
            cveMateria = str(sheet_Horarios.cell(row=i, column=1).value)
            cveMateriaNextRow = str(sheet_Horarios.cell(row=i+1, column=1).value)
            nomMat = str(sheet_Horarios.cell(row=i, column=2).value)
            gpo = str(sheet_Horarios.cell(row=i, column=3).value)
            gpoNextRow = str(sheet_Horarios.cell(row=i+1, column=3).value)
            horario = str(sheet_Horarios.cell(row=i, column=4).value)
            horarioNextRow = str(sheet_Horarios.cell(row=i+1, column=4).value)
            frecuencia = str(sheet_Horarios.cell(row=i, column=5).value)
            frecuenciaNextRow = str(sheet_Horarios.cell(row=i+1, column=5).value)
            aula = str(sheet_Horarios.cell(row=i, column=6).value)
            aulaNextRow = str(sheet_Horarios.cell(row=i+1, column=6).value)

            if not (gpo == 'None') and not (horario == 'None') and not (frecuencia == 'None') and not (frecuenciaNextRow == 'None'):
                lenDias = len(frecuencia.split(","))
                lenDiasNextRow = len(frecuenciaNextRow.split(","))
                hora1, hora2 = horario.split(" - ")
                hora1Next, hora2Next = horarioNextRow.split(" - ")
                if not (frecuencia == frecuenciaNextRow) and (cveMateria == cveMateriaNextRow) and (gpo == gpoNextRow) and not (lenDias == lenDiasNextRow):
                    if (lenDias > lenDiasNextRow):
                        if not (aula == aulaNextRow):
                            aula = aula.replace('  ', ',')
                            aulaNextRow = aulaNextRow.replace('  ', ',')
                            lst1 = aula.split(",")
                            lst2 = aulaNextRow.split(",")
                            st1 = set(lst1)
                            st2 = set(lst2)
                            nw_st1 = st1 - st2
                            nw_st2 = st2
                            nw_str1 = ",".join(sorted(list(nw_st1)))
                            nw_str2 = ",".join(sorted(list(nw_st2)))
                            sheet_Horarios.cell(row=i, column=6).value = f"{nw_str1}"
                            sheet_Horarios.cell(row=i+1, column=6).value = f"{nw_str2}"
                        sheet_Horarios.cell(row=i+1, column=4).value = f"{hora1} - {hora2Next}"
                        # Split strings into lists
                        list1 = frecuencia.split(",")
                        list2 = frecuenciaNextRow.split(",")
                        # Convert lists to sets
                        set1 = set(list1)
                        set2 = set(list2)
                        # Find the difference between the sets
                        new_set1 = set1 - set2
                        new_set2 = set2
                        # Convert sets back to lists and then to strings
                        new_string1 = ",".join(sorted(list(new_set1)))
                        new_string2 = ",".join(sorted(list(new_set2)))

                        sheet_Horarios.cell(row=i, column=5).value = f"{new_string1}"
                        sheet_Horarios.cell(row=i+1, column=5).value = f"{new_string2}"

                    if (lenDias < lenDiasNextRow):
                        if not (aula == aulaNextRow):
                            aula = aula.replace('  ', ',')
                            aulaNextRow = aulaNextRow.replace('  ', ',')
                            lst1 = aula.split(",")
                            lst2 = aulaNextRow.split(",")
                            st1 = set(lst1)
                            st2 = set(lst2)
                            nw_st1 = st1
                            nw_st2 = st2 - st1
                            nw_str1 = ",".join(sorted(list(nw_st1)))
                            nw_str2 = ",".join(sorted(list(nw_st2)))
                            sheet_Horarios.cell(row=i, column=6).value = f"{nw_str1}"
                            sheet_Horarios.cell(row=i+1, column=6).value = f"{nw_str2}"
                        sheet_Horarios.cell(row=i, column=4).value = f"{hora1} - {hora2Next}"
                        # Split strings into lists
                        list1 = frecuencia.split(",")
                        list2 = frecuenciaNextRow.split(",")
                        # Convert lists to sets
                        set1 = set(list1)
                        set2 = set(list2)
                        # Find the difference between the sets
                        new_set1 = set1
                        new_set2 = set2 - set1
                        # Convert sets back to lists and then to strings
                        new_string1 = ",".join(sorted(list(new_set1)))
                        new_string2 = ",".join(sorted(list(new_set2)))

                        sheet_Horarios.cell(row=i, column=5).value = f"{new_string1}"
                        sheet_Horarios.cell(row=i+1, column=5).value = f"{new_string2}"

        excelHorarios.save(f"Horarios_Maestros_{nombreArchivoString}.xlsx")
        m_row = sheet_Horarios.max_row 

        #Agregar modalidad de plan por materia 
        for i in range(2, m_row + 1):
            grupo = str(sheet_Horarios.cell(row=i, column=3).value)
            horario = str(sheet_Horarios.cell(row=i, column=4).value)
            frecuencia = str(sheet_Horarios.cell(row=i, column=5).value)
            aula = str(sheet_Horarios.cell(row=i, column=6).value)
            
            if not (grupo == 'None') and not (horario == 'None') and not (frecuencia == 'None'):
                #si mod 1 cambiar a 2015, si mod 4 cambiar a 2021 y si mod 5 cambiar a 2022 en nombre del txt
                
                if matchFileName.group(4) == "1":
                    sheet_Horarios.cell(row=i, column=7).value = "2015"
                if matchFileName.group(4) == "4":
                    sheet_Horarios.cell(row=i, column=7).value = "2021"
                if matchFileName.group(4) == "5":
                    sheet_Horarios.cell(row=i, column=7).value = "2022"

        excelHorarios.save(f"Horarios_Maestros_{nombreArchivoString}.xlsx")
        m_row = sheet_Horarios.max_row 

        #Agregar modalidad de materia
        for i in range(2, m_row + 1):
            grupo = str(sheet_Horarios.cell(row=i, column=3).value)
            horario = str(sheet_Horarios.cell(row=i, column=4).value)
            frecuencia = str(sheet_Horarios.cell(row=i, column=5).value)
            aula = str(sheet_Horarios.cell(row=i, column=6).value)
            
            if not (grupo == 'None') and not (horario == 'None') and not (frecuencia == 'None'):
                if ("AVI" in aula) or ("avi" in aula):
                    sheet_Horarios.cell(row=i, column=8).value = "EN LINEA"
                else:
                    sheet_Horarios.cell(row=i, column=8).value = "PRESENCIAL"

        excelHorarios.save(f"Horarios_Maestros_{nombreArchivoString}.xlsx")
        m_row = sheet_Horarios.max_row 


        #Guardar todos los archivos en un objeto para crear el final
        excel_files.append(f"Horarios_Maestros_{nombreArchivoString}.xlsx")

        print(f"Listo {nombreArchivoString}")
        print(f"Cargando... \n")

    wb_combined = openpyxl.Workbook()
    sheet_combined = wb_combined.active

    #Iterar todos los archivos de excel creados
    for excel_file in excel_files:
        #Nuevo archivo de Excel
        wb = openpyxl.load_workbook(excel_file)
        sheet = wb.active

        #Insertar todas las filas de todos los archivos en el excel nuevo 
        for row in sheet.iter_rows(values_only=True):
            sheet_combined.append(row)

        wb.close()

    wb_combined.save(f"Horarios_Maestros_{matchFileName.group(2)}.xlsx")
    m_row = sheet_combined.max_row 

    #Eliminar filas de nombres de columnas
    for i in range(2, m_row + 1):
        clave = str(sheet_combined.cell(row=i, column=1).value)

        if (clave == "Clave"):
            sheet_combined.cell(row=i, column=1).value = None
            sheet_combined.cell(row=i, column=2).value = None
            sheet_combined.cell(row=i, column=3).value = None
            sheet_combined.cell(row=i, column=4).value = None
            sheet_combined.cell(row=i, column=5).value = None
            sheet_combined.cell(row=i, column=6).value = None
            sheet_combined.cell(row=i, column=7).value = None
            sheet_combined.cell(row=i, column=8).value = None

    wb_combined.save(f"Horarios_Maestros_{matchFileName.group(2)}.xlsx")
    m_row = sheet_combined.max_row 


    #Modificaciones del archivo final

    #Obtener el listado de maestros que aparecen repetidos
    clavesMaestro = []
    for i in range(2, m_row + 1):
        clave = str(sheet_combined.cell(row=i, column=1).value)
        nombre = str(sheet_combined.cell(row=i, column=2).value)
        grupo = str(sheet_combined.cell(row=i, column=3).value)
        horario = str(sheet_combined.cell(row=i, column=4).value)
        frecuencia = str(sheet_combined.cell(row=i, column=5).value)
        aula = str(sheet_combined.cell(row=i, column=6).value)
        moda = str(sheet_combined.cell(row=i, column=7).value)
        modaMat = str(sheet_combined.cell(row=i, column=8).value)

        if not(clave == "None") and not (nombre == "None") and (grupo == "None") and (horario == "None") and (frecuencia == "None"):
            clavesMaestro.append(clave)
    clavesMaestroRepetidos = []
    conteo_elementos = Counter(clavesMaestro)
    for elemento, conteo in conteo_elementos.items():
        if conteo > 1:
            clavesMaestroRepetidos.append(elemento)
    materiasArray = []
    llenar = False

    #Juntar las materias de cada maestro repetido en una sola seccion
    for cve in clavesMaestroRepetidos:
        aparicionMaestro = 0
        for i in range(2, m_row*2):
            array = {}
            clave = str(sheet_combined.cell(row=i, column=1).value)
            nombre = str(sheet_combined.cell(row=i, column=2).value)
            grupo = str(sheet_combined.cell(row=i, column=3).value)
            horario = str(sheet_combined.cell(row=i, column=4).value)
            frecuencia = str(sheet_combined.cell(row=i, column=5).value)
            aula = str(sheet_combined.cell(row=i, column=6).value)
            moda = str(sheet_combined.cell(row=i, column=7).value)
            modaMat = str(sheet_combined.cell(row=i, column=8).value)


            if (cve == clave):     
                nombreMaestroRepetido = nombre
                llenar = True
                aparicionMaestro += 1
                if aparicionMaestro == 1:
                        lineaInsert = i + 1
                continue

            if (llenar == True):
                if not (clave == "None") and not (grupo == 'None') and not (nombre == 'None') and not (frecuencia == 'None'):
                    array = {
                        "clave": clave,
                        "nombre": nombre,
                        "grupo": grupo,
                        "horario": horario,
                        "frecuencia": frecuencia,
                        "aula": aula,
                        "moda": moda,
                        "modaMat": modaMat,
                    }
                    materiasArray.append(array)
                    sheet_combined.cell(row=i, column=1).value = None
                    sheet_combined.cell(row=i, column=2).value = None
                    sheet_combined.cell(row=i, column=3).value = None
                    sheet_combined.cell(row=i, column=4).value = None
                    sheet_combined.cell(row=i, column=5).value = None
                    sheet_combined.cell(row=i, column=6).value = None
                    sheet_combined.cell(row=i, column=7).value = None
                    sheet_combined.cell(row=i, column=8).value = None
                    continue
                else:
                    llenar = False
                    
        for row_index, data in enumerate(materiasArray, start=lineaInsert):  # Start enumeration from row 3
            # Insert a new row at the specified index
            sheet_combined.insert_rows(row_index)
            # Assign values to the newly inserted row
            sheet_combined.cell(row=row_index, column=1).value = data["clave"]
            sheet_combined.cell(row=row_index, column=2).value = data["nombre"]
            sheet_combined.cell(row=row_index, column=3).value = data["grupo"]
            sheet_combined.cell(row=row_index, column=4).value = data["horario"]
            sheet_combined.cell(row=row_index, column=5).value = data["frecuencia"]
            sheet_combined.cell(row=row_index, column=6).value = data["aula"]
            sheet_combined.cell(row=row_index, column=7).value = data["moda"]
            sheet_combined.cell(row=row_index, column=8).value = data["modaMat"]
        materiasArray = []

    wb_combined.save(f"Horarios_Maestros_{matchFileName.group(2)}.xlsx")
    {matchFileName.group(3)}
    m_row = sheet_combined.max_row       

    #Eliminar maestros repetidos
    for cve in clavesMaestroRepetidos:
        aparicionMaestro = 0
        for i in range(2, m_row + 1):
            array = {}
            clave = str(sheet_combined.cell(row=i, column=1).value)
            nombre = str(sheet_combined.cell(row=i, column=2).value)

            if (cve == clave):     
                aparicionMaestro += 1
                if aparicionMaestro > 1:
                        sheet_combined.cell(row=i, column=1).value = None
                        sheet_combined.cell(row=i, column=2).value = None
                continue
    wb_combined.save(f"Horarios_Maestros_{matchFileName.group(2)}.xlsx")
    m_row = sheet_combined.max_row  

    #Eliminar filas de materias vacías en el archivo final (toma tiempo)
    filas_para_eliminar = []
    for i in range(m_row+1, 1, -1):
        clave = str(sheet_combined.cell(row=i, column=1).value)
        claveArriba = str(sheet_combined.cell(row=i+1, column=1).value)
        nombre = str(sheet_combined.cell(row=i, column=2).value)
        nombreArriba = str(sheet_combined.cell(row=i+1, column=2).value)
        grupo = str(sheet_combined.cell(row=i, column=3).value)
        horario = str(sheet_combined.cell(row=i, column=4).value)
        frecuencia = str(sheet_combined.cell(row=i, column=5).value)
        aula = str(sheet_combined.cell(row=i, column=6).value)
        moda = str(sheet_combined.cell(row=i, column=7).value)
        modaMat = str(sheet_combined.cell(row=i, column=8).value)

        if (clave =='None') and (nombre == 'None') and (grupo == 'None') and (horario == 'None') and (frecuencia == 'None') and (aula == 'None') and (moda == 'None') and (modaMat == 'None'):
            if (claveArriba == 'None') and (nombreArriba == 'None'):
                #sheet_combined.delete_rows(i,1)
                filas_para_eliminar.append(i)
    for i in filas_para_eliminar:
        sheet_combined.delete_rows(i, 1)
    wb_combined.save(f"Horarios_Maestros_{matchFileName.group(2)}.xlsx")
    m_row = sheet_combined.max_row 

    #TESTTESTTESTTESTTESTTESTTESTTESTTESTTESTTESTTESTTESTTESTTESTTESTTESTTESTTESTTESTTESTTESTTESTTESTTESTTESTTESTTESTTESTTESTTESTTESTTESTTESTTESTTESTTESTTESTTESTTESTTEST
    #Eliminar filas de materias vacías en el archivo final (toma tiempo)
    materiasArray = []
    for i in range(2, m_row + 100):
            array = {}
            cveMateria = str(sheet_combined.cell(row=i, column=1).value)
            nomMateria = str(sheet_combined.cell(row=i, column=2).value)
            grupo = str(sheet_combined.cell(row=i, column=3).value)
            hora = str(sheet_combined.cell(row=i, column=4).value)
            dias = str(sheet_combined.cell(row=i, column=5).value)
            aula = str(sheet_combined.cell(row=i, column=6).value)
            mod = str(sheet_combined.cell(row=i, column=7).value)
            modMat = str(sheet_combined.cell(row=i, column=8).value)

            if not (nomMateria == 'None') and not (grupo == 'None') and not (cveMateria == 'None') and not (hora == 'None'):
                array = {
                    "cveMateria": cveMateria,
                    "nomMateria": nomMateria,
                    "grupo": grupo,
                    "hora": hora,
                    "dias": dias,
                    "aula": aula,
                    "mod": mod,
                    "modMat": modMat
                }
                materiasArray.append(array)
            else:
                if not (materiasArray == []):
                    x = i - len(materiasArray)
                    materiasArray.sort(key=myFunc)
                    materiasArray.sort(key=myFunce)
                    for array in materiasArray:
                        sheet_combined.cell(row=x, column=1).value = array['cveMateria']
                        sheet_combined.cell(row=x, column=2).value = array['nomMateria']
                        sheet_combined.cell(row=x, column=3).value = array['grupo']
                        sheet_combined.cell(row=x, column=4).value = array['hora']
                        sheet_combined.cell(row=x, column=5).value = array['dias']
                        sheet_combined.cell(row=x, column=6).value = array['aula']
                        sheet_combined.cell(row=x, column=7).value = array['mod']
                        sheet_combined.cell(row=x, column=8).value = array['modMat']
                        x+=1
                materiasArray = []
    wb_combined.save(f"Horarios_Maestros_{matchFileName.group(2)}.xlsx")
    m_row = sheet_combined.max_row 

    #FINDELTESTFINDELTESTFINDELTESTFINDELTESTFINDELTESTFINDELTESTFINDELTESTFINDELTESTFINDELTESTFINDELTESTFINDELTESTFINDELTESTFINDELTESTFINFINDELTEST
    #Darle estilos finalmente al archivo
    sheet_combined.cell(row = 1, column = 1).font = Font(bold=True, size=13)
    sheet_combined.cell(row = 1, column = 2).font = Font(bold=True, size=13)
    sheet_combined.cell(row = 1, column = 3).font = Font(bold=True, size=13)
    sheet_combined.cell(row = 1, column = 4).font = Font(bold=True, size=13)
    sheet_combined.cell(row = 1, column = 5).font = Font(bold=True, size=13)
    sheet_combined.cell(row = 1, column = 6).font = Font(bold=True, size=13)
    sheet_combined.cell(row = 1, column = 7).font = Font(bold=True, size=13)
    sheet_combined.cell(row = 1, column = 8).font = Font(bold=True, size=13)
    sheet_combined.cell(row = 1, column = 1).fill = PatternFill(start_color="C1E1C1", end_color="C1E1C1", fill_type="solid")
    sheet_combined.cell(row = 1, column = 2).fill = PatternFill(start_color="C1E1C1", end_color="C1E1C1", fill_type="solid")
    sheet_combined.cell(row = 1, column = 3).fill = PatternFill(start_color="C1E1C1", end_color="C1E1C1", fill_type="solid")
    sheet_combined.cell(row = 1, column = 4).fill = PatternFill(start_color="C1E1C1", end_color="C1E1C1", fill_type="solid")
    sheet_combined.cell(row = 1, column = 5).fill = PatternFill(start_color="C1E1C1", end_color="C1E1C1", fill_type="solid")
    sheet_combined.cell(row = 1, column = 6).fill = PatternFill(start_color="C1E1C1", end_color="C1E1C1", fill_type="solid")
    sheet_combined.cell(row = 1, column = 7).fill = PatternFill(start_color="C1E1C1", end_color="C1E1C1", fill_type="solid")
    sheet_combined.cell(row = 1, column = 8).fill = PatternFill(start_color="C1E1C1", end_color="C1E1C1", fill_type="solid")
    for i in range(2, m_row + 1):
        clave = str(sheet_combined.cell(row=i, column=1).value)
        nombre = str(sheet_combined.cell(row=i, column=2).value)
        grupo = str(sheet_combined.cell(row=i, column=3).value)
        horario = str(sheet_combined.cell(row=i, column=4).value)
        frecuencia = str(sheet_combined.cell(row=i, column=5).value)
        aula = str(sheet_combined.cell(row=i, column=6).value)
        moda = str(sheet_combined.cell(row=i, column=7).value)
        modaMat = str(sheet_combined.cell(row=i, column=8).value)

        sheet_combined.cell(row = i, column = 1).font = Font(italic=True, size=11)
        sheet_combined.cell(row = i, column = 2).font = Font(italic=True, size=11)
        sheet_combined.cell(row = i, column = 3).font = Font(italic=True, size=11)
        sheet_combined.cell(row = i, column = 4).font = Font(italic=True, size=11)
        sheet_combined.cell(row = i, column = 5).font = Font(italic=True, size=11)
        sheet_combined.cell(row = i, column = 6).font = Font(italic=True, size=11)
        sheet_combined.cell(row = i, column = 7).font = Font(italic=True, size=11)
        sheet_combined.cell(row = i, column = 8).font = Font(italic=True, size=11)

        if not (clave =='None') and not (nombre == 'None') and (grupo == 'None') and (horario == 'None') and (frecuencia == 'None') and (aula == 'None') and (moda == 'None') and (modaMat == 'None'):
            sheet_combined.cell(row = i, column = 1).font = Font(italic=True, bold=True, size=12)
            sheet_combined.cell(row = i, column = 2).font = Font(italic=True, bold=True, size=12)
    wb_combined.save(f"Horarios_Maestros_{matchFileName.group(2)}.xlsx")

    print(f"Archivo final {matchFileName.group(2)} generado")
    pyautogui.alert(f"Archivo final Horarios_Maestros_{matchFileName.group(2)} generado, ya ha terminado", title='Archivo final generado', button='Listo')
    print(f"Listo! Ha terminado")

def rutaGuardar():
    global rutaGuardado
    rutaGuardado = fd.askdirectory()
    print (rutaGuardado)

def switch_plan(case):
    
    if case == str(2015):
        valor = str(1)
        return valor
    elif case == str(2021):
        valor = str(4)
        return valor
    elif case == str(2022):
        valor = str(5)
        return valor
    else:
        valor = "N/E"
        return valor

def archivoComparacion():
    
    #Seleccion del archivo de Excel del cual se tomaran los datos
    pyautogui.alert("Ingrese la ubicacion del Archivo de Excel Horarios_Maestros_(Periodo)")
    path = askopenfilename(filetypes=[("Excel files", ".xlsx .xls")])
    wb_obj = openpyxl.load_workbook(path) 
    sheet_obj = wb_obj.active 
    m_row = sheet_obj.max_row 
    m_col = sheet_obj.max_column 

    pyautogui.alert("Ingrese la ubicacion del Archivo de Excel Reporte de Horarios")
    path2 = askopenfilename(filetypes=[("Excel files", ".xlsx .xls")])
    wb_obj2 = openpyxl.load_workbook(path2) 
    sheet_obj2 = wb_obj2.active 
    m_row2 = sheet_obj2.max_row 
    m_col2 = sheet_obj2.max_column

    maestrosCves = []

    for i in range(2, m_row + 1):
        clave = str((sheet_obj.cell(row = i, column = 1)).value)
        nombre = (sheet_obj.cell(row = i, column = 2)).value
        grupo = (sheet_obj.cell(row = i, column = 3)).value
        hora = (sheet_obj.cell(row = i, column = 4)).value 

        if not (clave == 'None') and not (nombre == None) and (grupo == None) and (hora == None):

            array = {
                "clave": clave,
                "nombre": nombre,
                "grupo": grupo,
                "horario": hora
            }
            maestrosCves.append(array)

    wb_newComp = openpyxl.Workbook()
    sheet_newComp = wb_newComp.active
    m_row = sheet_newComp.max_row 
    celda = 2

    for array in maestrosCves:
        #print(f"\n{array['clave']} {array['nombre']}")
        sheet_newComp.cell(row=celda, column=1).value = str(array['clave'])
        sheet_newComp.cell(row=celda, column=2).value = str(array['nombre'])
        celda += 1

        for i in range(10, m_row2 + 1):
            claveComparacion = str((sheet_obj2.cell(row = i, column = 8)).value)
            claveComparacion = claveComparacion.strip()
            if len(claveComparacion) < 6:
                claveComparacion = claveComparacion.zfill(6) 
            nomMaestroComp = str((sheet_obj2.cell(row = i, column = 9)).value)
            materia = str((sheet_obj2.cell(row = i, column = 3)).value)
            gpo = str((sheet_obj2.cell(row = i, column = 12)).value)
            hr = str((sheet_obj2.cell(row = i, column = 10)).value)
            frec = str((sheet_obj2.cell(row = i, column = 11)).value)
            aul = str((sheet_obj2.cell(row = i, column = 13)).value)
            cveMat = str((sheet_obj2.cell(row = i, column = 2)).value)
            plaN = str((sheet_obj2.cell(row = i, column = 7)).value)
            modalidadPlan = switch_plan(plaN)

            if (array['clave'] in claveComparacion):

                print(str(modalidadPlan))
                if str(modalidadPlan) == "1":
                    modalidadPlan = "2015"
                if str(modalidadPlan) == "3":
                    modalidadPlan = "2021"
                if str(modalidadPlan) == "5":
                    modalidadPlan = "2022"
                
                #print(f"{cveMat} {materia} {gpo} {hr} {frec} {aul}")
                sheet_newComp.cell(row=celda, column=1).value = str(cveMat)
                sheet_newComp.cell(row=celda, column=2).value = str(materia)
                sheet_newComp.cell(row=celda, column=3).value = str(gpo)
                sheet_newComp.cell(row=celda, column=4).value = str(hr)
                sheet_newComp.cell(row=celda, column=5).value = str(frec)
                sheet_newComp.cell(row=celda, column=6).value = str(aul)
                sheet_newComp.cell(row=celda, column=7).value = str(modalidadPlan)

                print(str(modalidadPlan))

                celda += 1
        celda += 1

    wb_newComp.save(f"ComparacionReporteHorarios.xlsx")
    m_row = sheet_newComp.max_row 

    for i in range(2, m_row + 1):
        clave = str(sheet_newComp.cell(row=i, column=1).value)
        nombre = str(sheet_newComp.cell(row=i, column=2).value)
        grupo = str(sheet_newComp.cell(row=i, column=3).value)
        horario = str(sheet_newComp.cell(row=i, column=4).value)
        frecuencia = str(sheet_newComp.cell(row=i, column=5).value)
        aula = str(sheet_newComp.cell(row=i, column=6).value)
        moda = str(sheet_newComp.cell(row=i, column=7).value)
        modaMat = str(sheet_newComp.cell(row=i, column=8).value)

        sheet_newComp.cell(row = i, column = 1).font = Font(italic=True, size=11)
        sheet_newComp.cell(row = i, column = 2).font = Font(italic=True, size=11)
        sheet_newComp.cell(row = i, column = 3).font = Font(italic=True, size=11)
        sheet_newComp.cell(row = i, column = 4).font = Font(italic=True, size=11)
        sheet_newComp.cell(row = i, column = 5).font = Font(italic=True, size=11)
        sheet_newComp.cell(row = i, column = 6).font = Font(italic=True, size=11)
        sheet_newComp.cell(row = i, column = 7).font = Font(italic=True, size=11)
        sheet_newComp.cell(row = i, column = 8).font = Font(italic=True, size=11)

        if not (clave =='None') and not (nombre == 'None') and (grupo == 'None') and (horario == 'None') and (frecuencia == 'None') and (aula == 'None'):
            sheet_newComp.cell(row = i, column = 1).font = Font(italic=True, bold=True, size=12)
            sheet_newComp.cell(row = i, column = 2).font = Font(italic=True, bold=True, size=12)

    wb_newComp.save(f"ComparacionReporteHorarios.xlsx")
    m_row = sheet_newComp.max_row 



    materiasArray = []

    for i in range(2, m_row + 10):
        array = {}
        cveMateria = str(sheet_newComp.cell(row=i, column=1).value)
        nomMateria = str(sheet_newComp.cell(row=i, column=2).value)
        grupo = str(sheet_newComp.cell(row=i, column=3).value)
        hora = str(sheet_newComp.cell(row=i, column=4).value)
        dias = str(sheet_newComp.cell(row=i, column=5).value)
        aula = str(sheet_newComp.cell(row=i, column=6).value)

        if not (nomMateria == 'None') and not (grupo == 'None') and not (cveMateria == 'None') and not (hora == 'None'):
            array = {
                "cveMateria": cveMateria,
                "nomMateria": nomMateria,
                "grupo": grupo,
                "hora": hora,
                "dias": dias,
                "aula": aula
            }
            materiasArray.append(array)
        else:
            if not (materiasArray == []):
                x = i - len(materiasArray)
                materiasArray.sort(key=myFunc)
                materiasArray.sort(key=myFunce)
                for array in materiasArray:
                    sheet_newComp.cell(row=x, column=1).value = array['cveMateria']
                    sheet_newComp.cell(row=x, column=2).value = array['nomMateria']
                    sheet_newComp.cell(row=x, column=3).value = array['grupo']
                    sheet_newComp.cell(row=x, column=4).value = array['hora']
                    sheet_newComp.cell(row=x, column=5).value = array['dias']
                    sheet_newComp.cell(row=x, column=6).value = array['aula']
                    x+=1
            materiasArray = []
    wb_newComp.save(f"ComparacionReporteHorarios.xlsx")
    m_row = sheet_newComp.max_row 
    print(f"Archivo Generado")
    pyautogui.alert(f"Archivo ComparacionReporteHorarios.xlsx generado", title='Archivo generado', button='Listo')

def buscarEquivalentes():
    pyautogui.alert("Ingrese la ubicacion del Archivo de Excel ComparacionReporteHorarios")
    path = askopenfilename(filetypes=[("Excel files", ".xlsx .xls")])
    wb_obj = openpyxl.load_workbook(path) 
    sheet_obj = wb_obj.active 
    m_row = sheet_obj.max_row 
    m_col = sheet_obj.max_column 


    filas_para_eliminar = []
    for i in range(m_row+1, 1, -1):
        clave = str(sheet_obj.cell(row=i, column=1).value)
        nombre = str(sheet_obj.cell(row=i, column=2).value)
        grupo = str(sheet_obj.cell(row=i, column=3).value)
        horario = str(sheet_obj.cell(row=i, column=4).value)
        frecuencia = str(sheet_obj.cell(row=i, column=5).value)
        aula = str(sheet_obj.cell(row=i, column=6).value)
        moda = str(sheet_obj.cell(row=i, column=7).value)

        if not (clave =='None') and not (nombre == 'None') and not (grupo == 'None') and not (horario == 'None') and not (frecuencia == 'None') and not (aula == 'None'):
            if not ('-E' in grupo):
                #sheet_combined.delete_rows(i,1)
                filas_para_eliminar.append(i)

    for i in filas_para_eliminar:
        sheet_obj.delete_rows(i, 1)
    wb_obj.save(f"Horarios_Materias_Equivalentes.xlsx")
    m_row = sheet_obj.max_row 

    filas_para_eliminar = []
    for i in range(m_row+2, 1, -1):
        clave = str(sheet_obj.cell(row=i, column=1).value)
        nombre = str(sheet_obj.cell(row=i, column=2).value)
        claveAbajo = str(sheet_obj.cell(row=i+1, column=1).value)
        nombreAbajo = str(sheet_obj.cell(row=i+1, column=2).value)
        grupo = str(sheet_obj.cell(row=i, column=3).value)
        horario = str(sheet_obj.cell(row=i, column=4).value)
        frecuencia = str(sheet_obj.cell(row=i, column=5).value)
        aula = str(sheet_obj.cell(row=i, column=6).value)
        moda = str(sheet_obj.cell(row=i, column=7).value)


        if (clave !='None') and (nombre != 'None') and (grupo == 'None') and (horario == 'None') and (frecuencia == 'None') and (aula == 'None'):
            if (claveAbajo == 'None') and (claveAbajo == 'None'):
                #sheet_combined.delete_rows(i,1)
                filas_para_eliminar.append(i)
                filas_para_eliminar.append(i-1)

    for i in filas_para_eliminar:
        sheet_obj.delete_rows(i, 1)
    wb_obj.save(f"Horarios_Materias_Equivalentes.xlsx")
    m_row = sheet_obj.max_row 

    pyautogui.alert("Archivo Horarios_Materias_Equivalentes generado", title='Archivo de equivalencias listo', button='Listo')

def parametrosExcel():

    if menu.get() == "Elija una opción":
        messagebox.showinfo(message="Por favor, elija una opción válida.")
    elif menu.get() == "1. Generar Horarios de Docentes":
        funcionPrincipal()
    elif menu.get() == "2. Generar Archivo de comparación con Reporte":
        archivoComparacion()
    elif menu.get() == "3. Generar Archivo de Grupos Equivalentes":
        buscarEquivalentes()


ventana = tkinter.Tk()
ventana.title("Universidad Autónoma de Nuevo León")
ventana.config(background="#f8f9fa")
ventana.resizable(False,False)
altura = 350
anchura = 600
alt_pantalla = ventana.winfo_screenheight()
anch_pantalla = ventana.winfo_screenwidth()
x = int((anch_pantalla/2) - (anchura/2))
y = int((alt_pantalla/2) - (altura/2))
ventana.geometry("{}x{}+{}+{}".format(anchura, altura,x,y-100))


etiqueta = tkinter.Label(ventana, text = "Generador de Horarios de Docentes en Excel", bg = "light grey", bd=2, relief="groove", font="Arial 10")
etiqueta.pack(fill=tkinter.X)

# nomenclatura = tkinter.Label(ventana, bg="#f8f9fa", text="Nomenclatura recomendada: Cuartas 401.txt, Segundas 420.txt, etc.", font="arial 8")
# nomenclatura.place(height=20, width=350, x=125, y=60)

botonExcel = tkinter.Button(ventana, text="Crear Excel", relief="groove", font="Arial 12", justify="center", bg="#D4D4D4", command=parametrosExcel)
botonExcel.place(height=50, width=110 , x=250, y=200)

botonCerrar = tkinter.Button(ventana, text="Cerrar Menú", relief="groove", font="Arial 12", justify="center", bg="#D4D4D4", command=ventana.destroy)
botonCerrar.place(height=50, width=110 , x=250, y=260)

options = [
    "1. Generar Horarios de Docentes",
    "2. Generar Archivo de comparación con Reporte",
    "3. Generar Archivo de Grupos Equivalentes"
]

menu = ttk.Combobox(ventana, values=options, height=30, width=60, state="readonly")
menu.place(x=115, y=40)
menu.set("Elija una opción")

# botonAyuda = tkinter.Button(ventana, text="Ayuda", relief="groove", font="arial 8", justify="center", bg="#D4D4D4", command=ayuda)
# botonAyuda.place(height=40, width=50, x=530, y=290)
ventana.mainloop()