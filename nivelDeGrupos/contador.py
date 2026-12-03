import pandas as pd

from os import path
import os 

from openpyxl import Workbook
from openpyxl.styles import NamedStyle, PatternFill, Border, Side, Alignment
from openpyxl.styles import Font, Alignment, PatternFill
from openpyxl.utils.dataframe import dataframe_to_rows

import re

from tkinter import messagebox
from  tkinter import *
from tkinter import ttk


nombreArchivo = r'C:\Users\DELL\Desktop\SS\Programa Contador de Oportunidades\Todos los planes\Horario.xlsx'

def CrearArchivo(archivos,nombreExcel):
    for archivo in archivos:
        if isinstance(archivo, str):
            name = os.path.basename(archivo)
    
    print("Nombre del archivo",nombreExcel)

    datos = []
    datos_420 = []
    datos_430 = []
    datos_440 = []
    posicion = []
    posicion_420 = []
    posicion_430 = []
    posicion_440 = []
  
    for archivo in archivos:
        name = os.path.basename(archivo)
        N_name = name.removesuffix('.txt')
        Carr = N_name[13:]
        #print(f'Carrera: {Carr}')

        if 'LMAD' in Carr:
            Carr = 'LIC. EN MULTIMEDIA Y ANIMACION DIGITAL'
        elif 'LF' in Carr:
            Carr = 'LIC. EN FISICA'
        elif 'LM' in Carr:
            Carr = 'LIC. EN MATEMATICAS'
        elif 'LSTI' in Carr:
            Carr = 'LIC. EN SEGURIDAD EN TEC. DE INFORMACION'

        if '401' in name:
            if os.path.exists(archivo):
                with open(archivo, 'r', encoding='utf-8') as file:
                    data = file.read()
                for i, line in enumerate(data.splitlines()):
                    if re.match(r'^\s+\d', line):
                        if 'UNIVERSIDAD' in line:
                            continue
                        if all(char.isdigit() for char in line[10:17]):
                            #print("Matricula",line[10:17])
                            #print("Posicion de la linea:",i+1)
                            posicion.append(i)
                 ##pistache en $120.00 1/2 KG NUEZ EN 113 1/2 KG
                
                for i, line in enumerate(data.splitlines()):
                    if i in posicion:
                            matricula = line[10:17]
                            Nombre = line[19:]
                            Carrera = Carr
                            cont_1ra = 0
                            cont_2da = 0
                            cont_3ra = 0
                            cont_4ta = 0
                            cont_5ta = 0
                            cont_6ta = 0

                            proxima_posicion = None

                            for valor in posicion:
                                if valor > i:
                                    proxima_posicion = valor
                                    
                                    break
                                
                            
                            #print(f'Posicion actual: {i} Proxima posicion: {proxima_posicion}\nLinea Actual: {line}')
                            #print("Siguiente linea",line)
                            
                            # Si se encontró una próxima posición válida, configura sig_lineas
                            #print(proxima_posicion)

                            if proxima_posicion is not None:
                                sig_lineas = data.splitlines()[i:proxima_posicion]
                                #print("Se pudo")
                            else:
                                sig_lineas = data.splitlines()[i:]  # No se encontró una próxima posición válida
                                #print("Conjunto vacio")

                            

                            for linea in sig_lineas:
                                if  linea[7:8].isdigit():
                                    #print("Valor de linea: ",linea[7:8])
                                    print()
                                    val = linea[80:81]
                                    
                                    print()
                                    k = -1
                                    while k >= -len(val) and val[k] == ' ':
                                        k -= 1
                                    
                                    
                                    if k >= -len(val):
                                        val = val[k]
                                    else:
                                        val = ''

                                    #print("Oportunidad con un solo caracter: ",val)
                                    
                                    if val == '1':
                                        cont_1ra +=1
                                    elif val == '2':
                                        cont_2da +=1
                                    elif val == '3':
                                        cont_3ra +=1
                                    elif val == '4':
                                        cont_4ta +=1
                                    elif val == '5':
                                        cont_5ta +=1
                                    elif val == '6':
                                        cont_6ta +=1
                                
                                    #print(f'No cumple: {linea}')
                            
                            # Agregar un nuevo diccionario a la lista de datos
                            datos.append({'Matricula': matricula, 'Nombre': Nombre, 'Carrera': Carrera,'Mats en 1ra': cont_1ra,'Mats en 2da': cont_2da,'Mats en 3ra': cont_3ra,'Mats en 4ta': cont_4ta,'Mats en 5ta': cont_5ta,'Mats en 6ta': cont_6ta})
        elif '420' in name:
            if os.path.exists(archivo):
                with open(archivo, 'r', encoding='utf-8') as file:
                    data = file.read()
                for i, line in enumerate(data.splitlines()):
                    if re.match(r'^\s+\d', line):
                        if 'UNIVERSIDAD' in line:
                            continue
                        if all(char.isdigit() for char in line[10:17]):
                            #print("Posicion de la linea:",i+1)
                            posicion_420.append(i)

                for i, line in enumerate(data.splitlines()):
                    if i in posicion_420:
                            matricula = line[10:17]
                            Nombre = line[19:]
                            Carrera = Carr
                            cont_1ra = 0
                            cont_2da = 0
                            cont_3ra = 0
                            cont_4ta = 0
                            cont_5ta = 0
                            cont_6ta = 0

                            proxima_posicion = None

                            for valor in posicion_420:
                                if valor > i:
                                    proxima_posicion = valor
                                    break
                            
                            if proxima_posicion is not None:
                                sig_lineas = data.splitlines()[i:proxima_posicion]
                            else:
                                sig_lineas = data.splitlines()[i:]
                                #print("conjunto vacio")                           
                            
                            for linea in sig_lineas:
                                if  linea[7:8].isdigit():
                                    val = linea[80:81]
                                    #print("Valor",val)
                                    k = -1
                                    while k >= -len(val) and val[k] == ' ':
                                        k -= 1
                                    
                                    if k >= -len(val):
                                        val = val[k]
                                    else:
                                        val = ''

                                    if val == '1':
                                        cont_1ra +=1
                                    elif val == '2':
                                        cont_2da +=1
                                    elif val == '3':
                                        cont_3ra +=1
                                    elif val == '4':
                                        cont_4ta +=1
                                    elif val == '5':
                                        cont_5ta +=1
                                    elif val == '6':
                                        cont_6ta +=1
                            # Agregar un nuevo diccionario a la lista de datos
                            datos_420.append({'Matricula': matricula, 'Nombre': Nombre, 'Carrera': Carrera,'Mats en 1ra': cont_1ra,'Mats en 2da': cont_2da,'Mats en 3ra': cont_3ra,'Mats en 4ta': cont_4ta,'Mats en 5ta': cont_5ta,'Mats en 6ta': cont_6ta})
        elif '430' in name:
            if os.path.exists(archivo):
                with open(archivo, 'r', encoding='utf-8') as file:
                    data = file.read()
                for i, line in enumerate(data.splitlines()):
                    if re.match(r'^\s+\d', line):
                        if 'UNIVERSIDAD' in line:
                            continue
                        if all(char.isdigit() for char in line[10:17]):
                            #print("Posicion de la linea:",i+1)
                            posicion_430.append(i)
                    
                for i, line in enumerate(data.splitlines()):
                        if i in posicion_430:
                            matricula = line[10:17]
                            Nombre = line[19:]
                            Carrera = Carr
                            cont_1ra = 0
                            cont_2da = 0
                            cont_3ra = 0
                            cont_4ta = 0
                            cont_5ta = 0
                            cont_6ta = 0

                            proxima_posicion = None
                            
                            for valor in posicion_430:
                                if valor > i:
                                    proxima_posicion = valor
                                    break
                            
                            if proxima_posicion is not None:
                                sig_lineas = data.splitlines()[i:proxima_posicion]
                            else:
                                sig_lineas = data.splitlines()[i:]


                        
                            
                            for linea in sig_lineas:
                                if  linea[7:8].isdigit():
                                        val = linea[80:81]
                                        
                                        k = -1
                                        while k >= -len(val) and val[k] == ' ':
                                            k -= 1
                                        
                                        if k >= -len(val):
                                            val = val[k]
                                        else:
                                            val = ''
                                    
                                        if val == '1':
                                            cont_1ra +=1
                                        elif val == '2':
                                            cont_2da +=1
                                        elif val == '3':
                                            cont_3ra +=1
                                        elif val == '4':
                                            cont_4ta +=1
                                        elif val == '5':
                                            cont_5ta +=1
                                        elif val == '6':
                                            cont_6ta +=1
                            # Agregar un nuevo diccionario a la lista de datos
                            datos_430.append({'Matricula': matricula, 'Nombre': Nombre, 'Carrera': Carrera,'Mats en 1ra': cont_1ra,'Mats en 2da': cont_2da,'Mats en 3ra': cont_3ra,'Mats en 4ta': cont_4ta,'Mats en 5ta': cont_5ta,'Mats en 6ta': cont_6ta})
        elif '440' in name:
            if os.path.exists(archivo):
                with open(archivo, 'r', encoding='utf-8') as file:
                    data = file.read()
                for i, line in enumerate(data.splitlines()):
                    if re.match(r'^\s+\d', line):
                        if 'UNIVERSIDAD' in line:
                            continue
                        if all(char.isdigit() for char in line[10:17]):
                            #print("Posicion de la linea:",i+1)
                            posicion_440.append(i)
                            
                for i, line in enumerate(data.splitlines()):
                    if i in posicion_440:
                            matricula = line[10:17]
                            Nombre = line[19:]
                            Carrera = Carr
                            cont_1ra = 0
                            cont_2da = 0
                            cont_3ra = 0
                            cont_4ta = 0
                            cont_5ta = 0
                            cont_6ta = 0

                            proxima_posicion = None
                            #print(line)
                            for valor in posicion_440:
                                if valor > i:
                                    proxima_posicion = valor
                                    break
                            
                            if proxima_posicion is not None:
                                sig_lineas = data.splitlines()[i:proxima_posicion]
                            else:
                                sig_lineas = data.splitlines()[i:]
                            
                            
                            for linea in sig_lineas:
                                

                                if  linea[7:8].isdigit():
                                    
                                        val = linea[80:81]
                                        
                                        k = -1
                                        while k >= -len(val) and val[k] == ' ':
                                            k -= 1
                                        
                                        if k >= -len(val):
                                            val = val[k]
                                        else:
                                            val = ''
                                        """
                                        if val:
                                            #print(f'Calificacion de materia:{val}')
                                            
                                        else:
                                            #print(f'La materia esta en blanco: NAN')
                                        """


                                        if val == '1':
                                            cont_1ra +=1
                                        elif val == '2':
                                            cont_2da +=1
                                        elif val == '3':
                                            cont_3ra +=1
                                        elif val == '4':
                                            cont_4ta +=1
                                        elif val == '5':
                                            cont_5ta +=1
                                        elif val == '6':
                                            cont_6ta +=1
                            # Agregar un nuevo diccionario a la lista de datos
                            datos_440.append({'Matricula': matricula, 'Nombre': Nombre, 'Carrera': Carrera,'Mats en 1ra': cont_1ra,'Mats en 2da': cont_2da,'Mats en 3ra': cont_3ra,'Mats en 4ta': cont_4ta,'Mats en 5ta': cont_5ta,'Mats en 6ta': cont_6ta})
        posicion.clear()
        posicion_420.clear()
        posicion_430.clear()
        posicion_440.clear()

    #cAMBIAMOS
    
    # Crear un DataFrame a partir de la lista de datos
    df = pd.DataFrame(datos)
    df_2 = pd.DataFrame(datos_420)
    df_3 = pd.DataFrame(datos_430)
    df_4 = pd.DataFrame(datos_440)
   

    df['Total de materias'] = df.loc[:, 'Mats en 1ra':'Mats en 6ta'].sum(axis=1)
    df_2['Total de materias'] = df_2.loc[:,'Mats en 1ra':'Mats en 6ta'].sum(axis=1)
    df_3['Total de materias'] = df_3.loc[:,'Mats en 1ra':'Mats en 6ta'].sum(axis=1)
    df_4['Total de materias'] = df_4.loc[:,'Mats en 1ra':'Mats en 6ta'].sum(axis=1)


    total_row = df.loc[:, 'Mats en 1ra':].sum().to_frame().T
    total_row_2 = df_2.loc[:, 'Mats en 1ra':].sum().to_frame().T
    total_row_3 = df_3.loc[:, 'Mats en 1ra':].sum().to_frame().T
    total_row_4 = df_4.loc[:, 'Mats en 1ra':].sum().to_frame().T

    total_row['Nombre'] = 'Total'
    total_row_2['Nombre'] = 'Total'
    total_row_3['Nombre'] = 'Total'
    total_row_4['Nombre'] = 'Total'

    filas_en_blanco = pd.DataFrame([[''] * len(df.columns) for _ in range(2)], columns=df.columns)
    filas_en_blanco_2 = pd.DataFrame([[''] * len(df_2.columns) for _ in range(2)], columns=df_2.columns)
    filas_en_blanco_3 = pd.DataFrame([[''] * len(df_3.columns) for _ in range(2)], columns=df_3.columns)
    filas_en_blanco_4 = pd.DataFrame([[''] * len(df_4.columns) for _ in range(2)], columns=df_4.columns)


    df = pd.concat([df,filas_en_blanco,total_row], ignore_index=True)
    df_2 = pd.concat([df_2,filas_en_blanco_2,total_row_2], ignore_index=True)
    df_3 = pd.concat([df_3,filas_en_blanco_3,total_row_3], ignore_index=True)
    df_4 = pd.concat([df_4,filas_en_blanco_4,total_row_4], ignore_index=True)

    ### Imprimimos el DataFrame resultante
    #print(df)
    #print(df_2)
    #print(df_3)
    #print(df_4)
    dfs =[df,df_2,df_3,df_4]
    CrearExcelPlan(dfs)
    

def CrearExcelPlan(dfs):
    
    wb = Workbook()
    print("Iniciando...",nombreArchivo)
    wb.save(nombreArchivo)

    
    for i, df in enumerate(dfs):
        print("Valor de i:",i)
        if i == 0:
            sheet = wb.create_sheet(title=f'Plan 401')

            sheet.column_dimensions["A"].width = 10
            sheet.column_dimensions["B"].width = 50
            sheet.column_dimensions["C"].width = 40
            sheet.column_dimensions["D"].width = 11
            sheet.column_dimensions["E"].width = 11
            sheet.column_dimensions["F"].width = 11
            sheet.column_dimensions["G"].width = 11
            sheet.column_dimensions["H"].width = 11
            sheet.column_dimensions["I"].width = 11
            sheet.column_dimensions["J"].width = 17
        elif i == 1:
            sheet = wb.create_sheet(title=f'Plan 420')

            sheet.column_dimensions["A"].width = 10
            sheet.column_dimensions["B"].width = 50
            sheet.column_dimensions["C"].width = 40
            sheet.column_dimensions["D"].width = 11
            sheet.column_dimensions["E"].width = 11
            sheet.column_dimensions["F"].width = 11
            sheet.column_dimensions["G"].width = 11
            sheet.column_dimensions["H"].width = 11
            sheet.column_dimensions["I"].width = 11
            sheet.column_dimensions["J"].width = 17
        elif i == 2:
            sheet = wb.create_sheet(title=f'Plan 430')

            sheet.column_dimensions["A"].width = 10
            sheet.column_dimensions["B"].width = 50
            sheet.column_dimensions["C"].width = 40
            sheet.column_dimensions["D"].width = 11
            sheet.column_dimensions["E"].width = 11
            sheet.column_dimensions["F"].width = 11
            sheet.column_dimensions["G"].width = 11
            sheet.column_dimensions["H"].width = 11
            sheet.column_dimensions["I"].width = 11
            sheet.column_dimensions["J"].width = 17

        elif i == 3:
            sheet = wb.create_sheet(title=f'Plan 440')

        
            sheet.column_dimensions["A"].width = 10
            sheet.column_dimensions["B"].width = 50
            sheet.column_dimensions["C"].width = 40
            sheet.column_dimensions["D"].width = 11
            sheet.column_dimensions["E"].width = 11
            sheet.column_dimensions["F"].width = 11
            sheet.column_dimensions["G"].width = 11
            sheet.column_dimensions["H"].width = 11
            sheet.column_dimensions["I"].width = 11
            sheet.column_dimensions["J"].width = 17


        # Insertar encabezado (puedes personalizarlo)
        encabezado = ["UNIVERSIDAD AUTONOMA DE NUEVO LEON",
        "FACULTAD DE CIENCIAS FÍSICO MATEMÁTICAS",
        "HORARIO ALUMNOS - TOTAL DE ALUMNOS: 771",
        "PERIODO: ENERO-JUNIO 2023",
        "PLAN DE ESTUDIO: 420 Mod. Edu V2 / Mod. Acad. V3, "]
        for j, valor in enumerate(encabezado, start=1):
            sheet.cell(row=j, column=1, value=valor)


        for row in dataframe_to_rows(df,index=False,header=True):
            sheet.append(row)

    if 'Sheet' in wb.sheetnames:
        wb.remove(wb['Sheet'])
    wb.save(nombreArchivo)
    print("Terminado")

def llamarFuncionContador(archivos,rutaGuardado,nombreExcel):
    global nombreArchivo 
    try:
        print("archivos:", archivos)
        if archivos == "":
            messagebox.showinfo(message = "Por favor, elija los archivos.", title = "Aviso")
            return
    except:
        messagebox.showinfo(message = "Por favor, elija los archivos.", title = "Aviso")
        return
    try:
        print("ruta", rutaGuardado)
        if rutaGuardado == "":
            messagebox.showinfo(message = "Por favor, elija la ruta a guardar.", title = "Aviso")
            return
    except:
        messagebox.showinfo(message = "Por favor, elija la ruta a guardar.", title = "Aviso")
        return
    
    if str(nombreExcel) == "":
        messagebox.showinfo(message = "Por favor, ingrese un nombre para el archivo.", title = "Aviso")
        return
    else:
        nombreArchivo= str(rutaGuardado)+"/"+str(nombreExcel) + ".xlsx"
        if path.exists(nombreArchivo) == True:
            messagebox.showinfo(message = "Ya existe un archivo con ese nombre, ingrese uno distinto.", title = "Aviso")
            return
        else:
            
                CrearArchivo(archivos,nombreExcel)
                messagebox.showinfo(message = "           Excel creado", title = "Aviso",  )
                print(nombreArchivo)





