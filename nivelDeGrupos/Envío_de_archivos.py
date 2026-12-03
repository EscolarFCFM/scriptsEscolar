import os, time
import tkinter as tk
from openpyxl import load_workbook
from tkinter import *
import fnmatch
import win32com.client as win32
import unicodedata
import string

excel = load_workbook("C:/Users/Admin/Desktop/Programa funcional/Excel Actas/Titulados 2021.xlsx")
listaColumnas = list(string.ascii_uppercase)
print(listaColumnas)
rutaActas = "C:/Users/Admin/Desktop/Programa funcional/Actas de titulación/2021"
actas = []
duplicadas = []
for sheet in excel.worksheets:
    for row in sheet.iter_rows(sheet.min_row,sheet.max_row):
        for cell in row:
            #print(cell.value)
            #column
            if str(cell.value) == 'No. ACTA':
                column = str(cell.column)
                column = listaColumnas[int(column)-1]
            
    try:
        i=2
        while i <= sheet.max_row:
            acta = sheet[str(column)+str(i)].value
            if acta not in actas:
                actas.append(acta)
            else:
                duplicadas.append(acta)
            i+=1
        
    except:
        print("no hay actas")
    
    print("saliendo de hoja \n")
                
i=0
nuevaActas = []
for acta in actas:
    if acta != None:
        nuevaActas.append(acta)
print(nuevaActas, "\n", len(nuevaActas))


actasFaltan = []
actasArchivos=[]

for path, folder, file in os.walk(rutaActas):
    for nombre in file:
        if fnmatch.fnmatch(nombre, "[0-9]*.pdf"):
            actasArchivos.append(nombre)
print(actasArchivos, len(actasArchivos), "\n")

actasArchivos2=[]
for acta in actasArchivos:
    x=acta.split(".")
    actasArchivos2.append(int(x[0]))
print(actasArchivos2, len(actasArchivos2), "\n")
           

for acta in nuevaActas:
    if acta not in actasArchivos2:
        actasFaltan.append(acta)
print(actasFaltan, len(actasFaltan), "Faltan estas actas de ser escaneadas\n")

actasSobran = []
for acta in actasArchivos2:
    if acta not in nuevaActas:
        actasSobran.append(acta)
print(actasSobran, len(actasSobran), "Estas actas no están en el excel\n")

nuevaDuplicadas = []
for acta in duplicadas:
    if acta != None:
        nuevaDuplicadas.append(acta)
print(nuevaDuplicadas, len(nuevaDuplicadas), "Estas actas están duplicadas")
