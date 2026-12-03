import time
from tkinter.filedialog import askopenfilename
import easygui
import pandas as pd
import copy



#f = r'C:\Users\DELL\Desktop\Carga de horario\ReporteHorarios.xls'

#Version grafica
easygui.msgbox("Ingrese la ubicacion del Archivo de Excel", title="Seleccion de Archivo", ok_button="Listo")
time.sleep(1)
path = askopenfilename()

#LU = 'LUNES'
df = pd.read_excel(path, index_col=None, skiprows=7)
df = df.dropna(axis=0)
lGpo = list(df['GPO'])
index = 0
Lindex = []
for i in range(len(lGpo)):
    index = i + 1
    Lindex.append(index)
df.insert(loc=2, column='Index',value=Lindex)
# df = df.replace({'FREC': 'LU', 'FREC': 'MA', 'FREC': 'MI', 'FREC': 'JU', 'FREC': 'VI', 'FREC': 'SA'}, {
#                'FREC': 'LUNES', 'FREC': 'MARTES', 'FREC': 'MIERCOLES', 'FREC': 'JUEVES', 'FREC': 'VIERNES', 'FREC': 'SABADO'}, regex=True)
# Se reemplazan los valores de los dias en la frecuencia
df['FREC'] = df['FREC'].str.replace('LU', 'LUNES')
df['FREC'] = df['FREC'].str.replace('MA', 'MARTES')
df['FREC'] = df['FREC'].str.replace('MI', 'MIÉRCOLES')
df['FREC'] = df['FREC'].str.replace('JU', 'JUEVES')
df['FREC'] = df['FREC'].str.replace('VI', 'VIERNES')
df['FREC'] = df['FREC'].str.replace('SA', 'SÁBADO')
df['FREC'] = df['FREC'].str.replace('L-V', 'LUNES,MARTES,MIERCOLES,JUEVES,VIERNES')
# Se dividen los elementos en las columnas de la freuencia y el horario
df.FREC = df.FREC.str.split(',| y ')
df.HORARIO = df.HORARIO.str.split(', ')
# Se crean listas para trabajar con los elementos de las columnas
lFrec = list(df['FREC'])
lHor = list(df['HORARIO'])
# ciclo que agrega mas elementos por fila en la columna de los horarios para que
# coincida con la cantidad de elementos en la columna de la frecuencia y poder
# hacer explode de ambas columnas
for i in range(len(lFrec)):
    if len(lFrec[i]) > 1:
        if len(lHor[i]) == 1:
            tamlist = len(lFrec[i]) - 1
            temp = list(lHor[i])
            for j in range(tamlist):
                lHor[i].extend(temp)
df['HORARIO'] = lHor
df = df.explode(['FREC', 'HORARIO'])
df['HORARIO'] = df['HORARIO'].str.replace(':', '')
df['MODALIDAD'] = df['MODALIDAD'].str.strip()
df.HORARIO = df.HORARIO.str.split('-')
lHor = list(df['HORARIO'])
lTVal = []
DirHor = {'0700': 'M1', '0730': 'M2', '0800': 'M3', '0830': 'M4', '0900': 'M5', '0930': 'M6', '1000': 'M7', '1030': 'M8', '1100': 'M9', '1130': 'M10', '1200': 'V1', '1230': 'V2', '1300': 'V3', '1330': 'V4', '1400': 'V5',
          '1430': 'V6', '1500': 'V7', '1530': 'V8', '1600': 'V9', '1630': 'V10', '1700': 'V11', '1730': 'V12', '1800': 'N1', '1830': 'N2', '1900': 'N3', '1930': 'N4', '2000': 'N5', '2030': 'N6', '2100': 'N7', '2130': 'N8'}
# Ciclo para sacar el rango de los horarios y reemplazarlo con los valores
# de la nomenclatura del horario en siase
for i in range(len(lHor)):
    for j in range(len(lHor[i])):
        if j == 0:
            x = lHor[i][j]
        else:
            y = lHor[i][j]
    res = dict([(key, val) for key, val in DirHor.items() if x <= key < y])
    lVal = list(res.values())
    lTVal.append(lVal)
#Se reemplazan los valores de la columna, se dispersan los valores por columnas y se
#borran las columnas que no se van a usar
df['HORARIO'] = lTVal
print(len(pd.DataFrame(df['HORARIO'].tolist(), index=df.index)))
print(df.HORARIO)

df[['S1','S2','S3','S4', 'S5', 'S6', 'S7', 'S8', 'S9', 'S10']] = pd.DataFrame(df.HORARIO.tolist(),index = df.index)
df.drop(['HORARIO','ESTATUS','REGISTRO FECHA Y HORA','Frec. Mat.','NIVEL DE GRUPO'], inplace=True, axis=1)
df = df.reindex(columns=['PLAN','Index','CVE. MAT.','GPO','MODALIDAD','NO. EMPLEADO','AULA','FREC','S1', 'S2', 'S3', 'S4', 'S5', 'S6', 'S7', 'S8', 'S9', 'S10', 'S11','S12','S13','SEM','GPO','MATERIA','MAESTRO'])
df = df.to_excel('Horario Para Carga AQUI.xlsx', index=False)

#print(len(['S1', 'S2', 'S3', 'S4', 'S5', 'S6', 'S7', 'S8', 'S9']))
easygui.msgbox("Archivo Generado", title="Generado", ok_button="Listo")
print("Generado")

