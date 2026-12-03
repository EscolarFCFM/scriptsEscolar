import time
from tkinter.filedialog import askopenfilename
import easygui
import pandas as pd
import copy



f = "C:/Users/DELL/Desktop/Archivos/CargaHorarios Ene 2023/ReporteHorarios.xls"

#Version grafica
easygui.msgbox("Ingrese la ubicacion del Archivo de Excel", title="Seleccion de Archivo", 
ok_button="Listo")
time.sleep(1)
path = askopenfilename()


#LU = 'LUNES'
df = pd.read_excel(f, index_col=None, skiprows=7)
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


df.drop(['ESTATUS','REGISTRO FECHA Y HORA','Frec. Mat.','NIVEL DE GRUPO', 'Index'], inplace=True, axis=1)
df = df.reindex(columns=['PLAN','GPO','MODALIDAD','NO. EMPLEADO','AULA','FREC', 'HORARIO','SEM','CVE. MAT.','MATERIA','MAESTRO'])
df = df.to_excel('Horario Formato.xlsx', index=False)




print("Generado")
