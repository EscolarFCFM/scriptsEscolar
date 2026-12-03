import time
from tkinter.filedialog import askopenfilename, asksaveasfilename
import easygui
import pandas as pd
import copy

# Mostrar mensaje inicial
easygui.msgbox("Ingrese la ubicacion del Archivo de Excel", title="Seleccion de Archivo", ok_button="Listo")
time.sleep(1)

# Selección del archivo de entrada
path = askopenfilename()

df = pd.read_excel(path, index_col=None, skiprows=7)
df = df.dropna(axis=0)
lGpo = list(df['GPO'])
index = 0
Lindex = []
for i in range(len(lGpo)):
    index = i + 1
    Lindex.append(index)
df.insert(loc=2, column='Index', value=Lindex)

# Reemplazo de valores en la columna 'FREC'
df['FREC'] = df['FREC'].str.replace('LU', 'LUNES')
df['FREC'] = df['FREC'].str.replace('MA', 'MARTES')
df['FREC'] = df['FREC'].str.replace('MI', 'MIÉRCOLES')
df['FREC'] = df['FREC'].str.replace('JU', 'JUEVES')
df['FREC'] = df['FREC'].str.replace('VI', 'VIERNES')
df['FREC'] = df['FREC'].str.replace('SA', 'SÁBADO')
df['FREC'] = df['FREC'].str.replace('L-V', 'LUNES,MARTES,MIERCOLES,JUEVES,VIERNES')

# Dividir los elementos en las columnas de 'FREC' y 'HORARIO'
df.FREC = df.FREC.str.split(',| y ')
df.HORARIO = df.HORARIO.str.split(', ')

# Ajustar horarios para coincidir con la frecuencia
lFrec = list(df['FREC'])
lHor = list(df['HORARIO'])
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

# Convertir horarios a formato de bloques
lHor = list(df['HORARIO'])
lTVal = []
DirHor = {'0700': 'M1', '0730': 'M2', '0800': 'M3', '0830': 'M4', '0900': 'M5', '0930': 'M6', '1000': 'M7', '1030': 'M8', '1100': 'M9', '1130': 'M10', '1200': 'V1', '1230': 'V2', '1300': 'V3', '1330': 'V4', '1400': 'V5',
          '1430': 'V6', '1500': 'V7', '1530': 'V8', '1600': 'V9', '1630': 'V10', '1700': 'V11', '1730': 'V12', '1800': 'N1', '1830': 'N2', '1900': 'N3', '1930': 'N4', '2000': 'N5', '2030': 'N6', '2100': 'N7', '2130': 'N8'}

for i in range(len(lHor)):
    for j in range(len(lHor[i])):
        if j == 0:
            x = lHor[i][j]
        else:
            y = lHor[i][j]
    res = dict([(key, val) for key, val in DirHor.items() if x <= key < y])
    lVal = list(res.values())
    lTVal.append(lVal)

df['HORARIO'] = lTVal

# Expandir los horarios en columnas separadas
df[['S1', 'S2', 'S3', 'S4', 'S5', 'S6', 'S7', 'S8', 'S9', 'S10']] = pd.DataFrame(df.HORARIO.tolist(), index=df.index)
df.drop(['HORARIO', 'ESTATUS', 'REGISTRO FECHA Y HORA', 'Frec. Mat.', 'NIVEL DE GRUPO'], inplace=True, axis=1)
df = df.reindex(columns=['PLAN', 'Index', 'CVE. MAT.', 'GPO', 'MODALIDAD', 'NO. EMPLEADO', 'AULA', 'FREC', 'S1', 'S2', 'S3', 'S4', 'S5', 'S6', 'S7', 'S8', 'S9', 'S10', 'S11', 'S12', 'S13', 'SEM', 'GPO', 'MATERIA', 'MAESTRO'])

# Solicitar ubicación de guardado del archivo
output_path = asksaveasfilename(defaultextension='.xlsx', filetypes=[("Archivos de Excel", "*.xlsx")], title="Guardar archivo de Excel")

if output_path:
    df.to_excel(output_path, index=False)
    easygui.msgbox("Archivo generado correctamente", title="Éxito", ok_button="Aceptar")
    print("Archivo guardado en:", output_path)
else:
    easygui.msgbox("Operación cancelada", title="Cancelado", ok_button="Aceptar")
