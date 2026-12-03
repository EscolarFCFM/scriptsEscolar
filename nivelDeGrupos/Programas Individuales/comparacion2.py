import pandas as pd
from tkinter import filedialog
from tkinter import Tk
import difflib

def cargar_archivo():
    root = Tk()
    root.withdraw()  # Ocultar ventana principal
    archivo = filedialog.askopenfilename(title="Seleccionar archivo", filetypes=[("Archivos de Excel", "*.xlsx;*.xls")])
    return archivo

def comparar_registros(fila1, fila2):
    errores = []
    for campo in ['Grupo', 'Horario_Frecuencia', 'Días', 'Aula', 'Plan']:
        if fila1[campo] != fila2[campo]:
            errores.append(f"{campo} no concuerda")
    return errores

def main():
    # Cargar archivos
    archivo_hoja1 = cargar_archivo()
    archivo_hoja2 = cargar_archivo()

    # Leer archivos
    hoja1 = pd.read_excel(archivo_hoja1, header=None).iloc[:, :7]
    hoja2 = pd.read_excel(archivo_hoja2, header=None).iloc[:, :7]

    # Nombrar columnas
    hoja1.columns = ['Clave', 'Nombre', 'Grupo', 'Horario_Frecuencia', 'Días', 'Aula', 'Plan']
    hoja2.columns = ['Clave', 'Nombre', 'Grupo', 'Horario_Frecuencia', 'Días', 'Aula', 'Plan']

    # Lista para almacenar diferencias
    diferencias = []

    # Comparar registros de Hoja 1 contra Hoja 2
    for index1, fila1 in hoja1.iterrows():
        filas_similares = hoja2[hoja2['Clave'] == fila1['Clave']]
        if filas_similares.empty:
            diferencias.append({
                'Hoja': 'Hoja 1',
                'Línea': index1 + 1,
                'Diferencia': fila1.to_dict(),
                'Error': 'No existe en Hoja 2'
            })
        else:
            errores = comparar_registros(fila1, filas_similares.iloc[0])
            if errores:
                diferencias.append({
                    'Hoja': 'Hoja 1',
                    'Línea': index1 + 1,
                    'Diferencia': fila1.to_dict(),
                    'Error': ', '.join(errores)
                })

    # Comparar registros de Hoja 2 contra Hoja 1
    for index2, fila2 in hoja2.iterrows():
        filas_similares = hoja1[hoja1['Clave'] == fila2['Clave']]
        if filas_similares.empty:
            diferencias.append({
                'Hoja': 'Hoja 2',
                'Línea': index2 + 1,
                'Diferencia': fila2.to_dict(),
                'Error': 'No existe en Hoja 1'
            })
        else:
            errores = comparar_registros(filas_similares.iloc[0], fila2)
            if errores:
                diferencias.append({
                    'Hoja': 'Hoja 2',
                    'Línea': index2 + 1,
                    'Diferencia': fila2.to_dict(),
                    'Error': ', '.join(errores)
                })

    # Guardar diferencias en un archivo Excel
    diferencias_df = pd.DataFrame(diferencias)
    if not diferencias_df.empty:
        output_file = filedialog.asksaveasfilename(defaultextension='.xlsx', filetypes=[("Archivos de Excel", "*.xlsx")])
        diferencias_df.to_excel(output_file, index=False)
        print(f"Proceso completado. El archivo con las diferencias ha sido guardado en: {output_file}")
    else:
        print("No se encontraron diferencias entre las hojas.")

if __name__ == "__main__":
    main()
