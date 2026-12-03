from Generador_de_Periodo import archivo
from copiar_fuera_programa import copiar_datos
import tkinter as tk
from tkinter import filedialog,messagebox
import pandas as pd
import os 

def copiar_datos():
    carpeta = "./Fuera/"

    archivos = os.listdir(carpeta)

    dataframes = []

    for archivo in archivos:
        if archivo.endswith('.xlsx'):
            ruta_completa = os.path.join(carpeta, archivo)
            df = pd.read_excel(ruta_completa)
            dataframes.append(df)


    columnas_iguales = all(set(df.columns) == set(dataframes[0].columns) for df in dataframes)

    if columnas_iguales:
        # Concatenar los DataFrames
        df_resultado = pd.concat(dataframes, ignore_index=True)

        # Guardar el DataFrame resultante en un archivo de Excel
        df_resultado.to_excel('Archivo_Fuera_Programa.xlsx', index=False)
        print("Datos copiados exitosamente a resultado.xlsx")
    else:
        print("Los archivos no tienen las mismas columnas.") #1532929


def open_files():
    file_paths = filedialog.askopenfilenames(filetypes=[('Text Files', '*.txt')])
    for file_path in file_paths:
        print(f"Archivo seleccionado: {file_path}")
        process_file(file_path)
    #Unir_datos()

def process_file(file_path):
    archivo(file_path)
    messagebox.showinfo("AVISO","Archivo Generado Correctamente")

def Unir_datos():
    copiar_datos()
    messagebox.showinfo("AVISO","Archivo con todos los periodos generado correctamente")


    
ventana = tk.Tk()
ventana.geometry("400x150")
ventana.title("Generador de archivos")

# Crear un botón para buscar archivos
buscar_button = tk.Button(ventana, text="Seleccionar Archivos",command=open_files)
buscar_button.pack(pady=30)


ventana.mainloop()