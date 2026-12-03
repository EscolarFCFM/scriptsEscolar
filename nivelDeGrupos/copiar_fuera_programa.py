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
        print("Los archivos no tienen las mismas columnas.")



    