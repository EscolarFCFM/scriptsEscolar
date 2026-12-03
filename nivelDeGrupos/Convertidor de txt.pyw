import pandas as pd

def seleccionar_archivo(archivos):
    print("Selecciona el archivo que deseas analizar:")
    for idx, archivo in enumerate(archivos):
        print(f"{idx + 1}. {archivo}")
    opcion = int(input("Ingresa el número del archivo a analizar: "))
    return archivos[opcion - 1]

def verificar_claves_materias(archivo_usuario, archivo_comparacion, columna_clave_usuario, columna_clave_comparacion, output_file):
    # Leer el archivo proporcionado por el usuario
    df_usuario = pd.read_excel(archivo_usuario)

    # Leer el archivo de comparación
    df_comparacion = pd.read_excel(archivo_comparacion)

    # Filtrar las coincidencias
    coincidencias = df_usuario[df_usuario[columna_clave_usuario].isin(df_comparacion[columna_clave_comparacion])]

    # Guardar las coincidencias en un nuevo archivo Excel
    coincidencias.to_excel(output_file, index=False)
    print(f"Las coincidencias se han guardado en {output_file}")

# Lista de archivos disponibles para seleccionar
archivos = [
    'Planes LM.xlsx',
    'archivo2.xlsx',
    'archivo3.xlsx',
    'archivo4.xlsx',
    'archivo5.xlsx',
    'archivo6.xlsx'
]

# Seleccionar archivo del usuario y archivo de comparación
archivo_usuario = seleccionar_archivo(archivos)
archivo_comparacion = seleccionar_archivo(archivos)

# Especificar las columnas de clave de materia
columna_clave_usuario = 'Cve.'  # Columna clave en el archivo del usuario
columna_clave_comparacion = 'Cve.'  # Columna clave en el archivo de comparación

# Ejecutar la verificación y guardar el resultado
verificar_claves_materias(archivo_usuario, archivo_comparacion, columna_clave_usuario, columna_clave_comparacion, 'coincidencias.xlsx')
