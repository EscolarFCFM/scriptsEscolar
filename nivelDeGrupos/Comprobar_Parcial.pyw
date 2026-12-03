import pandas as pd
import tkinter as tk
from tkinter import filedialog, messagebox

# Carreras válidas
carreras_validas = ['LM', 'LF', 'LCC', 'LA', 'LMAD', 'LSTI', 'FOGU', 'EXT']

# Función para realizar la verificación y guardar resultados
def verificar_archivos():
    try:
        # Leer archivos de parciales y horarios
        df_parciales = pd.read_excel(archivo_parciales.get())
        df_horarios = pd.read_excel(archivo_horarios.get())
        
        # Crear un diccionario para almacenar resultados por carrera
        resultados_por_carrera = {carrera: [] for carrera in carreras_validas}
 
        # Realizar la verificación
        for index, row in df_parciales.iterrows():
            cve = row['Cve']
            grupo = row['Grupo']
            no = str(row['No'])  # Convertir a cadena para búsqueda
            
            # Buscar coincidencias en el archivo de horarios
            match = df_horarios[(df_horarios['Cve'] == cve) &
                                (df_horarios['Grupo'] == grupo) &
                                (df_horarios['No'].astype(str).str.contains(no))]  # Comparar como cadenas
            
            # Añadir resultados a la lista de resultados
            if not match.empty:
                carrera = match.iloc[0]['Carrera']  # Obtener la carrera de la primera coincidencia
                if carrera in carreras_validas:
                    resultados_por_carrera[carrera].append({**row.to_dict(), 'Encontrado': 'Sí'})
            else:
                # Si no se encontró coincidencia, registrar el resultado como 'No' en la carrera correspondiente
                if carrera in carreras_validas:
                    resultados_por_carrera[carrera].append({**row.to_dict(), 'Encontrado': 'No'})

        # Crear el archivo de resultados
        with pd.ExcelWriter(archivo_salida.get()) as writer:
            for carrera, data in resultados_por_carrera.items():
                df_resultados = pd.DataFrame(data)
                df_resultados.to_excel(writer, sheet_name=carrera, index=False)
        
        messagebox.showinfo("Proceso Completado", "Los resultados se han guardado correctamente.")
    except Exception as e:
        messagebox.showerror("Error", f"Ha ocurrido un error: {e}")

# Funciones para seleccionar archivos
def seleccionar_archivo_parciales():
    archivo = filedialog.askopenfilename(title="Selecciona el archivo de parciales", filetypes=[("Archivos Excel", "*.xlsx")])
    archivo_parciales.set(archivo)

def seleccionar_archivo_horarios():
    archivo = filedialog.askopenfilename(title="Selecciona el archivo de horarios", filetypes=[("Archivos Excel", "*.xlsx")])
    archivo_horarios.set(archivo)

def seleccionar_archivo_salida():
    archivo = filedialog.asksaveasfilename(defaultextension=".xlsx", title="Guardar archivo de resultados", filetypes=[("Archivos Excel", "*.xlsx")])
    archivo_salida.set(archivo)

# Configuración de la interfaz gráfica
root = tk.Tk()
root.title("Verificación de Parciales")

#Icono de la ventana principal
root.iconbitmap('C:\\Users\\DELL\\Desktop\\Programas Alex\\Menu Principal\\img_M\\uanl_logo_7Wl_icon.ico')
#  Obtenemos el largo y  ancho de la pantalla
wtotal = root.winfo_screenwidth()
htotal = root.winfo_screenheight()
#  Guardamos el largo y alto de la ventana
wventana = 570
hventana = 300

#  image_path = PhotoImage(file= r"C:\Users\DELL\Desktop\Programas Alex\Menu Principal\img_M\fondo.png")

#  Aplicamos la siguiente formula para calcular donde debería posicionarse
pwidth = round(wtotal/2-wventana/2)
pheight = round(htotal/2-hventana/2)

#  Se lo aplicamos a la geometría de la ventana
root.geometry(str(wventana)+"x"+str(hventana)+"+"+str(pwidth)+"+"+str(pheight))

# Variables para almacenar las rutas de los archivos
archivo_parciales = tk.StringVar()
archivo_horarios = tk.StringVar()
archivo_salida = tk.StringVar()

# Etiquetas y botones para seleccionar archivos
tk.Label(root, text="Archivo de Parciales:").grid(row=0, column=0, padx=10, pady=10, sticky="e")
tk.Entry(root, textvariable=archivo_parciales, width=50).grid(row=0, column=1, padx=10, pady=10)
tk.Button(root, text="Seleccionar", command=seleccionar_archivo_parciales).grid(row=0, column=2, padx=10, pady=10)

tk.Label(root, text="Archivo de Horarios:").grid(row=1, column=0, padx=10, pady=10, sticky="e")
tk.Entry(root, textvariable=archivo_horarios, width=50).grid(row=1, column=1, padx=10, pady=10)
tk.Button(root, text="Seleccionar", command=seleccionar_archivo_horarios).grid(row=1, column=2, padx=10, pady=10)

tk.Label(root, text="Archivo de Resultados:").grid(row=2, column=0, padx=10, pady=10, sticky="e")
tk.Entry(root, textvariable=archivo_salida, width=50).grid(row=2, column=1, padx=10, pady=10)
tk.Button(root, text="Guardar como", command=seleccionar_archivo_salida).grid(row=2, column=2, padx=10, pady=10)

# Botón para ejecutar la verificación
tk.Button(root, text="Verificar y Guardar Resultados", command=verificar_archivos, bg="blue", fg="white").grid(row=3, column=1, pady=20)

# Ejecutar la aplicación
root.mainloop()
