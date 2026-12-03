
from CrearExcel import *
import tkinter
import tkinter.filedialog as fd
from tkinter import ttk, messagebox
from os import path

def elegirArchivos():
    global archivos
    global filename
    if menu.get() == "Mod1/Plan 401" or menu.get() == "Mod2/Plan 420" or menu.get() == "Mod4/Plan 430" or menu.get() == "Mod5/Plan 440" or menu.get() == "Todos los planes":
        archivos = fd.askopenfilename(parent=ventana, title="Elija los archivos")
        name = path.basename(archivos)
        mostrarArchivos["text"] = name
    else:
        textoArchivos = ""
        archivos = fd.askopenfilenames(parent=ventana, title="Elija los archivos")
        cont = 1
        for archivo in archivos:
            nombreArch = archivo.split("/")
            textoArchivos = textoArchivos + str(nombreArch[-1])
            if cont < len(archivos):
                textoArchivos = textoArchivos + " / "
                cont += 1
        mostrarArchivos["text"] = str(textoArchivos)
        return archivos

def rutaGuardar():
    global rutaGuardado
    rutaGuardado = fd.askdirectory()
    print(rutaGuardado)

def parametrosExcel():
    try:
        print("archivos:", archivos)
        if archivos == "":
            messagebox.showinfo(message="Por favor, elija los archivos.", title="Aviso")
            return
    except:
        messagebox.showinfo(message="Por favor, elija los archivos.", title="Aviso")
        return
    try:
        print("ruta ", rutaGuardado)
        if rutaGuardado == "":
            messagebox.showinfo(message="Por favor, elija la ruta a guardar.", title="Aviso")
            return
    except:
        messagebox.showinfo(message="Por favor, elija la ruta a guardar.", title="Aviso")
        return

    if str(nombreExcel.get()) == "":
        messagebox.showinfo(message="Por favor, ingrese un nombre para el archivo.", title="Aviso")
        return

    if menu.get() == "Elija el tipo de Archivo":
        messagebox.showinfo(message="Por favor, elija una opción válida.")
        return

    nombreArchivo = str(rutaGuardado) + "/" + str(nombreExcel_var.get()) + ".xlsx"
    if path.exists(nombreArchivo):
        messagebox.showinfo(message="Ya existe un archivo con ese nombre, ingrese uno distinto.", title="Aviso")
        return

    if menu.get() == "Mod1/Plan 401":
        llamarMOD401(archivos,rutaGuardado,nombreExcel,archivo_referencia)
    elif menu.get() == "Mod2/Plan 420":
        llamarMOD420(archivos,rutaGuardado,nombreExcel,archivo_referencia)
    elif menu.get() == "Mod4/Plan 430":
        llamarMOD430(archivos,rutaGuardado,nombreExcel,archivo_referencia)
    elif menu.get() == "Mod5/Plan 440":
        llamarMOD440(archivos,rutaGuardado,nombreExcel,archivo_referencia)
    elif menu.get() == "Todos los planes":
        Todos_planes(archivos,rutaGuardado,nombreExcel,archivo_referencia)

def cerrar():
    ventana.quit()



ventana = tkinter.Tk()
ventana.title("Facultad de Ciencias Fisico Matematico")
ventana.config(background="#f5f6fa")
ventana.resizable(False, False)
altura = 350
anchura = 600

alt_pantalla = ventana.winfo_screenheight()
anch_pantalla = ventana.winfo_screenwidth()
x = int((anch_pantalla / 2) - (anchura / 2))
y = int((alt_pantalla / 2) - (altura / 2))
ventana.geometry("{}x{}+{}+{}".format(anchura, altura, x, y - 100))

etiqueta = tkinter.Label(ventana, text=" Visualizador de Materias de planes de Estudio ", bg="light grey", bd=2,
                         relief="groove", font="Arial 10")
etiqueta.pack(fill=tkinter.X)

mostrarArchivos = tkinter.Message(ventana, bg="white", relief="groove", justify="center", width=390)
mostrarArchivos.place(height=60, width=400, x=50, y=80)

botonArchivos = tkinter.Button(ventana, text="Elija los\narchivos", command=elegirArchivos, relief="groove",
                               font="Arial 11", bg="#D4D4D4")
botonArchivos.place(height=60, width=100, x=450, y=80)

etiquetaNombre = tkinter.Label(ventana, bg="#f8f9fa", text="Ingrese el nombre del Excel a crear", font="arial 12")
etiquetaNombre.place(height=30, width=300, x=150, y=170)

botonExcel = tkinter.Button(ventana, text="Inciciar",  relief="groove", font="Arial 12", justify="center", bg="#D4D4D4",command=parametrosExcel)
botonExcel.place(height=50, width=110, x=245, y=260)

nombreExcel_var=tkinter.StringVar()
nombreExcel = tkinter.Entry(ventana, bg="white", relief="groove", font="arial 10", justify="center",textvariable=nombreExcel_var)
nombreExcel.place(height=40, width=350, x=100, y=205)

botonRuta = tkinter.Button(ventana, text="Ruta a\nguardar", command=rutaGuardar, relief="groove", font="arial 8",
                           justify="center", bg="#D4D4D4")
botonRuta.place(height=40, width=50, x=450, y=205)

boton_close =tkinter.Button(ventana, text="Cerrar Ventana", relief="groove", font="Arial 12",justify="center", bg="#D4D4D4",command=cerrar)
boton_close.place(height=50,width=120,x=120,y=260)

opciones = [
    "Mod1/Plan 401",
    "Mod2/Plan 420",
    "Mod4/Plan 430",
    "Mod5/Plan 440",
    "Todos los planes"
]

menu = ttk.Combobox(ventana, values=opciones, height=30, width=30, state="readonly")
menu.place(x=200, y=40)
menu.set("Elija el tipo de Archivo")

ventana.mainloop()
