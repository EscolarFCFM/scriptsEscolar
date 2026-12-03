import tkinter
import tkinter.filedialog as fd
from tkinter import ttk, messagebox
from os import path
from contador import *

def elegirArchivos():
    global archivos
    textoArchivos = ""
    archivos = fd.askopenfilenames(parent= ventana, title = "Elija los archivos")
    cont=1
    for archivo in archivos:
        nombreArch = archivo.split("/")
        textoArchivos = textoArchivos + str(nombreArch[-1])
        if cont < len(archivos):
            textoArchivos = textoArchivos + " / "
            cont+=1
    mostrarArchivos["text"] = str(textoArchivos)
    return archivos
 
def rutaGuardar():
    global rutaGuardado
    rutaGuardado = fd.askdirectory()
    print (rutaGuardado)

def parametrosExcel():
    try:
        print("Archivos: ",archivos)
        if archivos == '':
            messagebox.showinfo(message = "Por favor, elija los archivos.", title = "Aviso")
            return
    except:
        messagebox.showinfo(message = "Por favor, elija los archivos.", title = "Aviso")
        return
    try:
        print("ruta", rutaGuardado)
        if rutaGuardado == "":
            messagebox.showinfo(message = "Por favor, elija la ruta a guardar.", title = "Aviso")
            return
    except:
        messagebox.showinfo(message = "Por favor, elija la ruta a guardar.", title = "Aviso")
        return
    if str(nombreExcel.get()) == "":
        messagebox.showinfo(message = "Por favor, ingrese un nombre para el archivo.", title = "Aviso")
        return
    else:
        nombreArchivo= str(rutaGuardado)+"/"+str(nombreExcel.get()) + ".xlsx"
        if path.exists(nombreArchivo) == True:
            messagebox.showinfo(message = "Ya existe un archivo con ese nombre, ingrese uno distinto.", title = "Aviso")
            return
        else:
            ##Aqui ira la funcion donde creara el archivo
            llamarFuncionContador(archivos,rutaGuardado,nombreExcel.get())
            
            
        
#CONFIGURACION DE LA VENTANA PRINCIPAL
ventana = tkinter.Tk()
ventana.title("Universidad Autonoma de Nuevo Léon")
ventana.config(background="#f8f5fa")
ventana.resizable(0,0)
hventana = 360
wventana = 600
alt_pantalla = ventana.winfo_screenheight()
anch_pantalla = ventana.winfo_screenmmwidth()
x = int((anch_pantalla/2) - (wventana/2))
y = int((alt_pantalla/2) - (hventana/2))
wtotal = ventana.winfo_screenwidth()
htotal = ventana.winfo_screenheight()
pwidth = round(wtotal/2-wventana/2)
pheight = round(htotal/2-hventana/2)
#  Se lo aplicamos a la geometría de la ventana
ventana.geometry(str(wventana)+"x"+str(hventana)+"+"+str(pwidth)+"+"+str(pheight))
ventana.iconbitmap('C:\\Users\\DELL\\Desktop\\Programas Alex\\Menu Principal\\img_M\\uanl_logo_7Wl_icon.ico')



etiqueta = tkinter.Label(ventana, text="Generador de Contador de Oportunidades Excel", bg="light grey", bd=2, relief="groove", font="Arial 10")
etiqueta.pack(fill=tkinter.X)

mostrarArchivos = tkinter.Message(ventana, bg="white", relief="groove", justify="center", width=390)
mostrarArchivos.place(height=60, width=400, x=50, y=80)

botonArchivos = tkinter.Button(ventana, text = "Elija los\narchivos",  relief="groove", font="Arial 11", bg="#D4D4D4", command=elegirArchivos)
botonArchivos.place(height=60, width=100 , x=450, y=80)

etiquetaNombre = tkinter.Label(ventana,bg="#f8f9fa", text="Ingrese el nombre del Excel a crear", font= "arial 12")
etiquetaNombre.place(height=30, width=300, x=150, y=170)

nombreExcel = tkinter.Entry(ventana, bg="white",  relief="groove", font="arial 10", justify="center")
nombreExcel.place(height=40, width=350, x=100, y=205)

botonExcel = tkinter.Button(ventana, text="Crear Excel", relief="groove", font="Arial 12", justify="center", bg="#D4D4D4",command=parametrosExcel)
botonExcel.place(height=50, width=110 , x=245, y=260)

botonRuta = tkinter.Button(ventana, text="Ruta a\nguardar", relief="groove", font="arial 8", justify="center", bg="#D4D4D4", command=rutaGuardar)
botonRuta.place(height=40, width=50, x=450, y=205)

ventana.mainloop()