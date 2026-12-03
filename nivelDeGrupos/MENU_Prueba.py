   #Importaciones
import tkinter
import tkinter as tk
from tkinter import ttk
from tkinter import *
from PIL import Image, ImageTk
import os 
import webbrowser as wb

#Creacion de ventana principal
ventanaP = tkinter.Tk()
#Titulo de la ventana
ventanaP.title ("Universidad Autonoma de Nuevo Leon - ESCOLAR")
ventanaP.config(background="gray17")
ventanaP.resizable(0,0)
bg = "dim grey"
#Icono de la ventana principal
ventanaP.iconbitmap('C:\\Users\\DELL\\Desktop\\Programas Alex\\Menu Principal\\img_M\\uanl_logo_7Wl_icon.ico')
#  Obtenemos el largo y  ancho de la pantalla
wtotal = ventanaP.winfo_screenwidth()
htotal = ventanaP.winfo_screenheight()
#  Guardamos el largo y alto de la ventana
wventana = 800
hventana = 600

#  image_path = PhotoImage(file= r"C:\Users\DELL\Desktop\Programas Alex\Menu Principal\img_M\fondo.png")

#  Aplicamos la siguiente formula para calcular donde debería posicionarse
pwidth = round(wtotal/2-wventana/2)
pheight = round(htotal/2-hventana/2)

#  Se lo aplicamos a la geometría de la ventana
ventanaP.geometry(str(wventana)+"x"+str(hventana)+"+"+str(pwidth)+"+"+str(pheight))

#Estilos de las pestañas
style = ttk.Style()
style.theme_use("default")
style.configure("TNotebook", background="#E3F2FD", borderwidth=0)
style.configure("TNotebook.Tab", background="#1E88E5", foreground="#FFFFFF",font=("SegoeUI", 10, "bold"))
style.map("TNotebook.Tab", background=[("selected", "#1565C0")], foreground=[("selected", "#FFFFFF")])



#Creacion de las pestañas y nombre
nb = ttk.Notebook(width=500, height=600)
nb.pressed_index = None
f1 = tkinter.Frame(nb, bg="#E3F2FD")
f2 = tkinter.Frame(nb, bg="#E3F2FD")
f3 = tkinter.Frame(nb, bg="#E3F2FD")
f4 = tkinter.Frame(nb, bg="#E3F2FD")
nb.add(f1, text='                    Docentes                    ')
nb.add(f4, text='                    Docentes 2                   ')
nb.add(f2, text='                    Alumnos                    ')
nb.add(f3, text='                    Alumnos 2                    ')
nb.pack(expand=1, fill='both')


# Cargar la imagen
imagen = Image.open("img_M/FCFM.png")  # Cambia a la ruta de tu imagen
imagen = imagen.resize((80, 80))  # Opcional: redimensionar la imagen
foto = ImageTk.PhotoImage(imagen)

# Crear un widget Label para mostrar la imagen
label = tk.Label(ventanaP, image=foto).place(x=700, y=30)

imagen2 = Image.open("img_M/Uanl.png")  # Cambia a la ruta de tu imagen
imagen2 = imagen2.resize((80, 80))  # Opcional: redimensionar la imagen
foto2 = ImageTk.PhotoImage(imagen2)

# Crear un widget Label para mostrar la imagen
label = tk.Label(ventanaP, image=foto2).place(x=20,y=30)


#Fondos de pestañas
bg_image=tkinter.Label(f1, bg="dodger blue")
bg_image.place(relheight=1,relwidth=1)

bg_image=tkinter.Label(f2, bg="dodger blue")
bg_image.place(relheight=1,relwidth=1)

bg_image=tkinter.Label(f3, bg="dodger blue")
bg_image.place(relheight=1,relwidth=1)

bg_image=tkinter.Label(f4, bg="dodger blue")
bg_image.place(relheight=1,relwidth=1)


#Documentacion
def NivGrupo():
    wb.open_new(    r'C:\Users\DELL\Desktop\Programas Alex\Menu Principal\Documentacion\Guia de nivel de grupo.pdf')

def FPR():
    wb.open_new(    r'C:\Users\DELL\Desktop\Programas Alex\Menu Principal\Documentacion\Guia de Fuera de Programa.pdf')

def CO():
    wb.open_new(    r'C:\Users\DELL\Desktop\Programas Alex\Menu Principal\Documentacion\Guia de uso contador de oportunidades.pdf')

def AD():
    wb.open_new(    r'C:\Users\DELL\Desktop\Programas Alex\Menu Principal\Documentacion\Guía de uso Programa de alumnos distinguidos.pdf')

def AR():
    wb.open_new(    r'C:\Users\DELL\Desktop\Programas Alex\Menu Principal\Documentacion\Guia reporte de alumnos reprobados.pdf')

def MD():
    wb.open_new(    r'C:\Users\DELL\Desktop\Programas Alex\Menu Principal\Documentacion\Guia Horario docentes.pdf')

def FP():
    wb.open_new(    r'C:\Users\DELL\Desktop\Programas Alex\Menu Principal\Documentacion\Guia de Fechas Parciales.pdf')

def AG():
    wb.open_new(    r'C:\Users\DELL\Desktop\Programas Alex\Menu Principal\Documentacion\Guia de asigancion de grupo.pdf')

def RV():
    wb.open_new(    r'C:\Users\DELL\Desktop\Programas Alex\Menu Principal\Documentacion\Guia de Revision de Alumnos Revalidaciones.pdf')

def IA():
    wb.open_new(    r'Documentacion/Guia de PROGRAMA INFORMACION DE ALUMNOS.pdf')

def PE():
    wb.open_new(    r'C:\Users\DELL\Desktop\Programas Alex\Menu Principal\Documentacion\Guía de uso Programa de posibles egresados.pdf')

def MLi():
    wb.open_new(    r'C:\Users\DELL\Desktop\Programas Alex\Menu Principal\Documentacion\Guia de uso Menu de Listas.pdf')
#Botones de ayuda

#Comandos para llamar a los programas
def AlumDist():
    os.system('Alumnos_Distinguidos.pyw')

def NivelG():
    os.system('NivelDeGrupo.pyw')

def MenuHorarios():
    os.system('Menu_Horarios_Docentes.pyw')

def AlmReprobados():
    os.system('ReporteCantidadAlumnosReprobados.pyw')

def ContadorOportunidades():
    os.system('Oportunidades.pyw')

def Revadilaciones():
    os.system('Revision_alumnos_con_Revalidaciones.pyw')

def FueraPrograma():
    os.system('Fuera_Programa.pyw')

def Minutas():
    os.system('Envio_de_Minutas.pyw')

def infoA():
    os.system('Info alumnos.pyw')

def PosiEgre():
    os.system('Posiblesegresados.pyw')

def ML():
    os.system('Menudelistas.pyw')

def AcoHor():
    os.system('AcomodoHorario.pyw')

def VisMat():
    os.system('Visualizador de materias.pyw')

def ValPar():
    os.system('Comprobar_Parcial.pyw')

#Etiquetas Docentes
Label(f1, text="Bienvenido", font=("Georgia", 20), bg="dodger blue").place(x=350, y=1)

Label(f1, text="Seleccione el tipo de operacion:", font=("Georgia", 20), bg="dodger blue").place(x=225, y=50)

#Etiquetas Docentes 2
Label(f4, text="Bienvenido", font=("Georgia", 20), bg="dodger blue").place(x=350, y=1)

Label(f4, text="Seleccione el tipo de operacion:", font=("Georgia", 20), bg="dodger blue").place(x=225, y=50)

#Etiquetas Alumnos 
Label(f2, text="Bienvenido", font=("Georgia", 20), bg="dodger blue").place(x=350, y=1)

Label(f2, text="Seleccione el tipo de operacion:", font=("Georgia", 20), bg="dodger blue").place(x=225, y=50)

 
#Alumnos ALumnos P2
Label(f3, text="Bienvenido", font=("Georgia", 20), bg="dodger blue").place(x=350, y=1)

Label(f3, text="Seleccione el tipo de operacion:", font=("Georgia", 20), bg="dodger blue").place(x=225, y=50)


#Cracion de las botones para docentes
Button(f1, text='Carga de horario', bg='light blue', width= 30, height=5,font=("Arial", 12)).place(x=50, y=100)

Button(f1, text='Llenado de fechas parciales', bg='light blue', width= 30, height=5, font=("Arial", 12)).place(x=475, y=100)

Button(f1, text='Horario de docente', bg='light blue', width= 30, height=5, font=("Arial", 12), command=MenuHorarios).place(x=50, y=250)

Button(f1, text='Nivel de Grupo', bg='light blue', width= 30, height=5, font=("Arial", 12), command=NivelG).place(x=475, y=250)

Button(f1, text='Envio de Minutas', bg='light blue', width= 30, height=5, font=("Arial", 12), command=Minutas).place(x=50, y=400)

Button(f1, text='Acomodo de horario', bg='light blue', width= 30, height=5, font=("Arial", 12), command=AcoHor).place(x=475, y=400)

#Creacion de botones para doncentes 2
Button(f4, text='Comprobacion de horario', bg='light blue', width= 30, height=5, font=("Arial", 12), command=ValPar).place(x=475, y=400)


#Creacion de los botones para Alumnos
Button(f2, text='Fuera del programa', bg='light blue', width= 30, height=5,font=("Arial", 12), command=FueraPrograma).place(x=50, y=100)

Button(f2, text='Alumnos distinguidos', bg='light blue', width= 30, height=5,font=("Arial", 12), command=AlumDist).place(x=475, y=100)

Button(f2, text='Visualizador de materias', bg='light blue', width= 30, height=5,font=("Arial", 12), command=VisMat).place(x=50, y=250)

Button(f2, text='Contador de oportunidades', bg='light blue', width= 30, height=5,font=("Arial", 12), command=ContadorOportunidades).place(x=475, y=250)

Button(f2, text='Correos de alumnos', bg='light blue', width= 30, height=5,font=("Arial", 12)).place(x=50, y=400)

Button(f2, text='Menu de listas', bg='light blue', width= 30, height=5,font=("Arial", 12), command=ML).place(x=475, y=400)


#Creacion de los botones para Alumnos2
Button(f3, text='Posibles egresados', bg='light blue', width= 30, height=5,font=("Arial", 12), command= PosiEgre).place(x=50, y=100)

Button(f3, text='Busqueda filtrada', bg='light blue', width= 30, height=5,font=("Arial", 12)).place(x=475, y=100)

Button(f3, text='Informacion de alumnos', bg='light blue', width= 30, height=5,font=("Arial", 12), command= infoA).place(x=50, y=250)

Button(f3, text='Reporte de alumnos reprobados', bg='light blue', width= 30, height=5,font=("Arial", 12), command=AlmReprobados).place(x=475, y=250)

Button(f3, text='Revalidaciones', bg='light blue', width= 30, height=5,font=("Arial", 12), command=Revadilaciones).place(x=50, y=400)


#Imagen del icono de ayuda
imagen_path = Image.open("img_M/Pregunta.png")
imagen_resize = imagen_path.resize((30,30))
imagen_tk = ImageTk.PhotoImage(imagen_resize)


#Pagina docentes
Button(f1, image=imagen_tk, width=25, height=25, command= MD).place(x=10, y=300)

Button(f1, image=imagen_tk, width=25, height=25, command= NivGrupo).place(x=760, y=300)

Button(f1, image=imagen_tk, width=25, height=25, command= FP).place(x=760, y=150)


#Pagina alumnos
Button(f2, image=imagen_tk, width=25, height=25, command= FPR).place(x=10, y=150)

Button(f2, image=imagen_tk, width=25, height=25, command= CO).place(x=760, y=290)

Button(f2, image=imagen_tk, width=25, height=25, command= AD).place(x=760, y=150)

Button(f2, image=imagen_tk, width=25, height=25, command= MLi).place(x=760, y=450)


#Pagina alumnos 2
Button(f3, image=imagen_tk, width=25, height=25, command= PE).place(x=10, y=150)

Button(f3, image=imagen_tk, width=25, height=25, command= AR).place(x=760, y=290)

Button(f3, image=imagen_tk, width=25, height=25, command= IA).place(x=10, y=290)

Button(f3, image=imagen_tk, width=25, height=25, command= RV).place(x=10, y=450)


#Bucle de ejecucion
ventanaP.mainloop()