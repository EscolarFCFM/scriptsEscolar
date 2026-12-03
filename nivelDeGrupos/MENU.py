#Importaciones
import tkinter
import tkinter as tk
from tkinter import ttk
from tkinter import *
from PIL import Image, ImageTk
import os 
import webbrowser as wb
import subprocess
from tkinter import Label
import tkinter.ttk
from tkinter.ttk import Progressbar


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

#Creacion de las pestañas y nombre y para agregar mas
nb = ttk.Notebook(width=500, height=600)
nb.pressed_index = None
f1 = tkinter.Frame(nb, bg="#E3F2FD")
f2 = tkinter.Frame(nb, bg="#E3F2FD")
f3 = tkinter.Frame(nb, bg="#E3F2FD")
f4 = tkinter.Frame(nb, bg="#E3F2FD")
nb.add(f1, text='               Docentes                     ')
nb.add(f4, text='               Docentes 2                   ')
nb.add(f2, text='               Alumnos                      ')
nb.add(f3, text='               Alumnos 2                    ')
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

def GAcoHor():
    wb.open_new(    r'C:\Users\DELL\Desktop\Programas Alex\Menu Principal\Documentacion\Guía del programa Acomodo de Horario.pdf') 

def GAcoAca():
    wb.open_new(    r'C:\Users\DELL\Desktop\Programas Alex\Menu Principal\Documentacion\Guía del programa Acomodo Horario Carrera.pdf')  

def GValPar():
    wb.open_new(    r'C:\Users\DELL\Desktop\Programas Alex\Menu Principal\Documentacion\Guía de programa Validación de parciales.pdf')

def GCarHor():
    wb.open_new(    r'C:\Users\DELL\Desktop\Programas Alex\Menu Principal\Documentacion\Guia de carga de horario.pdf') 

def GEnvMin():
    wb.open_new(    r'C:\Users\DELL\Desktop\Programas Alex\Menu Principal\Documentacion\Guía Envío de Minutas y Actas.pdf')

def GValMin():
    wb.open_new(    r'C:\Users\DELL\Desktop\Programas Alex\Menu Principal\Documentacion\Guía creación de archivos excel.pdf')

def GMaCur():
    wb.open_new(    r'C:\Users\DELL\Desktop\Programas Alex\Menu Principal\Documentacion\Guía de uso Materias a cursar para 3ras y 5tas.pdf')

#Comandos para llamar a los programas
def AlumDis():
    subprocess.Popen(r'C:\\Users\\DELL\\Desktop\\Programas Alex\\Menu Principal\\Alumnos_Distinguidos.pyw')

def AlumDist():
    subprocess.Popen("Alumnos_Distinguidos.pyw", shell= True )
 
def NivelG():
    subprocess.Popen("NivelDeGrupo.pyw", shell= True)

def MenuHorarios():
    subprocess.Popen("Menu_Horarios_Docentes.pyw", shell= True)

def AlmReprobados():
    subprocess.Popen("ReporteCantidadAlumnosReprobados.pyw", shell= True)

def ContadorOportunidades():
    subprocess.Popen("Oportunidades.pyw", shell= True)

def Revadilaciones():
    subprocess.Popen("Revision_alumnos_con_Revalidaciones.pyw", shell= True)

def FueraPrograma():
    subprocess.Popen("Fuera_Programa.pyw", shell= True)

def Minutas():
    subprocess.Popen("Envio_de_Minutas.pyw", shell= True)

def infoA():
    subprocess.Popen("Info alumnos.pyw", shell= True)

def PosiEgre():
    subprocess.Popen("Posiblesegresados.pyw", shell= True)

def ML():
    os.subprocess.Popen("Menudelistas.pyw", shell= True)

def AcoHor():
    subprocess.Popen("Acomodo de horario.pyw", shell= True)

def VisMat():
    subprocess.Popen("Visualizador de materias.pyw", shell= True)

def ValPar():
    subprocess.Popen("Comprobar_Parcial.pyw", shell= True)

def AcoAca():
    subprocess.Popen("AcomodoHorarioAcademia.pyw", shell= True)

def ValPar():
    subprocess.Popen("Comprobar_Parcial.pyw", shell= True)

def CarHor():
    subprocess.Popen("Grupos.pyw", shell= True)

def LlPar():
    subprocess.Popen("SIASE llenado de Parciales.pyw", shell= True)

def ValMin():
    subprocess.Popen("Menú aplicaciones.pyw", shell= True)

def ConHor():
    subprocess.Popen("Reporte.pyw", shell= True)

def MatCur():
    subprocess.Popen("Materias A Cursar Para 3ras Y 5tas.pyw", shell= True)

#Etiquetas Docentes
encabezado = Label(f1, text="Bienvenido\nSelecione el tipo de operacion", font=("Georgia", 20, "bold"), bg="#E3F2FD", fg="#0D47A1", justify="center")
encabezado.pack(pady=20)
#Etiquetas Docentes 2

encabezado = Label(f4, text="Bienvenido\nSelecione el tipo de operacion", font=("Georgia", 20, "bold"), bg="#E3F2FD", fg="#0D47A1", justify="center")
encabezado.pack(pady=20)

#Etiquetas Alumnos 
encabezado = Label(f2, text="Bienvenido\nSelecione el tipo de operacion", font=("Georgia", 20, "bold"), bg="#E3F2FD", fg="#0D47A1", justify="center")
encabezado.pack(pady=20)

#Alumnos ALumnos P2
encabezado = Label(f3, text="Bienvenido\nSelecione el tipo de operacion", font=("Georgia", 20, "bold"), bg="#E3F2FD", fg="#0D47A1", justify="center")
encabezado.pack(pady=20)

#Cracion de las botones para docentes
Button(f1, text='Carga de horario a SIASE', bg='#1E88E5', fg="#FFFFFF", width= 30, height=5,font=("Segoe UI", 12, "bold"), activebackground="#FFFFFF", relief="raised", bd=2, command=CarHor).place(x=50, y=100)

Button(f1, text='Llenado de fechas parciales', bg='#1E88E5', fg="#FFFFFF", width= 30, height=5,font=("Segoe UI", 12, "bold"), activebackground="#FFFFFF", relief="raised", bd=2, command=LlPar).place(x=440, y=100)

Button(f1, text='Horario de docente', bg='#1E88E5', fg="#FFFFFF", width= 30, height=5,font=("Segoe UI", 12, "bold"), activebackground="#FFFFFF", relief="raised", bd=2, command=MenuHorarios).place(x=50, y=250)

Button(f1, text='Nivel de Grupo', bg='#1E88E5', fg="#FFFFFF", width= 30, height=5,font=("Segoe UI", 12, "bold"), activebackground="#FFFFFF", relief="raised", bd=2, command=NivelG).place(x=440, y=250)

Button(f1, text='Envio de Minutas', bg='#1E88E5', fg="#FFFFFF", width= 30, height=5,font=("Segoe UI", 12, "bold"), activebackground="#FFFFFF", relief="raised", bd=2, command=Minutas).place(x=50, y=400)

Button(f1, text='Acomodo de horario', bg='#1E88E5', fg="#FFFFFF", width= 30, height=5,font=("Segoe UI", 12, "bold"), activebackground="#FFFFFF", relief="raised", bd=2, command=AcoHor).place(x=440, y=400)

#Creacion de botones para doncentes 2
Button(f4, text='Validaciones de Parciales', bg='#1E88E5', fg="#FFFFFF", width= 30, height=5,font=("Segoe UI", 12, "bold"), activebackground="#FFFFFF", relief="raised", bd=2, command=ValPar).place(x=440, y=400)

Button(f4, text='Asignacion de Academia', bg='#1E88E5', fg="#FFFFFF", width= 30, height=5,font=("Segoe UI", 12, "bold"), activebackground="#FFFFFF", relief="raised", bd=2, command=AcoAca).place(x=440, y=250)

Button(f4, text='Validacion de minutas', bg='#1E88E5', fg="#FFFFFF", width= 30, height=5,font=("Segoe UI", 12, "bold"), activebackground="#FFFFFF", relief="raised", bd=2, command=ValMin).place(x=440, y=100)

Button(f4, text='Convertir Horario a formato de carga', bg='#1E88E5', fg="#FFFFFF", width= 30, height=5,font=("Segoe UI", 12, "bold"), activebackground="#FFFFFF", relief="raised", bd=2, command=ConHor).place(x=50, y=100)

#Creacion de los botones para Alumnos
Button(f2, text='Fuera del programa', bg='#1E88E5', fg="#FFFFFF", width= 30, height=5,font=("Segoe UI", 12, "bold"), activebackground="#FFFFFF", relief="raised", bd=2, command=FueraPrograma).place(x=50, y=100)

Button(f2, text='Alumnos distinguidos', bg='#1E88E5', fg="#FFFFFF", width= 30, height=5,font=("Segoe UI", 12, "bold"), activebackground="#FFFFFF", relief="raised", bd=2, command=AlumDis).place(x=440, y=100)

Button(f2, text='Visualizador de materias', bg='#1E88E5', fg="#FFFFFF", width= 30, height=5,font=("Segoe UI", 12, "bold"), activebackground="#FFFFFF", relief="raised", bd=2, command=VisMat).place(x=50, y=250)

Button(f2, text='Contador de oportunidades', bg='#1E88E5', fg="#FFFFFF", width= 30, height=5,font=("Segoe UI", 12, "bold"), activebackground="#FFFFFF", relief="raised", bd=2, command=ContadorOportunidades).place(x=440, y=250)

Button(f2, text='Correos de alumnos', bg='#1E88E5', fg="#FFFFFF", width= 30, height=5,font=("Segoe UI", 12, "bold"), activebackground="#FFFFFF", relief="raised", bd=2).place(x=50, y=400)

Button(f2, text='Menu de listas', bg='#1E88E5', fg="#FFFFFF", width= 30, height=5,font=("Segoe UI", 12, "bold"), activebackground="#FFFFFF", relief="raised", bd=2, command=ML).place(x=440, y=400)


#Creacion de los botones para Alumnos2
Button(f3, text='Posibles egresados', bg='#1E88E5', fg="#FFFFFF", width= 30, height=5,font=("Segoe UI", 12, "bold"), activebackground="#FFFFFF", relief="raised", bd=2, command= PosiEgre).place(x=50, y=100)

Button(f3, text='Busqueda filtrada', bg='#1E88E5', fg="#FFFFFF", width= 30, height=5,font=("Segoe UI", 12, "bold"), activebackground="#FFFFFF", relief="raised", bd=2).place(x=440, y=100)

Button(f3, text='Informacion de alumnos', bg='#1E88E5', fg="#FFFFFF", width= 30, height=5,font=("Segoe UI", 12, "bold"), activebackground="#FFFFFF", relief="raised", bd=2, command= infoA).place(x=50, y=250)

Button(f3, text='Reporte de alumnos reprobados', bg='#1E88E5', fg="#FFFFFF", width= 30, height=5,font=("Segoe UI", 12, "bold"), activebackground="#FFFFFF", relief="raised", bd=2, command=AlmReprobados).place(x=440, y=250)

Button(f3, text='Revalidaciones', bg='#1E88E5', fg="#FFFFFF", width= 30, height=5,font=("Segoe UI", 12, "bold"), activebackground="#FFFFFF", relief="raised", bd=2, command=Revadilaciones).place(x=50, y=400)

Button(f3, text='Materias a cursar para 3ras y 5tas', bg='#1E88E5', fg="#FFFFFF", width= 30, height=5,font=("Segoe UI", 12, "bold"), activebackground="#FFFFFF", relief="raised", bd=2, command=MatCur).place(x=440, y=400)


#Imagen del icono de ayuda
imagen_path = Image.open("img_M/Pregunta.png")
imagen_resize = imagen_path.resize((30,30))
imagen_tk = ImageTk.PhotoImage(imagen_resize)


#Botones de ayuda Docentes
Button(f1, image=imagen_tk, width=25, height=25, command= GCarHor).place(x=10, y=150)

Button(f1, image=imagen_tk, width=25, height=25, command= MD).place(x=10, y=300)

Button(f1, image=imagen_tk, width=25, height=25, command= MD).place(x=10, y=450)

Button(f1, image=imagen_tk, width=25, height=25, command= NivGrupo).place(x=760, y=300)

Button(f1, image=imagen_tk, width=25, height=25, command= FP).place(x=760, y=150)

Button(f1, image=imagen_tk, width=25, height=25, command= GAcoHor).place(x=760, y=450)

#Pagina #Botones de ayuda Docentes 2
Button(f4, image=imagen_tk, width=25, height=25, command= GValPar).place(x=760, y=450)

Button(f4, image=imagen_tk, width=25, height=25, command= GAcoAca).place(x=760, y=290)

Button(f4, image=imagen_tk, width=25, height=25, command= GValMin).place(x=760, y=150)

#Pagina Botones de ayuda alumnos
Button(f2, image=imagen_tk, width=25, height=25, command= FPR).place(x=10, y=150)

Button(f2, image=imagen_tk, width=25, height=25, command= CO).place(x=760, y=290)

Button(f2, image=imagen_tk, width=25, height=25, command= AD).place(x=760, y=150)

Button(f2, image=imagen_tk, width=25, height=25, command= MLi).place(x=760, y=450)


#Pagina Botones de ayuda alumnos 2
Button(f3, image=imagen_tk, width=25, height=25, command= PE).place(x=10, y=150)

Button(f3, image=imagen_tk, width=25, height=25, command= AR).place(x=760, y=290)

Button(f3, image=imagen_tk, width=25, height=25, command= IA).place(x=10, y=290)

Button(f3, image=imagen_tk, width=25, height=25, command= RV).place(x=10, y=450)

Button(f3, image=imagen_tk, width=25, height=25, command= GMaCur).place(x=760, y=450)

#Barra de progreso
#progreso = Progressbar(ventanaP, length=200, mode="determinate")
#progreso.place(x=200, y=350)


#Bucle de ejecucion
ventanaP.mainloop()