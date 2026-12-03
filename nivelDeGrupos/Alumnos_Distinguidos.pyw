import pyautogui, time, os, sys, pyperclip, tkinter, pyscreeze, inspect
from os import path
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Border, Side, Alignment, Font
from tkinter import *
from tkinter import messagebox
import tkinter.filedialog as fd


pathabs = os.path.dirname(os.path.abspath(inspect.getfile(inspect.currentframe())))
print(pathabs)
semestres = ["01","02","03","04","05","06","07","08","09","10"]
semestres_kardex = ["PRIMER SEMESTRE", "SEGUNDO SEMESTRE","TERCER SEMESTRE","CUARTO SEMESTRE", "QUINTO SEMESTRE", "SEXTO SEMESTRE", "SEPTIMO SEMESTRE", "OCTAVO SEMESTRE", "NOVENO SEMESTRE", "DECIMO SEMESTRE", "OPTATIVAS"]

def getCheckedItems():
    global semestres_seleccionados
    semestres_seleccionados = []
    for var in checks:
        value =  var.get()
        if value:
            semestres_seleccionados.append(value)
    print(f'Estos fueron los semestres seleccionados:\n{semestres_seleccionados}')
    # return semestres_seleccionados
    guardar_alumnos()


def resolver_ruta(ruta_relativa):
    if hasattr(sys, '_MEIPASS'):
        return os.path.join(sys._MEIPASS, ruta_relativa)
    return os.path.join(os.path.abspath('.'), ruta_relativa)

def elegirArchivos():
    #global listaArchivos 
    global archivos
    #listaArchivos = []
    textoArchivos = ""
    archivos = fd.askopenfilenames(parent= ventana, title = "Seleccionar promedios base kardex")
    cont=1
    for archivo in archivos:
        nombreArch = archivo.split("/")
        #listaArchivos.append(str(nombreArch[-1]))
        textoArchivos = textoArchivos + str(nombreArch[-1])
        if cont < len(archivos):
            textoArchivos = textoArchivos + " / "
            cont+=1
    mostrarArchivos["text"] = str(textoArchivos)
    #return archivos

def elegirArchivosCorreo():
    #global listaArchivos
    global archivosCorreo
    #listaArchivos = []
    textoArchivosCorreo = ""
    archivosCorreo = fd.askopenfilenames(parent= ventana, title = "Seleccionar correos de alumnos")
    cont=1
    for archivo in archivosCorreo:
        nombreArch = archivo.split("/")
        #listaArchivos.append(str(nombreArch[-1]))
        textoArchivosCorreo = textoArchivosCorreo + str(nombreArch[-1])
        if cont < len(archivosCorreo):
            textoArchivosCorreo = textoArchivosCorreo + " / "
            cont+=1
    mostrarArchivosCorreo["text"] = str(textoArchivosCorreo)
    #return archivos

def elegirArchivosPersonal():
    #global listaArchivos 
    global archivosPersonal
    #listaArchivos = []
    textoArchivosPersonal = ""
    archivosPersonal = fd.askopenfilenames(parent= ventana, title = "Seleccionar correos de alumnos")
    cont=1
    for archivo in archivosPersonal:
        nombreArch = archivo.split("/")
        #listaArchivos.append(str(nombreArch[-1]))
        textoArchivosPersonal = textoArchivosPersonal + str(nombreArch[-1])
        if cont < len(archivosPersonal):
            textoArchivosPersonal = textoArchivosPersonal + " / "
            cont+=1
    mostrarArchivosPersonal["text"] = str(textoArchivosPersonal)
    #return archivos

def guardar_alumnos():
    sem1 = []
    sem2 = []
    sem3 = []
    sem4 = []
    sem5 = []
    sem6 = []
    sem7 = []
    sem8 = []
    sem9 = []
    sem10 = []
    lista_separados = []
    global lista_semestres
    ##### Guarda todos los alumnos en una lista #####
    #archivos = ['C:/Users/Admin/Desktop/Alumnos Distinguidos/Listas Alumnos/Alumnos mod 1.txt','C:/Users/Admin/Desktop/Alumnos Distinguidos/Listas Alumnos/Alumnos mod 4.txt']
    #archivos_correo = ["E:/Programas/Correos de alumnos/20230131 Inscritos EJ 4.txt","E:/Programas/Correos de alumnos/20230131 Inscritos EJ.txt","E:/Programas/Correos de alumnos/20230201 Inscritos 1.txt","E:/Programas/Correos de alumnos/20230201 Inscritos 5.txt", "E:/Programas/Correos de alumnos/Correos 430.txt"]
    for archivo in archivos:
        f = open(archivo, "r", encoding='utf8')
        for line in f:
            if " KARDEX " in line:
                carrera = line.split("CARRERA: ",1)
                carrera = carrera[1]
                # carrera = "".join([i for i in carrera if not i.isdigit()])
                # carrera = carrera[:-1]
                if " -" in carrera:
                    #print("entró")
                    carrera = carrera.replace(" -","")
            separado = line.split("  ")
            while "" in separado:
                separado.remove("")
            if len(separado) == 7: 
                separado_excel = []
                separado_excel.extend((separado[0],separado[1],carrera.lstrip(),separado[2].lstrip(),separado[5], separado[6][:-4].lstrip()))
                #print(separado_excel)
                lista_separados.append(separado_excel)
        f.close()
    
    ##### Separa los alumnos por semestre #####
    for alumno in lista_separados:
        if alumno[5] == "01":
            sem1.append(alumno)
        elif alumno[5] == "02":
            sem2.append(alumno)
        elif alumno[5] == "03":
            sem3.append(alumno)
        elif alumno[5] == "04":
            sem4.append(alumno)
        elif alumno[5] == "05":
            sem5.append(alumno)
        elif alumno[5] == "06":
            sem6.append(alumno)
        elif alumno[5] == "07":
            sem7.append(alumno)
        elif alumno[5] == "08":
            sem8.append(alumno)
        elif alumno[5] == "09":
            sem9.append(alumno)
        elif alumno[5] == "10":
            sem10.append(alumno)
        elif alumno[5] == "00":
            if alumno[3] == "300":
                alumno[5] = "09"
                sem9.append(alumno)
            elif alumno[3] == "301":
                alumno[5] = "09"
                sem9.append(alumno)
            elif alumno[3] == "401":
                if "MATEMATICAS" in alumno[2]:
                    alumno[5] = "09"
                    sem9.append(alumno)
                else:
                    alumno[5] = "08"
                    sem8.append(alumno)
            elif alumno[3] == "420":
                if "SEGURIDAD" in alumno[2]:
                    alumno[5] = "10"
                    sem10.append(alumno)
                else:
                    alumno[5] = "09"
                    sem9.append(alumno)
            elif alumno[3] == "430":
                if "SEGURIDAD" in alumno[2]:
                    alumno[5] = "10"
                    sem10.append(alumno)
                else:
                    alumno[5] = "09"
                    sem9.append(alumno)
            elif alumno[3] == "440":
                alumno[5] = "10"
                sem10.append(alumno)
    
    ##### Separa todos los semestres por orden de carrera #####
    lista_semestres = [sem1,sem2,sem3,sem4,sem5,sem6,sem7,sem8,sem9,sem10] #añadir todas las listas de semestres
    lista_carreras =["MATEMATICAS","FISICA","CIENCIAS","ACTUARIA","MULTIMEDIA","SEGURIDAD"]
    num_sem = 0
    for semestre in lista_semestres:
        semestre_nuevo = []
        i=0
        while len(semestre_nuevo) < len(semestre):
            for alumno in semestre:
                if lista_carreras[i] in alumno[2]:
                    semestre_nuevo.append(alumno)
            i+=1
        lista_semestres[num_sem] = semestre_nuevo
        num_sem+=1

    ###### Separa todos los semestres por promedio de mayor a menor (y por carrera) #####
    num_sem = 0
    for semestre in lista_semestres:
        carrera_anterior = ""
        alumnos_ordenados = []
        ordenados_final = []
        for alumno in semestre:
            #carrera = alumno[2]
            #print(alumno)
            if alumno[2] != carrera:
                for alumn0 in alumnos_ordenados:
                    ordenados_final.append(alumn0)
                alumnos_ordenados = []
                alumnos_ordenados.append(alumno)
                carrera = alumno[2]
            else:
                i=0
                while i < len(alumnos_ordenados):
                    if float(alumno[4]) > float(alumnos_ordenados[i][4]):
                        alumnos_ordenados.insert(i, alumno)
                        break
                    elif i == (len(alumnos_ordenados)-1):
                        alumnos_ordenados.append(alumno)
                        break
                    i+=1
            #carrera_anterior = carrera
            
            if alumno == lista_semestres[num_sem][-1]:
                for alumn0 in alumnos_ordenados:
                    ordenados_final.append(alumn0)  

        lista_semestres[num_sem] = ordenados_final
        num_sem += 1
        #print(lista_semestres[7])
        #for a in lista_semestres[num_sem]:
            #print(a)
    crear_Excel()





def crear_Excel():
    print("Entrando...")
    distinguidos = []
    semestre_excel = ""
    wb = Workbook()
    sheet = wb.active
    sheet.title = "Distinguidos"
    cont_excel = 1


    thin = Side(border_style="thin", color="000000")
    ft = Font(bold=True)
    sheet.column_dimensions["A"].width = 10
    sheet.column_dimensions["B"].width = 42
    sheet.column_dimensions["C"].width = 45
    sheet.column_dimensions["D"].width = 11
    sheet.column_dimensions["E"].width = 8
    sheet.column_dimensions["F"].width = 14
    sheet.column_dimensions["G"].width = 38
    sheet.column_dimensions["H"].width = 40

    for semestre in semestres_seleccionados:
        contar_carrera = {}
        carrera = ""
        promedio_anterior = ""
        semestre_excel = int(semestre)-1
        #for alumno in lista_semestres[int(semestre)-1]:
        #    print(f'Alumnos de primer semestre:{alumno}')
        for alumno in lista_semestres[int(semestre)-1]:
            #carrera_actual = alumno[2]
            #if carrera_actual not in contar_carrera:
            #    contar_carrera[carrera_actual] = 1
            #else:
            #    contar_carrera[carrera_actual] +=1

            if carrera != alumno[2]:
                carrera = alumno[2]
                contar_carrera = 1
            elif promedio_anterior != alumno[4]:
                contar_carrera +=1

            if contar_carrera > 3:
                continue
            else:
                #print(f'Alumno de {int(semestre)} semestre {alumno}')
                sheet = wb["Distinguidos"]
                if sheet.max_row == 1:
                    cont_excel = sheet.max_row
                else:
                    cont_excel = sheet.max_row+1
                if("0"+str(semestre_excel)) != alumno[5]:
                    sheet["A"+str(cont_excel)] = semestres_kardex[semestre_excel]
                    sheet["A"+str(cont_excel)].border = Border(top=thin,left=thin,right=thin,bottom=thin)
                    sheet.merge_cells("A"+str(cont_excel)+":H"+str(cont_excel))
                    sheet["A"+str(cont_excel)].font = Font(size=20,bold=True)
                    sheet["A"+str(cont_excel)].fill = PatternFill("solid", fgColor="00969696")
                    sheet["A"+str(cont_excel)].alignment = Alignment(horizontal="center") 
                    sheet["A"+str(cont_excel+1)]= "Matrícula"
                    sheet["B"+str(cont_excel+1)]= "Nombre"
                    sheet["C"+str(cont_excel+1)]= "Carrera"
                    sheet["D"+str(cont_excel+1)]= "Promedio"
                    sheet["E"+str(cont_excel+1)]= "Lugar"
                    sheet["F"+str(cont_excel+1)]= "Teléfono"
                    sheet["G"+str(cont_excel+1)]= "Correo"
                    sheet["H"+str(cont_excel+1)]= "Correo universitario"
                    for letra in ["A","B","C","D","E","F","G","H"]:
                            sheet[letra+str(cont_excel+1)].font = ft
                            sheet[letra+str(cont_excel+1)].fill = PatternFill("solid", fgColor="00C0C0C0")
                            sheet[letra+str(cont_excel+1)].border = Border(top=thin, left=thin, right=thin, bottom=thin)
                    semestre_excel+=1
                    cont_excel+=2
                alumno.append(str(contar_carrera)+"°")
                print(f'{alumno}\nLongitud de cadena:{len(alumno)} semestre actual:{semestre}')
                distinguidos.append(alumno)
                sheet["A"+str(cont_excel)]= alumno[0]
                sheet["B"+str(cont_excel)]= alumno[1]
                sheet["C"+str(cont_excel)]= alumno[2]
                sheet["D"+str(cont_excel)]= alumno[4]
                sheet["E"+str(cont_excel)]= alumno[6]

                for letra in ["A","B","C","D","E","F","G","H"]:
                        sheet[letra+str(cont_excel)].border = Border(top=thin, left=thin, right=thin, bottom=thin)
                for archivo in archivosCorreo:
                    with open(archivo, "r", encoding='utf8') as f:
                        for line in f:
                            if alumno[1] in line:
                                separar = line.split()
                                for parte in separar:
                                    if "@" in parte:
                                        correo = parte
                                telefono = separar[-1]
                                if telefono == correo:
                                    telefono = ""
                                sheet["H"+str(cont_excel)]= correo
                                sheet["F"+str(cont_excel)]= telefono
                                continue
                for archivo in archivosPersonal:
                    with open(archivo, "r", encoding='utf8') as f:
                        for line in f:
                            if alumno[1] in line:
                                separar = line.split()
                                for parte in separar:
                                    if "@" in parte:
                                        correo = parte
                                sheet["G"+str(cont_excel)]= correo
                            
                                continue
                    #sheet["F"+str(cont_excel)]= alumno[0]
                cont_excel+=1
                wb.save(nombreArchivo)

                promedio_anterior = alumno[4]
                #promedio_anterior = alumno[4]

            #sem = ""
            #for alumno in distinguidos:
            #    print(alumno)
                    #sem = alumno[5]
    
    for tiempo in semestres_seleccionados:
        print(f'Semestre:{tiempo}')
    
def rutaGuardar():
    global rutaGuardado
    rutaGuardado = fd.askdirectory()
    print (rutaGuardado)

def parametrosExcel():
    global nombreArchivo
    global rutaFallaron

    try:
        print(f'Archivos: {archivos}')
    except:
        messagebox.showinfo(message = "Por favor, seleccione los archivos de promedio base kardex", title = "Aviso")
        return
    try:
        print(archivosCorreo)
    except:
        messagebox.showinfo(message = "Por favor, seleccione los archivos de correo universitario", title = "Aviso")
        return
    try:
        print(archivosPersonal)
    except:
        messagebox.showinfo(message = "Por favor, seleccione los archivos de correo personal", title = "Aviso")
        return

    try:
        rutaFallaron = str(rutaGuardado)+"/Reporte de alumnos que fallaron.txt"
        if rutaGuardado == "":
            messagebox.showinfo(message = "Por favor, seleccione la ruta a guardar.", title = "Aviso")
            return
    except:
        messagebox.showinfo(message = "Por favor, seleccione la ruta a guardar.", title = "Aviso")
        return
    
    try:
        nombreArchivo = str(rutaGuardado)+"/"+str(nombreExcel.get()) + ".xlsx"
        if nombreExcel.get() == "":
            messagebox.showinfo(message="Por favor, ingrese un nombre válido", title="Aviso")
            return
    except:
        messagebox.showinfo(message="Por favor, ingrese un nombre válido", title="Aviso")
        return
        
    print(nombreArchivo)
    
    if nombreArchivo == ".xlsx":
        messagebox.showwarning(message = "Por favor, ingrese un nombre válido", title = "Aviso")
        return

    if path.exists(nombreArchivo) == True:
        messagebox.showinfo(message = "Ya existe un archivo con ese nombre", title = "Aviso")
        return
    

    try:
        getCheckedItems()
    except pyautogui.FailSafeException:
        print("Hubo un error")
    # except:
    #     pyautogui.alert(text= "Se detuvo la ejecución del programa en el semestre "+str(semestre_ejecucion)+".",title="Aviso", button="Aceptar")
    #     messagebox.showwarning(message = "Algo salió mal, si no detuvo la ejecución del programa, verifique sus entradas.", title = "Aviso")
    #     return
    if path.exists(nombreArchivo) == False:
        #messagebox.showwarning(message = "Por favor, seleccione los archivos", title = "Aviso")
        return
    else:
        messagebox.showinfo(message = "Excel creado", title = "Aviso")

##### Empieza tkinter #####
ventana = tkinter.Tk()
ventana.title("Universidad Autónoma de Nuevo León")
ventana.config(background="#f8f9fa")
ventana.resizable(False,False)#Icono de la ventana principal
ventana.iconbitmap('C:\\Users\\DELL\\Desktop\\Programas Alex\\Menu Principal\\img_M\\uanl_logo_7Wl_icon.ico')
altura = 360
anchura = 600
ventana.config(background="AntiqueWhite3")
alt_pantalla = ventana.winfo_screenheight()
anch_pantalla = ventana.winfo_screenwidth()
x = int((anch_pantalla/2) - (anchura/2))
y = int((alt_pantalla/2) - (altura/2))
ventana.geometry("{}x{}+{}+{}".format(anchura, altura,x,y-100))

etiqueta = tkinter.Label(ventana, text = "Automatizador Excel Alumnos Distinguidos", bg = "light grey", bd=2, relief="groove", font="Arial 10")
etiqueta.pack(fill=tkinter.X)

etiquetaArchivos = tkinter.Label(ventana,bg="AntiqueWhite3", text="Archivos de texto con Promedio Base Kardex", font= "arial 8", anchor="center")
etiquetaArchivos.place(height=15, width=350, x=100, y=45)

mostrarArchivos = tkinter.Message(ventana, bg="White", relief="groove", justify="center", width=390)
mostrarArchivos.place(height=40, width=350, x=100, y=60)

botonArchivos = tkinter.Button(ventana, text = "Seleccionar", command = elegirArchivos, relief="groove", font="Arial 10", bg="#D4D4D4")
botonArchivos.place(height=40, width=100 , x=450, y=60)

etiquetaArchivosCorreo = tkinter.Label(ventana,bg="AntiqueWhite3", text="Archivos de texto con Correos Universitarios de Alumnos", font= "arial 8", anchor="center")
etiquetaArchivosCorreo.place(height=15, width=350, x=100, y=105)

mostrarArchivosCorreo = tkinter.Message(ventana, bg="White", relief="groove", justify="center", width=390)
mostrarArchivosCorreo.place(height=40, width=400, x=100, y=120)

botonArchivosCorreo = tkinter.Button(ventana, text = "Seleccionar", command = elegirArchivosCorreo, relief="groove", font="Arial 10", bg="#D4D4D4")
botonArchivosCorreo.place(height=40, width=100 , x=450, y=120)

etiquetaArchivosPersonal = tkinter.Label(ventana,bg="AntiqueWhite3", text="Archivos de texto con Correos Personales de Alumnos", font= "arial 8", anchor="center")
etiquetaArchivosPersonal.place(height=15, width=350, x=100, y=165)

mostrarArchivosPersonal = tkinter.Message(ventana, bg="white", relief="groove", justify="center", width=390)
mostrarArchivosPersonal.place(height=40, width=400, x=100, y=180)

botonArchivosPersonal = tkinter.Button(ventana, text = "Seleccionar", command = elegirArchivosPersonal, relief="groove", font="Arial 10", bg="#D4D4D4")
botonArchivosPersonal.place(height=40, width=100 , x=450, y=180)

etiquetaSemestres = tkinter.Label(ventana,bg="AntiqueWhite3", text="Semestres\na revisar", font= "arial 8")
etiquetaSemestres.place(height=30, width=80, x=19, y=45)

semestres_checklist = [1,2,3,4,5,6,7,8,9]
frame_checklist = Frame(ventana, bg="#f8f9fa", relief="groove", border=2)
frame_checklist.place(height=195, width=37, x=40, y=75)

checks = []
for semestre in semestres_checklist:
    sem = tkinter.StringVar(value=semestre)
    checks.append(sem)
    check = Checkbutton(frame_checklist, var=sem, text=str(semestre), onvalue=semestre, offvalue="",anchor="w",bd=1,width=20, background="#f8f9fa", relief="flat", highlightthickness=0)
    check.pack(side="top",fill="x", anchor="w")
    check.select()

etiquetaNombreExcel = tkinter.Label(ventana,bg="AntiqueWhite3", text="Ingrese el nombre del excel a crear", font= "arial 8", anchor="center")
etiquetaNombreExcel.place(height=15, width=350, x=100, y=225)

boton_ruta = Button(ventana, text="Ruta a guardar", command=rutaGuardar, font="Arial 10",bg="#D4D4D4", relief="groove")
boton_ruta.place(height=30, width=100 , x=450, y=240)

nombreExcel = tkinter.Entry(ventana, bg="white",  relief="groove", font="arial 8", justify="center")
nombreExcel.place(height=30, width=350, x=100, y=240)

crear_excel = Button(ventana, text="Comenzar", command=parametrosExcel, font="Arial 13",bg="#D4D4D4", relief="groove")
crear_excel.place(height=50, width=100 , x=250, y=280)

ventana.mainloop()