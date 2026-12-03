import pyautogui, time, os, sys, pyperclip, tkinter
from os import path
from openpyxl import Workbook, load_workbook
from openpyxl.styles import PatternFill, Border, Side, Alignment, Font
from tkinter import *
from tkinter import messagebox
import tkinter.filedialog as fd

aprobado = ['70', '71', '72', '73', '74', '75', '76', '77', '78', '79', '80', '81', '82', '83', '84', '85', '86', '87', '88', '89', '90', '91', '92', '93', '94', '95', '96', '97', '98', '99', '100', 'CU']
reprobado = ['0','1','2','3','4','5','6','7','8','9','00','01', '02', '03', '04', '05', '06', '07', '08', '09', '10', '11', '12', '13', '14', '15', '16', '17', '18', '19', '20', '21', '22', '23', '24', '25', '26', '27', '28', '29', '30', '31', '32', '33', '34', '35', '36', '37', '38', '39', '40', '41', '42', '43', '44', '45', '46', '47', '48', '49', '50', '51', '52', '53', '54', '55', '56', '57', '58', '59', '60', '61', '62', '63', '64', '65', '66', '67', '68', '69', 'NP', 'NC']

def elegirArchivos():
    global archivos
    textoArchivos = ""
    archivos = fd.askopenfilenames(parent= ventana, title = "Seleccionar promedios base kardex")
    cont=1
    for archivo in archivos:
        nombreArch = archivo.split("/")
        textoArchivos = textoArchivos + str(nombreArch[-1])
        if cont < len(archivos):
            textoArchivos = textoArchivos + " / "
            cont+=1
    mostrarArchivos["text"] = str(textoArchivos)

def crearLista():
    global listaAlumnos
    global listaSeparada
    listaSeparada = []
    listaAlumnos = []
    # asegurar valor por defecto para carrera
    carrera = ["", "Unknown"]

    for archivo in archivos:
        with open(archivo, "r", encoding="utf8") as f:
            contar_continue = 0
            for line in f.readlines():
                if "universidad" in str(line.lower()) and "/" in str(line) and "nuevo" in str(line.lower()):
                    contar_continue = 8
                if contar_continue > 0:
                    contar_continue -= 1
                    if "CARRERA" in line:
                        parts = line.split("CARRERA: ", 1)
                        if len(parts) > 1:
                            carrera = parts
                    continue
                else:
                    if len(line.strip()) > 0:
                        carrera_val = carrera[1] if isinstance(carrera, (list, tuple)) and len(carrera) > 1 else "Unknown"
                        linea = [line, carrera_val]
                        listaAlumnos.append(linea)

    listaSeparada = []
    for alumno in listaAlumnos:
        # separar por espacios (split() quita múltiples espacios automáticamente)
        tokens = str(alumno[0]).replace(",", " ").split()
        # necesitamos al menos: numero, matricula, ... , periodo (ultimo y penúltimo tokens)
        if len(tokens) < 4:
            # línea no válida: omitir
            continue

        numero = tokens[0]
        matricula = tokens[1]
        # periodo es los dos últimos tokens (mantener comportamiento original)
        periodo = tokens[-2] + " " + tokens[-1].rstrip()
        # semestre (si existe)
        semestre = tokens[-4] if len(tokens) >= 4 else ""
        # nombre: tokens entre el índice 2 y los dos últimos
        nombre_parts = [p for p in tokens[2:-2] if len(p) > 1]
        nombre = " ".join(nombre_parts)

        infoAlumnos = [numero, matricula, nombre, semestre, periodo, alumno[1].rstrip()]
        listaSeparada.append(infoAlumnos)

    print(listaSeparada)
    recorrerSiase()


def recorrerSiase():
    egresados = []
    noEgresados = []
    pyautogui.PAUSE=1.5
    time.sleep(4)
    wb = Workbook()
    wb.create_sheet("Egresados")
    wb.create_sheet("No Egresados")
    thin = Side(border_style="thin", color="000000")
    border = Border(top=thin, left=thin, right=thin, bottom=thin)
    fill = PatternFill("solid", fgColor="00969696")
    alignment = Alignment(vertical="center")
    #wb.save(nombreArchivo)
    cont_excelAprob = 2
    cont_excelNoAprob = 2
    # for alumno in listaSeparada:
    #     print(alumno)
    pyautogui.click(pyautogui.locateCenterOnScreen("Imagenes Programa/Reportes.png"))
    pyautogui.move(0,20)
    pyautogui.move(300,0)
    pyautogui.move(300,0)
    pyautogui.click()
    for alumno in listaSeparada:
        pyautogui.typewrite(str(alumno[1]))
        pyautogui.press("enter")
        pyautogui.moveTo(pyautogui.locateCenterOnScreen("Imagenes Programa/Carrera.png"))
        pyautogui.move(100,0)
        pyautogui.click()
        #time.sleep(2)
        if "FISICA" in alumno[5]:
            print("entró fisica")
            pyautogui.click(pyautogui.locateCenterOnScreen("Imagenes Programa/Fisica.png"))
            #pyautogui.click()
        elif "MATEMATICAS" in alumno[5]:
            print("entró matematicas")
            pyautogui.click(pyautogui.locateCenterOnScreen("Imagenes Programa/Matematicas.png"))
            #pyautogui.click()
        elif "ACTUARIA" in alumno[5]:
            print("entró actuaría")
            pyautogui.click(pyautogui.locateCenterOnScreen("Imagenes Programa/Actuaria.png"))
            #pyautogui.click()
        elif "SEGURIDAD" in alumno[5]:
            print("entró lsti")
            pyautogui.click(pyautogui.locateCenterOnScreen("Imagenes Programa/Lsti.png"))
            #pyautogui.click()
        elif "CIENCIAS" in alumno[5]:
            print("entró LCC")
            pyautogui.click(pyautogui.locateCenterOnScreen("Imagenes Programa/Lcc.png"))
            #pyautogui.click()
        elif "MULTIMEDIA" in alumno[5]:
            print("entró LMAD")
            pyautogui.click(pyautogui.locateCenterOnScreen("Imagenes Programa/Lmad.png"))
            #pyautogui.click()
        pyautogui.press("enter")
        pyautogui.click(pyautogui.locateCenterOnScreen("Imagenes Programa/Imprime.png"))
        #r.withdraw()
        #r.clipboard_clear()
        pyautogui.moveTo(pyautogui.locateOnScreen("Imagenes Programa/Matricula.png"))
        pyautogui.drag(0,800,2)
        with pyautogui.hold("ctrl"):
            pyautogui.press("c")
        kardex = ventana.clipboard_get()
        #print(kardex)
        with open("proceso.txt", "w", encoding="utf8") as f:
            f.writelines(kardex)
        alumnoAprobado = False
        print(alumno)
        materias = []
        numLinea = 1
        completo = False
        flag = False
        with open("proceso.txt", "r", encoding="utf8") as f:
            #print("entró leer proceso")
            for line in f.readlines():
                #for fecha in fechas:
                if numLinea == 1:
                    if "ula:" in line:
                        matricula = line.split("ula:",1)
                        matricula = matricula[1].split(" ")
                        matricula = matricula[0].rstrip()
                        print(matricula)
                        if str(matricula) != str(alumno[1]):
                            stringMaterias = "Algo salió mal, revisar manualmente."
                            print("entró break 1:"+str(matricula)+"vs"+str(alumno[1]))
                            fallaron.append(alumno)
                            #flag = True
                            break
                    else:
                        stringMaterias = "Algo salió mal, revisar manualmente."
                        print("entró break 2")
                        fallaron.append(alumno)
                        numLinea+=1
                        #flag = True
                        break
                    # if str(matricula[1]) != str(alumno[1]):
                    #     stringMaterias = "Algo salió mal, revisar manualmente."
                    #     print("entró break 3")
                    #     flag = True
                    #     break
                    numLinea+=1
                if fechas[0] in line or fechas[1] in line:
                    #print(line)
                    #calificacion = line.split(fecha, 1)
                    #calificacion = str(calificacion[1][0:4]).replace(" ","")
                    #print(line, calificacion, len(calificacion))
                    #print("calificación: ", line[-4:])
                    # if "05/"+añoFecha or fecha == "11/"+añoFecha:
                    #     # if calificacion.rstrip() in aprobado:
                    #     #     alumnoAprobado = True
                    #     #     #print("materia aprobada\n")
                    #     # elif calificacion.rstrip() in reprobado:
                    #     #     alumnoAprobado = False
                    #     #     #alumno.extend(line)
                    #     #     #print("materia reprobada\n")
                    #     if line[-4:-1].lstrip() in aprobado:
                    #         alumnoAprobado = True
                    #     elif line[-4:-1].lstrip() in reprobado:
                    #         alumnoAprobado = False
                    #         if line not in materias:
                    #             materias.append(line)
                    #         flag = True
                    #         break
                    #     if line not in materias:
                    #         materias.append(line)
                        # if "?" in line:
                        #     alumnoAprobado = False
                    #elif fecha == "06/"+añoFecha or fecha == "12/"+añoFecha:
                        # if calificacion.rstrip() in aprobado:
                        #     alumnoAprobado = True
                        #     #print("materia aprobada\n")
                        # elif calificacion.rstrip() in reprobado:
                        #     alumnoAprobado = False
                    if line[-4:-1].lstrip() in aprobado:
                        alumnoAprobado = True
                    elif line[-4:-1].lstrip() in reprobado:
                        alumnoAprobado = False
                        completo=True
                        if line not in materias:
                            materias.append(line)
                        break
                    else:
                        alumnoAprobado = False
                        if line not in materias:
                            materias.append(line)
                        completo=True
                        break
                        #flag = True
                    if line not in materias:
                        materias.append(line)
                        # if "?" in line:
                        #     alumnoAprobado = False
                if "fecha de expedi" in line.lower():
                    completo = True
                # if flag == True: 
                #     break
            # if flag == True:
            #     break
        if len(materias) < 1:
            stringMaterias = "Algo salió mal, revisar manualmente."
        else:
            stringMaterias = ""
            for materia in materias:
                stringMaterias += materia
        if completo != True:
            if alumno not in fallaron:
                fallaron.append(alumno)
            stringMaterias = "Algo salió mal, revisar manualmente."
        print("alumno aprobado: ", alumnoAprobado)
        if alumnoAprobado == True:
            egresados.append(alumno)
        elif alumnoAprobado == False:
            noEgresados.append(alumno)
    
        pyautogui.click(pyautogui.locateCenterOnScreen("Imagenes Programa/Salir.png"))
        #pyautogui.click()
        pyautogui.click(pyautogui.locateCenterOnScreen("Imagenes Programa/Cancelar.png"))
        #pyautogui.click()        
        # pyautogui.moveTo(pyautogui.locateCenterOnScreen("Imagenes Programa/SalirBlanco.png"))
        # pyautogui.click()
        ##### Crear hojas en excel
        #wb = load_workbook(nombreArchivo)
        letras = ["A", "B", "C", "D", "E", "F"]
        if len(egresados) == 1:
            sheet = wb["Egresados"]
            sheet.column_dimensions["A"].width = 10
            sheet.column_dimensions["B"].width = 42
            sheet.column_dimensions["C"].width = 45
            sheet.column_dimensions["D"].width = 11
            sheet.column_dimensions["E"].width = 40
            sheet.column_dimensions["F"].width = 100
            sheet["A1"]= "Matrícula"
            sheet["B1"]= "Nombre"
            sheet["C1"]= "Carrera"
            sheet["D1"]= "Semestre"
            sheet["E1"]= "Ingreso"
            sheet["F1"]= "Materias"
            for letra in letras:
                sheet[letra+"1"].fill = fill
                sheet[letra+"1"].border = border

        elif len(noEgresados) == 1:
            sheet = wb["No Egresados"]
            sheet.column_dimensions["A"].width = 10
            sheet.column_dimensions["B"].width = 42
            sheet.column_dimensions["C"].width = 45
            sheet.column_dimensions["D"].width = 11
            sheet.column_dimensions["E"].width = 40
            sheet.column_dimensions["F"].width = 100
            sheet["A1"]= "Matrícula"
            sheet["B1"]= "Nombre"
            sheet["C1"]= "Carrera"
            sheet["D1"]= "Semestre"
            sheet["E1"]= "Ingreso"
            sheet["F1"]= "Materias"
            for letra in letras:
                sheet[letra+"1"].fill = fill
                sheet[letra+"1"].border = border
        try:
            del wb["Sheet"]
        except:
            pass
        ##### Llenar hoja aprobados
        #print(alumno)
        if alumnoAprobado == True:
            sheet = wb["Egresados"]
            sheet["A"+str(cont_excelAprob)]=alumno[1]
            sheet["B"+str(cont_excelAprob)]=alumno[2]
            sheet["C"+str(cont_excelAprob)]=alumno[5]
            sheet["D"+str(cont_excelAprob)]=alumno[3]
            sheet["E"+str(cont_excelAprob)]=alumno[4]
            sheet["F"+str(cont_excelAprob)]=stringMaterias[:-1]
            for letra in letras:
                sheet[letra+str(cont_excelAprob)].border = border
                sheet[letra+str(cont_excelAprob)].alignment = alignment
            sheet["F"+str(cont_excelAprob)].alignment = Alignment(wrap_text=True)
            cont_excelAprob += 1

        if alumnoAprobado == False:
            sheet = wb["No Egresados"]
            sheet["A"+str(cont_excelNoAprob)]=alumno[1]
            sheet["B"+str(cont_excelNoAprob)]=alumno[2]
            sheet["C"+str(cont_excelNoAprob)]=alumno[5]
            sheet["D"+str(cont_excelNoAprob)]=alumno[3]
            sheet["E"+str(cont_excelNoAprob)]=alumno[4]
            sheet["F"+str(cont_excelNoAprob)]=stringMaterias[:-1]
            for letra in letras:
                sheet[letra+str(cont_excelNoAprob)].border = border
                sheet[letra+str(cont_excelNoAprob)].alignment = alignment
            sheet["F"+str(cont_excelNoAprob)].alignment = Alignment(wrap_text=True)
            cont_excelNoAprob += 1
        wb.save(nombreArchivo)
        print(alumno)
    pyautogui.click(pyautogui.locateCenterOnScreen("Imagenes Programa/SalirBlanco.png"))

def rutaGuardar():
    global rutaGuardado
    rutaGuardado = fd.askdirectory()
    print(rutaGuardado)

def parametrosExcel():
    global nombreArchivo, fechas, fallaron, añoFecha
    fallaron =[]
#### Archivos
    try:
        archivos
    except NameError:
        messagebox.showinfo(message = "Por favor, seleccione los archivos de posibles egresados.", title = "Aviso")
        return
#### Nombre excel    
    if nombreExcel.get() == "":
        messagebox.showinfo(message = "Por favor, ingrese un nombre para el excel.", title = "Aviso")
        return
#### Ruta guardado    
    try:
        rutaGuardado
        nombreArchivo = rutaGuardado+"/"+nombreExcel.get()+".xlsx"
        print(nombreArchivo)
        if path.exists(nombreArchivo):
            messagebox.showinfo(message = "Ya existe un archivo con ese nombre, ingrese uno nuevo.", title = "Aviso")
            return
    except NameError:
        messagebox.showinfo(message = "Por favor, seleccione la ruta a guardar el excel.", title = "Aviso")
        return
#### Fecha 
    if año.get() == "":
        messagebox.showinfo(message = "Por favor, ingrese el año.", title = "Aviso")
    else:
        añoFecha = año.get()
    if len(añoFecha) > 2:
        añoFecha = añoFecha[2:]
        print(añoFecha)
#### Periodo escolar
    if seleccionado.get() == "Ene-Jun":
        fechas = ["05/"+añoFecha, "06/"+añoFecha]
    elif seleccionado.get() == "Ago-Dic":
        fechas = ["11/"+añoFecha, "12/"+añoFecha]
    elif seleccionado.get() == " ":
        messagebox.showinfo(message = "Por favor, seleccione el periodo escolar.", title = "Aviso")
    print(fechas)
    
    try:
        crearLista()
        if len(fallaron) == 0:
            pyautogui.alert(text= "Finalizó la ejecución del programa.",title="Aviso", button="Aceptar")
        elif len(fallaron) >= 1:
            pyautogui.alert(text="Finalizó la ejecución del programa.\n\nFalló la ejecución con "+str(len(fallaron))+" alumnos, por favor revise el reporte antes de volver a ejecutar el programa.", title="Aviso", button="Aceptar")
    except pyautogui.FailSafeException:
        if len(fallaron) == 0:
            pyautogui.alert(text= "Se detuvo la ejecución del programa.",title="Aviso", button="Aceptar")
        elif len(fallaron) >= 1:
            pyautogui.alert(text="Se detuvo la ejecución del programa.\n\nFalló la ejecución con "+str(len(fallaron))+" alumnos, por favor revise el reporte antes de volver a ejecutar el programa.", title="Aviso", button="Aceptar")

    


##### Empieza tkinter #####
ventana = tkinter.Tk()
ventana.title("Universidad Autónoma de Nuevo León")
ventana.config(background="#f8f9fa")
ventana.resizable(False,False)
altura = 320
anchura = 550
alt_pantalla = ventana.winfo_screenheight()
anch_pantalla = ventana.winfo_screenwidth()
x = int((anch_pantalla/2) - (anchura/2))
y = int((alt_pantalla/2) - (altura/2))
ventana.geometry("{}x{}+{}+{}".format(anchura, altura,x,y-100))

etiqueta = tkinter.Label(ventana, text = "Automatizador Excel Posibles Egresados", bg = "light grey", bd=2, relief="groove", font="Arial 10")
etiqueta.pack(fill=tkinter.X)

etiquetaArchivos = tkinter.Label(ventana,bg="#f8f9fa", text="Archivos de texto con Posibles Alumnos Egresados", font= "arial 8", anchor="center")
etiquetaArchivos.place(height=15, width=350, x=100, y=35)
mostrarArchivos = tkinter.Message(ventana, bg="white", relief="groove", justify="center", width=390)
mostrarArchivos.place(height=40, width=350, x=50, y=50)
botonArchivos = tkinter.Button(ventana, text = "Seleccionar", command = elegirArchivos, relief="groove", font="Arial 10", bg="#D4D4D4")
botonArchivos.place(height=40, width=100 , x=400, y=50)

etiquetaFrame = tkinter.Label(ventana,bg="#f8f9fa", text="Seleccione la opción deseada", font= "arial 8", anchor="center")
etiquetaFrame.place(height=15, width=180, x=80, y=175)
frame_opciones = Frame(ventana, bg="#f8f9fa", relief="groove", border=2)
frame_opciones.place(height=100, width=180, x=80, y=190)

seleccionado = tkinter.StringVar(frame_opciones, " ")
opcion1 = tkinter.Radiobutton(frame_opciones, text="Enero-Junio", variable=seleccionado, value="Ene-Jun", bg="#f8f9fa")
opcion1.pack()
opcion2 = tkinter.Radiobutton(frame_opciones, text="Agosto-Diciembre",variable=seleccionado, value="Ago-Dic", bg="#f8f9fa")
opcion2.pack() 

etiquetaAño = tkinter.Label(frame_opciones, bg="#f8f9fa", text="Ingrese el año", font= "arial 8", anchor="center")
etiquetaAño.pack()
año = tkinter.Entry(frame_opciones, bg="white",  relief="groove", font="arial 8", justify="center")
año.pack(ipady=2)

etiquetaNombreExcel = tkinter.Label(ventana,bg="#f8f9fa", text="Ingrese el nombre del excel a crear", font= "arial 8", anchor="center")
etiquetaNombreExcel.place(height=15, width=375, x=75, y=110)
boton_ruta = Button(ventana, text="Ruta a guardar", command=rutaGuardar, font="Arial 10",bg="#D4D4D4", relief="groove")
boton_ruta.place(height=30, width=100 , x=400, y=125)
nombreExcel = tkinter.Entry(ventana, bg="white",  relief="groove", font="arial 8", justify="center")
nombreExcel.place(height=30, width=350, x=50, y=125)

crear_excel = Button(ventana, text="Comenzar", command=parametrosExcel, font="Arial 13",bg="#D4D4D4", relief="groove")
crear_excel.place(height=60, width=180, x=290, y=210)

ventana.mainloop()