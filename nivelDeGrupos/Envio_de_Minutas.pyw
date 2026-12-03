from tkinter import Button, Label, Tk, Entry, filedialog, messagebox
import os, time
import tkinter as tk
from openpyxl import load_workbook
from tkinter import *
import fnmatch
import win32com.client as win32
import unicodedata
import string


class Modal:
    def __init__(self,master):
        self.master = master

        self.route = "" #AQUI GUARDAMOS LA RUTA DE LAS CARPETA PRINCIPAL
        self.ficheros = list[str]
        self.ficheroActual = []
        self.clave = ""; #AQUI GUARDAMOS LA CLAVE DEL PROFESOR
        self.email = list[str]
        self.excel = ""
        self.excelActas = ""
        self.i = 0
        self.x = IntVar()
        self.x.set(0)
        self.asunto = ""
        self.activo = 0
            
        master.title("Universidad Autónoma de Nuevo Leon")

        #Escribimos un Titulo
        self.etiquetaTitulo = Label(
            master, 
            text="Buscador de Archivos",
            background="#e9ecef",
            font="arial 22",
            pady=25)
        self.etiquetaTitulo.pack( #Mostrar
            anchor='center',
            fill='x',
            pady=[55,10],
            )

        self.radioButtonMinutas = Radiobutton(
            master,
            text = "Minutas",
            command=self.llenarX1,
            value = 1,
            variable=self.x,
            
        ).pack()
        
        self.radioButtonMinutas = Radiobutton(
            master,
            text = "Actas",
            command = self.llenarX2,
            value = 2,
            variable=self.x,
            
        ).pack()

        #Escribimos un parrafo
        self.etiquetaClave = Label(
            master, 
            text="Ingrese la clave",
            background="#f8f9fa",
            font="arial 12")
        self.etiquetaClave.pack( #Mostrar
            pady=[5,0])

        #Solicitamos la Clave a Buscar
        self.entradaClave = Entry(
            master,
            width=35,
            font='consolas',
            textvariable=self.clave,     
            borderwidth=2,
            relief="groove")
        self.entradaClave.pack( #Mostrar
            pady=0,
            anchor='center')

        #Creamos un Boton 
        self.botonClave = Button(
            master, 
            text="Buscar Archivos",
            command=self.leerClave,
            height=3,
            width=2,
            bg='#D4D4D4',
            relief="groove",
            justify='center',
            font = "arial 12"
            );  
        self.botonClave.place(
            x=200,
            y=262,
            width=200,
            height=50)

       #Creamos el listbox
        self.listaArchivos = Listbox(
            self.master,
            selectmode="multiple",
            activestyle="none",
            relief="groove"
        ) 
        self.listaArchivos.place(
            x=99,
            y=325,
            width=402,
            height=340
        )
        #Creamos boton seleccionar todo
        self.botonTodos = Button(
            master,
            text = "Selecionar \ntodos",
            command=self.seleccionarTodo,
            bg='#D4D4D4',
            relief="groove",
        )
        self.botonTodos.place(
            x=421,
            y=623,
            width=79,
            height=40
        )
##################################################
       
##################################################
        #Buscamos la carpeta 
        self.botonCarpeta = Button(
            master, 
            text="Buscar en:",
            command=self.buscarCarpeta,
            bg='#D4D4D4',
            relief="groove",
            justify='center',
            ); 
        self.botonCarpeta.place(
            x=480,
            y=0,
            width=120,
            height=22)

        self.mostrarCarpeta = Text(
            master, 
            state="disabled",
            height=1,
            width=70, 
            font="consolas 10",
            relief="groove")
        self.mostrarCarpeta.place(
            y=0,
            width=480,
            height=22)

        #Buscamos el Excel
        self.botonExcel = Button(
            master, 
            text="Excel Profesores",
            command=self.buscarExcel,
            bg='#D4D4D4',
            relief="groove",
            justify='center',
            ); 
        self.botonExcel.place(
            x=480,
            y=25,
            width=120,
            height=22)

        self.botonExcelActas = Button(
            master, 
            text="Excel Actas",
            command=self.buscarExcelActas,
            bg='#D4D4D4',
            relief="groove",
            justify='center',
            ); 
        self.botonExcelActas.place(
            x=480,
            y=50,
            width=120,
            height=22)

        self.mostrarExcel = Text(
            master, 
            state="disabled",
            height=1,
            width=70, 
            font="consolas 10",
            relief="groove")
        self.mostrarExcel.place(
            y=25,
            width=480,
            height=22)

        self.mostrarExcelActas = Text(
            master, 
            state="disabled",
            height=1,
            width=70, 
            font="consolas 10",
            relief="groove")
        self.mostrarExcelActas.place(
            y=50,
            width=480,
            height=22)
###################################################
        self.cuadroTexto = Text(
            master, 
            state="disabled",
            font="consolas 10",
            relief="groove")
        self.cuadroTexto.place(
            y=700,
            x=260,
            anchor="center",
            width=320,
            height=60)

        self.botonEnviar = Button(
            master, 
            text="Enviar\ncorreo",
            command=self.elementoSeleccionado,
            bg='#D4D4D4',
            relief="groove",
            font="arial 11"
            );  
        self.botonEnviar.place(
            y=700,
            x=461,
            anchor="center",
            width=80,
            height=60)
        
        self.botonAyuda = Button(
            master,
            text="Ayuda", 
            relief="groove", 
            font="arial 8", 
            justify="center", 
            bg="#D4D4D4", 
            command=self.ayuda
            )
        self.botonAyuda.place(
            height=40, 
            width=50, 
            x=530, 
            y=740
            )

    def seleccionarTodo(self):
        if self.activo % 2 == 0:
            self.listaArchivos.select_set(0,END)
            self.activo = self.activo+1
        elif self.activo % 2 == 1:
            self.listaArchivos.select_clear(0,END)
            self.activo = self.activo+1

    def llenarX1(self):
        self.x.set(1)
        self.asunto = "Minutas"
        #print("X:",self.x)
        print("Asunto:",self.asunto)

    def llenarX2(self):
        self.x.set(2)
        self.asunto = "Actas"
        #print("X:",self.x)
        print("Asunto:",self.asunto)
        
    def leerClave(self):
        self.clave = self.entradaClave.get()
        self.mostrarTexto("Clave: "+ self.clave)
        
        if self.route != '':
            self.email = self.searchDocumentForId(self.route)
            self.crearLista()
        
    def crearLista(self):
        self.listaArchivos.delete(0,END)
        if self.asunto == "Minutas":
            aux = self.email[1]
        elif self.asunto == "Actas":
            aux = self.email[2]
            nuevoAux=[]
            for archivo in aux:
                x = archivo.split("\\")
                nuevoAux.append(x[-1])
            aux = nuevoAux
        print("AUX",aux)
        print("Cantidad de archivos encontrados:",len(aux))
        #print("AUX:",aux)
        for each_item in range(len(aux)):
            self.listaArchivos.insert(END,aux[each_item])
            self.listaArchivos.itemconfig(
                each_item,
                bg = "white")
            #print("SOY EL EACH",each_item)
        self.i = self.i+1

    def buscarCarpeta(self):
        self.route = filedialog.askdirectory()
        if self.route !="":
            self.mostrarCarpeta['state'] = 'normal'
            self.mostrarCarpeta.delete(1.0, tk.END)
            self.mostrarCarpeta.insert(1.0, self.route)
            self.mostrarCarpeta['state'] = 'disabled'
        

    def buscarExcel(self):
        self.excel = filedialog.askopenfilename()
        if self.excel !="":
            self.mostrarExcel['state'] = 'normal'
            self.mostrarExcel.delete(1.0, tk.END)
            self.mostrarExcel.insert(1.0, self.excel)
            self.mostrarExcel['state'] = 'disabled'

    def buscarExcelActas(self):
        self.excelActas = filedialog.askopenfilename()
        if self.excelActas !="":
            self.mostrarExcelActas['state'] = 'normal'
            self.mostrarExcelActas.delete(1.0, tk.END)
            self.mostrarExcelActas.insert(1.0, self.excelActas)
            self.mostrarExcelActas['state'] = 'disabled'
                     

    def mostrarTexto(self, texto):
        self.cuadroTexto['state'] = 'normal'
        self.cuadroTexto.delete(1.0, tk.END)
        self.cuadroTexto.insert(1.0, texto)
        self.cuadroTexto['state'] = 'disabled'


    def elementoSeleccionado(self):
        size = 0
        print("Cantidad de archivos seleccionados:", len(self.listaArchivos.curselection()))
        if self.asunto == "":
            self.mostrarTexto("Por favor seleccione Actas o Minutas")
        
        elif self.asunto == "Minutas":
            print("MINUTAS Seleccionado, se enviarán correos individuales")
            for i in self.listaArchivos.curselection():
                self.enviarEmail(i) #Enviamos solo un archivo por correo                   
        
        elif self.asunto == "Actas":
            print("ACTAS Seleccionado, sen enviarán multiples archivos por correo")
            datos = self.email[0] 
            archivos= datos[2] #todos los archivos encontrados
            apendices=[] #posicion de archivos a enviar
            actas=[]               
            for i in self.listaArchivos.curselection():
                apendices.append(i)
            i=0    
            aux = len(apendices)
            #print(apendices)
            while aux > 0:
                size = size + os.stat(archivos[apendices[i]]).st_size
                #print("SIZE:",size)
                if size >= 26214400:
                    self.enviarEmail(actas)
                    actas=[]
                    size=os.stat(archivos[apendices[i]]).st_size
                #print(i)
                actas.append(archivos[apendices[i]])
                print("Tamaño actas: " + str(len(actas)))
                i=i+1
                if len(actas)==10:
                    #print(actas)
                    self.enviarEmail(actas)
                    actas=[]
                elif aux == 1:
                    #aux = aux-1
                    #print(actas)
                    self.enviarEmail(actas)
                aux = aux-1
        self.clave = ""
        self.listaArchivos.delete(0,END)

    def ayuda(self):
        messagebox.showinfo(message="Funcionamiento:\n\n1. Seleccione la carpeta donde se buscarán los archivos deseados. (Actas de titulación o Minutas de exámenes).\n\n2. Seleccione el archivo Excel que contiene la información de los docentes.\n\n*IMPORTANTE*\n\nEl archivo con los datos de los docentes deberá contener en la columna A debe tener el número de empleado, la columna B el nombre del docente y la columna C el correo universitario del docente.\n\n3. En el caso de envío de Actas: Se deberá seleccionar el Excel que contiene toda la información sobre las actas del periodo escolar a buscar. (La columna que tenga los números de las actas debe tener en primera posición \"No. ACTA\" para que el programa reconozca dónde se ubican).\n\n4. Seleccionar si se trata de envío Minutas o Actas.\n\n5. Ingresar el número de empleado deseado, y hacer clic en el botón de Buscar Archivos. (En el caso de envío de actas el proceso puede tardar más, esperar a que el botón regrese a su forma original).\n\n6. En el cuadro de en medio aparecerán las coincidencias para el número de empleado ingresado, seleccionar las coincidencias que se deseen enviar al docente. (En caso de querer seleccionar todos los archivos, puede hacer clic en el botón de Seleccionar todos).\n\n*Nota* \n\nEn caso de que la cantidad de archivos encontrados sea muy grande, puede hacer scroll sobre los archivos encontrados para poder ver el resto de archivos\n\n7. Una vez seleccionados los archivos que desee mandar, haga clic en el botón Enviar correo. Esperar a que el cuadro a la izquierda de el botón muestre el mensaje Correo Enviado!\n\n*Nota*\n\nSi seleccionó Minutas, se enviarán correos individuales para los archivos seleccionados.\n\nSi seleccionó Actas, se enviarán hasta 10 archivos por cada correo.", title="Ayuda")



##############################################################################

                             #BUSQUEDA DE DOCUMENTOS
          
    def searchDocumentForId(self,route): 
        archivos=[]
        carpetas=[]
        if self.asunto == "Minutas":
            claveArchivo = self.clave
            while len(claveArchivo) < 6:
                        claveArchivo = '0' + claveArchivo
            print("La clave es:",self.clave)
            print("La ruta es:",route)
            print("claveArchivoTEST: ", claveArchivo)
            for path, folder, file in os.walk(route):
                for nombre in file:
                    if fnmatch.fnmatch(nombre, str(claveArchivo)+"-[A-Z]*.pdf"):
                        file_path = os.path.join(path,nombre)
                        carpeta = file_path.split("\\")
                        archivos.append(file_path)
                        carpetas.append(carpeta[-2])
        elif self.asunto == "Actas":
            excel = load_workbook(self.excel)
            empleados = excel.active
            i=1
            listaColumnas = list(string.ascii_uppercase)
            print(listaColumnas)
            actas = []
            while i <= empleados.max_row:
                if str(empleados['A'+str(i)].value) == str(self.clave):
                    nombreEmpleado = empleados['B'+str(i)].value
                i+=1
            nombreBuscar = nombreEmpleado.split(" ")
            if "." in nombreBuscar[0]: 
                nombreBuscar.pop(0)
            nombreBuscar = " ".join(nombreBuscar)
            print(nombreBuscar)

            excelAct = load_workbook(self.excelActas)
            for sheet in excelAct.worksheets:
                for row in sheet.iter_rows(sheet.min_row,sheet.max_row):
                    for cell in row:
                        #print(cell.value)
                        if str(cell.value) == 'No. ACTA':
                            column = str(cell.column)
                            column = listaColumnas[int(column)-1]
                            #print(cell.value, column)
                        #print(cell.column)   
                        #print(sheet[str(column+'1')].value)
                        try:
                            nombreActas = cell.value
                            nombreActas = nombreActas.split(" ")
                            if "." in nombreActas[0]:
                                nombreActas.pop(0)
                            nombreActas =" ".join (nombreActas)
                            print(nombreActas)
                            if nombreActas[-1] == " ":
                                nombreActas = nombreActas[:-1]
                        except:
                            pass
                        if unicodedata.normalize('NFKD', str(nombreActas)).encode('ASCII', 'ignore') == unicodedata.normalize('NFKD', nombreBuscar).encode('ASCII', 'ignore') and 'column' in locals():
                            print('entró', sheet, column, cell.row)
                            #input('')
                            columna = str(cell.column)
                            columna = listaColumnas[int(columna)-1]
                            #if sheet[str(columna)+'1'].value == 'PRESIDENTE':
                            rowNumber = str(cell.row)
                            print(rowNumber, cell.value, 'Actas', sheet[str(column)+str(rowNumber)].value)
                            #input('Espacio')
                            actas.append(sheet[str(column)+str(rowNumber)].value)
            for acta in actas:
                claveArchivo = acta
                # while len(claveArchivo) < 6:
                #             claveArchivo = '0' + claveArchivo
                print("La clave es:",self.clave)
                print("La ruta es:",route)
                for path, folder, file in os.walk(route):
                    for nombre in file:
                        if fnmatch.fnmatch(nombre, str(claveArchivo)+".pdf"):
                            file_path = os.path.join(path,nombre)
                            carpeta = file_path.split("\\")
                            archivos.append(file_path)
                            carpetas.append(carpeta[-2])
        #print("X:",self.x)
        print("LOS ARCHIVOS SON:",archivos,"\n")
        print("LAS CARPETAS SON:",carpetas,"\n")
        self.email = self.datosEmpleado(self.clave, archivos)
        return self.email,carpetas,archivos

    def datosEmpleado(self, clave, archivos):
        while True:
            excel = load_workbook(self.excel)
            nombreEmpleado = ''
            #print(len(archivos))
            #self.asunto == "Minutas":
            i = 1
            empleados = excel['Profesores']
            while i <= empleados.max_row:
                if str(empleados['A'+str(i)].value) == str(clave):
                    nombreEmpleado = empleados['B'+str(i)].value
                    correo = empleados['C'+str(i)].value
                i+=1
            # elif self.asunto == "Actas":
            #     i=1
            #     empleados = excel['Profesores']
            #     while i <= empleados.max_row:
            #         if str(empleados['A'+str(i)].value) == str(clave):
            #             nombreEmpleado = empleados['B'+str(i)].value
            #             correo = empleados['C'+str(i)].value
            #             print(correo, nombreEmpleado)
            #         i+=1
            #     actas=[]
            #     for sheet in excel.worksheets:
            #        for row in sheet.iter_rows('C{}:C{}'.format(sheet.min_row,sheet.max_row)):
            #             for cell in row:
            #                 if row.value == 'No. ACTA':
            #                     column= str(row[0].column)
            #                 if unicodedata.normalize('NFKD', cell.value).encode('ASCII', 'ignore') == unicodedata.normalize('NFKD', nombreEmpleado).encode('ASCII', 'ignore'):
            #                     rowNumber = str(row[0].row)
            #                     print(rowNumber)
            #                     actas.append(sheet[column,rowNumber].value)
            #     archivos = actas
                    # i = 1
                    # while i <= sheet.max_row:
                    #     if unicodedata.normalize('NFKD', str(sheet['O'+str(i)].value)).encode('ASCII', 'ignore') == unicodedata.normalize('NFKD', nombreEmpleado).encode('ASCII', 'ignore'):
                    #         actas.append(sheet["R"+str(i)])
                    #     i+=1
                # print(actas)
            if nombreEmpleado != '' and len(archivos) == 1:
                self.mostrarTexto('Se encontró '+ str(len(archivos))+ ' archivo para '+ str(nombreEmpleado))
                break
            elif nombreEmpleado != '' and len(archivos) > 1:
                self.mostrarTexto('Se encontraron '+ str(len(archivos))+ ' archivos para '+ str(nombreEmpleado))
                break
            elif nombreEmpleado != '' and len(archivos) == 0:
                self.mostrarTexto('No se encontraron archivos para ' + str(nombreEmpleado)+ ', ingrese otro número de empleado: ')                
                break
            elif nombreEmpleado == '' and len(archivos) > 0:
                self.mostrarTexto('Se encontraron '+ str(len(archivos))+ ' archivo(s) para el Número de empleado '+ str(clave)+ ', pero no encontramos sus datos.')
                break 
            else:
                self.mostrarTexto('No se encontraron coincidencias, por favor ingrese un número de empleado válido: ')
                break
        return nombreEmpleado, correo, archivos

    def enviarEmail(self, posicion):
        if(self.clave != ""):
            datos = self.email[0]
            outlook = win32.Dispatch('outlook.application')
            mail = outlook.CreateItem(0)

            #mail.Subject = self.asunto + " " + datos[0]
            mail.Subject = "DEPARTAMENTO ESCOLAR FCFM"
            mail.To = datos[1]
            # mail.Body = 'Buen día,\n\nPor medio del presente reciba un cordial saludo y a su vez, me permito compartirle los documentos solicitados al Departamento de Escolar.\n\nSin otro asunto que atender, quedo de Usted para cualquier aclaración o duda al respecto.'
            
            if self.asunto == "Actas": 
                print("Estoy en Actas")
                mail.Subject = "ACTAS - DEPARTAMENTO ESCOLAR FCFM"
                mail.Body = 'Buen día,\n\nPor medio del presente reciba un cordial saludo y a su vez, me permito compartirle las Actas solicitadas al Departamento de Escolar.\n\nSin otro asunto que atender, quedo de Usted para cualquier aclaración o duda al respecto.'
                archivos = posicion
                paths = []
                for archivo in archivos:
                    if archivo not in paths:
                        paths.append(archivo)
                        #print(attachment)
                        mail.Attachments.Add(archivo)  
            elif self.asunto == "Minutas":
                mail.Subject = "MINUTAS - DEPARTAMENTO ESCOLAR FCFM"
                mail.Body = 'Buen día,\n\nPor medio del presente reciba un cordial saludo y a su vez, me permito compartirle las Minutas solicitadas al Departamento de Escolar.\n\nSin otro asunto que atender, quedo de Usted para cualquier aclaración o duda al respecto.'
                archivos = datos[2]
                #print(archivos[posicion])
                mail.Attachments.Add(archivos[posicion])     
        
            mail.Send()
            
            print('Correo enviado!')
        self.mostrarTexto('Correo enviado!')
        time.sleep(1) 
        

####################################################################################

#Configuraciones Basicas de la Ventana
root = Tk()
width = 600 
height = 800
altura_pantalla = root.winfo_screenheight()
anchura_pantalla = root.winfo_screenwidth()
#print(f"Altura: {height}\nAnchura: {width}\nAltura de pantalla: {altura_pantalla}\nAnchura de pantalla: {anchura_pantalla}")
x = (anchura_pantalla // 2) - (width//2)
y = (altura_pantalla//2) - (height//2)
root.geometry(f"+{x}+{y}")
root.minsize(width,height)
root.maxsize(width,height)
root.config(background= "#f8f9fa")

miVentana = Modal(root)
root.mainloop()
