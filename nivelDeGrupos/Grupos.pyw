#Falta separar por funciones para mejor estructura (por el momento el código hace todo al mismo tiempo)
from tkinter.filedialog import askdirectory, askopenfilename, askopenfilenames
import pyautogui, sys
import openpyxl 
import time
import easygui
from tkinter import messagebox 
from datetime import datetime

#Ubicacion del excel
pyautogui.alert("Ingrese la ubicacion del Archivo de Excel")
path = askopenfilename(filetypes=[("Excel files", ".xlsx .xls")])
wb_obj = openpyxl.load_workbook(path) 

#Declaraciones y Avisos
sheet_obj = wb_obj.active #guardamos la hoja de trabajo activa 
m_row = sheet_obj.max_row #maximo numero de Filas del archivo a trabajar
m_col = sheet_obj.max_column #maximo numero de Columnas del archivo a trabajar

planInput=str(easygui.enterbox("Ingrese aqui el plan de estudios a ingresar", title="Plan"))
print("Este es el plan que ingreso al textbox: ",planInput)
   
#Imagenes necesarias para mover el programa
#En caso de cambios de la ruta, actualizarlas
NIVEL_ACADEMICO = r'C:\Users\DELL\Desktop\Programas Alex\Menu Principal\IMGSRECO\nivelAcademico.png'
GRADO_ACADEMICO = r'C:\Users\DELL\Desktop\Programas Alex\Menu Principal\IMGSRECO\gradoAcademico.png'
MODALIDAD = r'C:\Users\DELL\Desktop\Programas Alex\Menu Principal\IMGSRECO\modalidad.png'
PLAN_ESTUDIO = r'C:\Users\DELL\Desktop\Programas Alex\Menu Principal\IMGSRECO\planEstudio.png'
TIPO_PERIODO = r'C:\Users\DELL\Desktop\Programas Alex\Menu Principal\IMGSRECO\tipoPeriodo.png'
PERIODO_ESCOLAR = r'C:\Users\DELL\Desktop\Programas Alex\Menu Principal\IMGSRECO\periodoEscolar.png'
TIPO_INSCRIPCION = r'C:\Users\DELL\Desktop\Programas Alex\Menu Principal\IMGSRECO\tipoInscripcion.png'
CARRERA = r'C:\Users\DELL\Desktop\Programas Alex\Menu Principal\IMGSRECO\carrera.png'
PAQUETE = r'C:\Users\DELL\Desktop\Programas Alex\Menu Principal\IMGSRECO\paquete.png'
NO_FASE = r'C:\Users\DELL\Desktop\Programas Alex\Menu Principal\IMGSRECO\noFase.png'
MATERIA = r'C:\Users\DELL\Desktop\Programas Alex\Menu Principal\IMGSRECO\materia.png'
GRUPO = r'C:\Users\DELL\Desktop\Programas Alex\Menu Principal\IMGSRECO\grupo.png'
IDIOMA = r'C:\Users\DELL\Desktop\Programas Alex\Menu Principal\IMGSRECO\idioma.png'
TIPO_OFERTA = r'C:\Users\DELL\Desktop\Programas Alex\Menu Principal\IMGSRECO\tipoOferta.png'
UTILIZA_PLAT = r'C:\Users\DELL\Desktop\Programas Alex\Menu Principal\IMGSRECO\utilizaPlat.png'
HERRAMIENTA = r'C:\Users\DELL\Desktop\Programas Alex\Menu Principal\IMGSRECO\herramienta.png'
GRUPO_COMP = r'C:\Users\DELL\Desktop\Programas Alex\Menu Principal\IMGSRECO\grupoComp.png'
GRUPO_EQUIV = r'C:\Users\DELL\Desktop\Programas Alex\Menu Principal\IMGSRECO\grupoEquiv.png'
EMPLEADO = r'C:\Users\DELL\Desktop\Programas Alex\Menu Principal\IMGSRECO\IMGSRECO\empleado.png'
SALON = r'C:\Users\DELL\Desktop\Programas Alex\Menu Principal\IMGSRECO\salon.png'
DIAS = r'C:\Users\DELL\Desktop\Programas Alex\Menu Principal\IMGSRECO\dias.png'
HORA = r'C:\Users\DELL\Desktop\Programas Alex\Menu Principal\IMGSRECO\hora.png'
ERROR = r'C:\Users\DELL\Desktop\Programas Alex\Menu Principal\IMGSRECO\error.png'


def switch_modalidad(case):
    if case == str(420):
        mod = str(1)
        return mod
    elif case == str(430):
        mod = str(4)
        return mod
    elif case == str(440):
        mod = str(5)
        return mod
    else:
        mod = "N/E"
        return mod

#Funcion para obtener el plan
def switch_plan(case):
    if case == str(2009):
        valor = str(401)
        return valor
    elif case == str(2015):
        valor = str(420)
        return valor
    elif case == str(2021):
        valor = str(430)
        return valor
    elif case == str(2022):
        valor = str(440)
        return valor
    else:
        valor = "N/E"
        return valor

#Obtener tipo de oferta segun presencial o en linea
def switch_oferta(case):
    if case == "EN LINEA":
        valor = "02"
        return valor
    elif case == "PRESENCIAL":
        valor = "01"
        return valor
    else:
        valor = "N/E"
        return valor

#Obtener lista de dias por frecuencia
def generar_lista_dias(frec):
    if frec == "L-V":
        frecLV = "LU,MA,MI,JU y VI"
        resultado = [palabra.strip() for palabra in frecLV.replace('y', ',').split(',')]
    else:
        resultado = [palabra.strip() for palabra in frec.replace('y', ',').split(',')]
    return(resultado)

#Cambiar los horarios según código
def reemplazar_horarios(horarios, diccionario):
    #quiero reemplazar horarios que esta formato tipo M2, V1, V4 etc y el diccionario tiene los codigos de los horarios la salida debe ser 0700-0730, 1200-1230, etc
    formato_entrada = '%I:%M %p' #formato de entrada
    formato_salida = '%H%M' #formato de salida
    resultados = []
    
    for rango_horario in horarios.split(','):
        inicio, fin = map(lambda x: datetime.strptime(x.strip(), formato_entrada).strftime(formato_salida), rango_horario.split('-'))
        
        # Buscar los códigos correspondientes en el diccionario
        codigo_inicio = diccionario.get(inicio, '')
        codigo_fin = diccionario.get(fin, '')
        
        # Combinar los códigos obtenidos
        resultado = f'{codigo_inicio}-{codigo_fin}'
        resultados.append(resultado)
    
    # Devolver un objeto con la lista de resultados
    return resultados

#Lista de aulas por materia
def lista_aulas(aula):
    aulas = [s.strip() for s in aula.split(',')]
    return aulas

def checkerror(i):
    time.sleep(0.15)
    try:
        pyautogui.locateOnScreen(ERROR)
        mensaje = f"Error, cerrando en fila {i} del archivo de Excel"
        print(f"Cerrando en fila {i} del archivo de Excel")
        messagebox.showinfo("Aviso", mensaje)
        sys.exit()
    except:
        pass

def noEncontrado():
    print("Error al encontrar un campo, favor de reacomodar la pantalla correctamente y reintentar abrir el programa")
    mensaje = f"Error al encontrar un campo, favor de reacomodar la pantalla correctamente y reintentar abrir el programa"
    messagebox.showinfo("Aviso", mensaje)
    sys.exit()

def noEncontradoFor(i):
    print("Error al encontrar un campo, favor de reacomodar la pantalla correctamente y reintentar abrir el programa")
    mensaje = f"Error al encontrar un campo, favor de reacomodar la pantalla correctamente y reintentar abrir el programa. Cerrando en fila {i} del archivo de Excel"
    messagebox.showinfo("Aviso", mensaje)
    sys.exit()

#Constantes
nivAcademico = "02"
gradoAcademico = "03" 
modalidad = switch_modalidad(planInput)
planestudio = planInput
tipodeperiodo="01" 
periodoesc="350" #cambiar este apartado en caso de usar en un nuevo semestre
tipoinsc="01" 
carrera ="00" 
paquete="0000"
no_fase="01"
idioma="00"
TipoDeOfer="01" 
Ut_plataforma=True 
Htta="05" 
GrpoComp=False 
GrpoEquiv=False 


#contadores
countMats = 0 #para contar cuantas materias son por registrar segun el plan
countRegistradas=0  #para contar las materias registradas por el programa
countErrores=0  #para usar si queremos contar las materias que no fueron registradas exitosamcleente

try:
    if pyautogui.locateOnScreen(NIVEL_ACADEMICO):
        pyautogui.moveTo(pyautogui.locateCenterOnScreen(NIVEL_ACADEMICO))
        pyautogui.move(70, 0, 0)
        print(f"Nivel academico: {nivAcademico}")
        pyautogui.click()
        pyautogui.typewrite(nivAcademico)
        pyautogui.press("Enter")
    else:
        noEncontrado()
except pyautogui.ImageNotFoundException:
    pyautogui.alert("No se pudo encontrar la imagen NIVEL_ACADEMICO en la pantalla.")
    #termina el programa
    sys.exit()

if pyautogui.locateOnScreen(GRADO_ACADEMICO):
    pyautogui.moveTo(pyautogui.locateCenterOnScreen(GRADO_ACADEMICO))
    pyautogui.move(65, 0, 0)
    print(f"Grado academico: {gradoAcademico}")
    pyautogui.click()
    pyautogui.typewrite(gradoAcademico)
    pyautogui.press("Enter")
else:
    noEncontrado()

if pyautogui.locateOnScreen(MODALIDAD): 
    pyautogui.moveTo(pyautogui.locateCenterOnScreen(MODALIDAD))
    pyautogui.move(43, 0, 0)
    print(f"Modalidad: {modalidad}")
    pyautogui.click()
    pyautogui.typewrite(modalidad)
    pyautogui.press("Enter")
else:
    noEncontrado()

if pyautogui.locateOnScreen(PLAN_ESTUDIO):
    pyautogui.moveTo(pyautogui.locateCenterOnScreen(PLAN_ESTUDIO))
    pyautogui.move(65, 0, 0)
    print(f"Plan: {planestudio}")
    pyautogui.click()
    pyautogui.typewrite(planestudio)
    pyautogui.press("Enter")
else:
    noEncontrado()

if pyautogui.locateOnScreen(TIPO_PERIODO):
    pyautogui.moveTo(pyautogui.locateCenterOnScreen(TIPO_PERIODO))
    pyautogui.move(55, 0, 0)
    print(f"Tipo de Periodo: {tipodeperiodo}")
    pyautogui.click()
    pyautogui.typewrite(tipodeperiodo)
    pyautogui.press("Enter")
else:
    noEncontrado()

if pyautogui.locateOnScreen(PERIODO_ESCOLAR):
    pyautogui.moveTo(pyautogui.locateCenterOnScreen(PERIODO_ESCOLAR))
    pyautogui.move(60, 0, 0)
    print(f"Periodo Escolar {periodoesc}")
    pyautogui.click()
    pyautogui.typewrite(periodoesc)
    pyautogui.press("Enter")
else:
    noEncontrado()

if pyautogui.locateOnScreen(TIPO_INSCRIPCION):
    pyautogui.moveTo(pyautogui.locateCenterOnScreen(TIPO_INSCRIPCION))
    pyautogui.move(65, 0, 0)
    print(f"Tipo de Inscripcion: {tipoinsc}")
    pyautogui.click()
    pyautogui.typewrite("01")
    pyautogui.press("Enter")
else:
    noEncontrado()


'''
if pyautogui.locateOnScreen(CARRERA):
    pyautogui.moveTo(pyautogui.locateCenterOnScreen(CARRERA))
    pyautogui.move(45, 0, 0)
    print(f"Carrera: {carrera}")
    pyautogui.click()
    pyautogui.typewrite(carrera)
    pyautogui.press("Enter")
else:
    noEncontrado()
'''

#Recorrer el excel para contar cuantas materias hay por registrar
for i in range(2, m_row + 1):  #inicio de Lectura desde la fila 12
    plan = (sheet_obj.cell(row = i, column = 1))
    planE = (switch_plan(str(plan.value)))

    grup = sheet_obj.cell(row = i, column = 4)
    grupo = f"0{grup.value}"
    if planE == planInput:
        if not grupo.endswith("-E "):
            countMats += 1
pyautogui.alert(f"El plan {planInput} tiene {countMats} materias para registrar (No equivalentes '-E')")

#Recorrer el excel para obtener los datos de todas las materias para registrar
for i in range(2, m_row + 1):
    listaHorarios = []  #inicio de Lectura desde la fila 12
    clav = sheet_obj.cell(row = i, column = 3)
    claveMateria = str(clav.value)
    grup = sheet_obj.cell(row = i, column = 4)
    grupo = str(grup.value)
    plan = sheet_obj.cell(row = i, column = 1)
    planE = (switch_plan(str(plan.value)))
    matNombre = sheet_obj.cell(row = i, column = 21)
    nombreMateria = str(matNombre.value)
    modalidadExcel = sheet_obj.cell(row = i, column = 5)
    tipoOferta = switch_oferta(str(modalidadExcel.value))
    print(tipoOferta)
    empleadoExcel = sheet_obj.cell(row = i, column = 6)
    noEmpleado = str(empleadoExcel.value)
    frecExcel = sheet_obj.cell(row = i, column = 8)
    frecuencia = str(frecExcel.value)
    aulaExcel = sheet_obj.cell(row = i, column = 7)
    aula = str(aulaExcel.value)
    for j in range(9, 19):
        horarioExcel = sheet_obj.cell(row=i, column=j)
        if horarioExcel.value is not None:
            listaHorarios.append(str(horarioExcel.value))

    if(planE == planInput):
        if not grupo.endswith("-E "):
            print("entro")
            listaAulas = lista_aulas(aula)
            listaDias = generar_lista_dias(frecuencia)
            

            if pyautogui.locateOnScreen(PAQUETE):
                pyautogui.moveTo(pyautogui.locateCenterOnScreen(PAQUETE))
                pyautogui.move(45, 0, 0)
                print(f"Paquete: {paquete}")
                pyautogui.click()
                pyautogui.typewrite(paquete)
                pyautogui.press("Enter")
                checkerror(i)
            else:
                noEncontradoFor(i)

            if pyautogui.locateOnScreen(NO_FASE):
                pyautogui.moveTo(pyautogui.locateCenterOnScreen(NO_FASE))
                pyautogui.move(40, 0, 0)
                print(f"No. Fase: {no_fase}")
                pyautogui.typewrite(no_fase)
                pyautogui.press("Enter")
                checkerror(i)
            else:
                noEncontradoFor(i)
                        
            if pyautogui.locateOnScreen(MATERIA):
                pyautogui.moveTo(pyautogui.locateCenterOnScreen(MATERIA))
                pyautogui.move(55, 0, 0)
                print(f"{claveMateria}: {nombreMateria}")
                pyautogui.click()
                pyautogui.typewrite(claveMateria)
                pyautogui.press("Enter")
                checkerror(i)
            else:
                noEncontradoFor(i)

            if pyautogui.locateOnScreen(GRUPO):
                pyautogui.moveTo(pyautogui.locateCenterOnScreen(GRUPO))
                pyautogui.move(42, 0, 0)
                print(f"Grupo: {grupo}")
                pyautogui.typewrite(grupo)
                pyautogui.press("Enter")
                checkerror(i)
            else:
                noEncontradoFor(i)

            if pyautogui.locateOnScreen(IDIOMA):
                pyautogui.moveTo(pyautogui.locateCenterOnScreen(IDIOMA))
                pyautogui.move(45, 0, 0)
                print(f"Idioma: {idioma}")
                pyautogui.click()
                pyautogui.typewrite(idioma)
                pyautogui.press("Enter")
                checkerror(i)
            else:
                noEncontradoFor(i)

            if pyautogui.locateOnScreen(TIPO_OFERTA):
                pyautogui.moveTo(pyautogui.locateCenterOnScreen(TIPO_OFERTA))
                pyautogui.move(63, 0, 0)
                print(f"Tipo de oferta: {TipoDeOfer}")
                pyautogui.click()
                pyautogui.typewrite(TipoDeOfer)
                pyautogui.press("Enter")
                checkerror(i)
            else:
                noEncontradoFor(i)

            if pyautogui.locateOnScreen(UTILIZA_PLAT):
                pyautogui.moveTo(pyautogui.locateCenterOnScreen(UTILIZA_PLAT))
                if Ut_plataforma == False:
                    pyautogui.move(63, 0, 0)
                else:
                    pyautogui.move(75, 0, 0)
                print(f"Utiliza plataforma? {Ut_plataforma}")
                pyautogui.click()
                pyautogui.press("Enter")
                checkerror(i)
            else:
                noEncontradoFor(i)

            if pyautogui.locateOnScreen(HERRAMIENTA):
                pyautogui.moveTo(pyautogui.locateCenterOnScreen(HERRAMIENTA))
                pyautogui.move(55, 0, 0)
                print(f"Herramienta: {Htta}")
                pyautogui.click()
                pyautogui.typewrite(Htta)
                pyautogui.press("Enter")
                checkerror(i)
            else:
                noEncontradoFor(i)

            if pyautogui.locateOnScreen(GRUPO_COMP):
                pyautogui.moveTo(pyautogui.locateCenterOnScreen(GRUPO_COMP))
                pyautogui.move(59, 0, 0)
                print(f"Grupo compartido? {GrpoComp}")
                pyautogui.click()
                pyautogui.typewrite(carrera)
                pyautogui.press("Enter")
                checkerror(i)
            else:
                noEncontradoFor(i)

            if pyautogui.locateOnScreen(GRUPO_EQUIV):
                pyautogui.moveTo(pyautogui.locateCenterOnScreen(GRUPO_EQUIV))
                pyautogui.move(47, 0, 0)
                print(f"Grupo equivalente? {GrpoEquiv}")
                pyautogui.click()
                pyautogui.typewrite(carrera)
                pyautogui.press("Enter")
                checkerror(i)
            else:
                noEncontradoFor(i)

            if pyautogui.locateOnScreen(EMPLEADO):
                pyautogui.moveTo(pyautogui.locateCenterOnScreen(EMPLEADO))
                pyautogui.move(60, 0, 0)
                print(f"No. Empleado: {noEmpleado}")
                pyautogui.click()
                pyautogui.typewrite(carrera)
                pyautogui.press("Enter")
                checkerror(i)
            else:
                noEncontradoFor(i)
'''
            if len(listaAulas) == 1:
                if len(listaHorarios) == 1:
                    print(f"Materia {nombreMateria} con clave {claveMateria} grupo {grupo} con oferta {tipoOferta} es impartida por empleado no. {noEmpleado}")

                    for d in listaDias:
                        print(f"En el aula {listaAulas[0]} el día {d} en horario de: {listaHorarios[0]}")
                        if pyautogui.locateOnScreen(SALON):
                            pyautogui.moveTo(pyautogui.locateCenterOnScreen(SALON))
                            pyautogui.move(55, 0, 0)
                            print(f"Aula: {listaAulas[0]}")
                            pyautogui.click()
                            pyautogui.typewrite(carrera)
                            pyautogui.press("Enter")
                            checkerror(i)
                        else:
                            noEncontradoFor(i)

                        if pyautogui.locateOnScreen(DIAS):
                            pyautogui.moveTo(pyautogui.locateCenterOnScreen(DIAS))
                            if d == "LU":
                                pyautogui.move(-60, 20, 0)
                                pyautogui.click()
                                print(f"Dia: {d}")     
                                if pyautogui.locateOnScreen(HORA):
                                    pyautogui.moveTo(pyautogui.locateCenterOnScreen(HORA))
                                    pyautogui.move(50, 0, 0)
                                    print(f"Hora: {listaHorarios[0]}")
                                    pyautogui.click()
                                    pyautogui.typewrite(carrera)
                                    pyautogui.press("Enter")
                                    checkerror(i)

                            elif d == "MA":
                                pyautogui.move(-41, 20, 0)
                                pyautogui.click()
                                print(f"Dia: {d}")     
                                if pyautogui.locateOnScreen(HORA):
                                    pyautogui.moveTo(pyautogui.locateCenterOnScreen(HORA))
                                    pyautogui.move(50, 0, 0)
                                    print(f"Hora: {listaHorarios[0]}")
                                    pyautogui.click()
                                    pyautogui.typewrite(carrera)
                                    pyautogui.press("Enter")
                                    checkerror(i)

                            elif d == "MI":
                                pyautogui.move(-16, 20, 0)
                                pyautogui.click()
                                print(f"Dia: {d}")     
                                if pyautogui.locateOnScreen(HORA):
                                    pyautogui.moveTo(pyautogui.locateCenterOnScreen(HORA))
                                    pyautogui.move(50, 0, 0)
                                    print(f"Hora: {listaHorarios[0]}")
                                    pyautogui.click()
                                    pyautogui.typewrite(carrera)
                                    pyautogui.press("Enter")
                                    checkerror(i)
                                
                            elif d == "JU":
                                pyautogui.move(9, 20, 0)
                                pyautogui.click()
                                print(f"Dia: {d}")     
                                if pyautogui.locateOnScreen(HORA):
                                    pyautogui.moveTo(pyautogui.locateCenterOnScreen(HORA))
                                    pyautogui.move(50, 0, 0)
                                    print(f"Hora: {listaHorarios[0]}")
                                    pyautogui.click()
                                    pyautogui.typewrite(carrera)
                                    pyautogui.press("Enter")
                                    checkerror(i)

                            elif d == "VI":
                                pyautogui.move(33, 20, 0)
                                pyautogui.click()
                                print(f"Dia: {d}")     
                                if pyautogui.locateOnScreen(HORA):
                                    pyautogui.moveTo(pyautogui.locateCenterOnScreen(HORA))
                                    pyautogui.move(50, 0, 0)
                                    print(f"Hora: {listaHorarios[0]}")
                                    pyautogui.click()
                                    pyautogui.typewrite(carrera)
                                    pyautogui.press("Enter")
                                    checkerror(i)

                            elif d == "SA":
                                pyautogui.move(44, 20, 0)
                                pyautogui.click()
                                print(f"Dia: {d}")     
                                if pyautogui.locateOnScreen(HORA):
                                    pyautogui.moveTo(pyautogui.locateCenterOnScreen(HORA))
                                    pyautogui.move(50, 0, 0)
                                    print(f"Hora: {listaHorarios[0]}")
                                    pyautogui.click()
                                    pyautogui.typewrite(carrera)
                                    pyautogui.press("Enter")
                                    checkerror(i)
                        else:
                            noEncontradoFor(i)
                    
                    print("------------------------------------------------------------------------------")
                    countRegistradas+=1                    
                else:
                    y=0
                    print(f"Materia {nombreMateria} con clave {claveMateria} grupo {grupo} con oferta {tipoOferta} es impartida por empleado no. {noEmpleado}")

                    for h in listaHorarios:
                        print(f"En el aula {listaAulas[0]} el día {listaDias[y]} en horario de: {h}")
                        if pyautogui.locateOnScreen(SALON):
                            pyautogui.moveTo(pyautogui.locateCenterOnScreen(SALON))
                            pyautogui.move(55, 0, 0)
                            print(f"Aula: {listaAulas[0]}")
                            pyautogui.click()
                            pyautogui.typewrite(carrera)
                            pyautogui.press("Enter")
                            checkerror(i)
                        else:
                            noEncontradoFor(i)

                        if pyautogui.locateOnScreen(DIAS):
                            pyautogui.moveTo(pyautogui.locateCenterOnScreen(DIAS))
                            if listaDias[y] == "LU":
                                pyautogui.move(-60, 20, 0)
                                pyautogui.click()
                                print(f"Dia: {listaDias[y]}")     
                                if pyautogui.locateOnScreen(HORA):
                                    pyautogui.moveTo(pyautogui.locateCenterOnScreen(HORA))
                                    pyautogui.move(50, 0, 0)
                                    print(f"Hora: {h}")
                                    pyautogui.click()
                                    pyautogui.typewrite(carrera)
                                    pyautogui.press("Enter")
                                    checkerror(i)

                            elif listaDias[y] == "MA":
                                pyautogui.move(-41, 20, 0)
                                pyautogui.click()
                                print(f"Dia: {listaDias[y]}")     
                                if pyautogui.locateOnScreen(HORA):
                                    pyautogui.moveTo(pyautogui.locateCenterOnScreen(HORA))
                                    pyautogui.move(50, 0, 0)
                                    print(f"Hora: {h}")
                                    pyautogui.click()
                                    pyautogui.typewrite(carrera)
                                    pyautogui.press("Enter")
                                    checkerror(i)

                            elif listaDias[y] == "MI":
                                pyautogui.move(-16, 20, 0)
                                pyautogui.click()
                                print(f"Dia: {listaDias[y]}")     
                                if pyautogui.locateOnScreen(HORA):
                                    pyautogui.moveTo(pyautogui.locateCenterOnScreen(HORA))
                                    pyautogui.move(50, 0, 0)
                                    print(f"Hora: {h}")
                                    pyautogui.click()
                                    pyautogui.typewrite(carrera)
                                    pyautogui.press("Enter")
                                    checkerror(i)
                                
                            elif listaDias[y] == "JU":
                                pyautogui.move(9, 20, 0)
                                pyautogui.click()
                                print(f"Dia: {listaDias[y]}")     
                                if pyautogui.locateOnScreen(HORA):
                                    pyautogui.moveTo(pyautogui.locateCenterOnScreen(HORA))
                                    pyautogui.move(50, 0, 0)
                                    print(f"Hora: {h}")
                                    pyautogui.click()
                                    pyautogui.typewrite(carrera)
                                    pyautogui.press("Enter")
                                    checkerror(i)

                            elif listaDias[y] == "VI":
                                pyautogui.move(33, 20, 0)
                                pyautogui.click()
                                print(f"Dia: {listaDias[y]}")     
                                if pyautogui.locateOnScreen(HORA):
                                    pyautogui.moveTo(pyautogui.locateCenterOnScreen(HORA))
                                    pyautogui.move(50, 0, 0)
                                    print(f"Hora: {h}")
                                    pyautogui.click()
                                    pyautogui.typewrite(carrera)
                                    pyautogui.press("Enter")
                                    checkerror(i)

                            elif listaDias[y] == "SA":
                                pyautogui.move(44, 20, 0)
                                pyautogui.click()
                                print(f"Dia: {listaDias[y]}")     
                                if pyautogui.locateOnScreen(HORA):
                                    pyautogui.moveTo(pyautogui.locateCenterOnScreen(HORA))
                                    pyautogui.move(50, 0, 0)
                                    print(f"Hora: {h}")
                                    pyautogui.click()
                                    pyautogui.typewrite(carrera)
                                    pyautogui.press("Enter")
                                    checkerror(i)
                        else:
                            noEncontradoFor(i)
                        y+=1
                    print("------------------------------------------------------------------------------")
                    countRegistradas+=1
            else:
                print(f"Materia {nombreMateria} con clave {claveMateria} grupo {grupo} con oferta {tipoOferta} impartida por empleado no. {noEmpleado}")
                if len(listaHorarios) == 1:
                    y=0
                    for a in listaAulas:
                        print(f"En el aula {a} el día {listaDias[y]} en horario de: {listaHorarios[0]}")
                        if pyautogui.locateOnScreen(SALON):
                            pyautogui.moveTo(pyautogui.locateCenterOnScreen(SALON))
                            pyautogui.move(55, 0, 0)
                            print(f"Aula: {a}")
                            pyautogui.click()
                            pyautogui.typewrite(carrera)
                            pyautogui.press("Enter")
                            checkerror(i)
                        else:
                            noEncontradoFor(i)

                        if pyautogui.locateOnScreen(DIAS):
                            pyautogui.moveTo(pyautogui.locateCenterOnScreen(DIAS))
                            if listaDias[y] == "LU":
                                pyautogui.move(-60, 20, 0)
                                pyautogui.click()
                                print(f"Dia: {listaDias[y]}")     
                                if pyautogui.locateOnScreen(HORA):
                                    pyautogui.moveTo(pyautogui.locateCenterOnScreen(HORA))
                                    pyautogui.move(50, 0, 0)
                                    print(f"Hora: {listaHorarios[0]}")
                                    pyautogui.click()
                                    pyautogui.typewrite(carrera)
                                    pyautogui.press("Enter")
                                    checkerror(i)

                            elif listaDias[y] == "MA":
                                pyautogui.move(-41, 20, 0)
                                pyautogui.click()
                                print(f"Dia: {listaDias[y]}")     
                                if pyautogui.locateOnScreen(HORA):
                                    pyautogui.moveTo(pyautogui.locateCenterOnScreen(HORA))
                                    pyautogui.move(50, 0, 0)
                                    print(f"Hora: {listaHorarios[0]}")
                                    pyautogui.click()
                                    pyautogui.typewrite(carrera)
                                    pyautogui.press("Enter")
                                    checkerror(i)

                            elif listaDias[y] == "MI":
                                pyautogui.move(-16, 20, 0)
                                pyautogui.click()
                                print(f"Dia: {listaDias[y]}")     
                                if pyautogui.locateOnScreen(HORA):
                                    pyautogui.moveTo(pyautogui.locateCenterOnScreen(HORA))
                                    pyautogui.move(50, 0, 0)
                                    print(f"Hora: {listaHorarios[0]}")
                                    pyautogui.click()
                                    pyautogui.typewrite(carrera)
                                    pyautogui.press("Enter")
                                    checkerror(i)
                                
                            elif listaDias[y] == "JU":
                                pyautogui.move(9, 20, 0)
                                pyautogui.click()
                                print(f"Dia: {listaDias[y]}")     
                                if pyautogui.locateOnScreen(HORA):
                                    pyautogui.moveTo(pyautogui.locateCenterOnScreen(HORA))
                                    pyautogui.move(50, 0, 0)
                                    print(f"Hora: {listaHorarios[0]}")
                                    pyautogui.click()
                                    pyautogui.typewrite(carrera)
                                    pyautogui.press("Enter")
                                    checkerror(i)

                            elif listaDias[y] == "VI":
                                pyautogui.move(33, 20, 0)
                                pyautogui.click()
                                print(f"Dia: {listaDias[y]}")     
                                if pyautogui.locateOnScreen(HORA):
                                    pyautogui.moveTo(pyautogui.locateCenterOnScreen(HORA))
                                    pyautogui.move(50, 0, 0)
                                    print(f"Hora: {listaHorarios[0]}")
                                    pyautogui.click()
                                    pyautogui.typewrite(carrera)
                                    pyautogui.press("Enter")
                                    checkerror(i)

                            elif listaDias[y] == "SA":
                                pyautogui.move(44, 20, 0)
                                pyautogui.click()
                                print(f"Dia: {listaDias[y]}")     
                                if pyautogui.locateOnScreen(HORA):
                                    pyautogui.moveTo(pyautogui.locateCenterOnScreen(HORA))
                                    pyautogui.move(50, 0, 0)
                                    print(f"Hora: {listaHorarios[0]}")
                                    pyautogui.click()
                                    pyautogui.typewrite(carrera)
                                    pyautogui.press("Enter")
                                    checkerror(i)
                        else:
                            noEncontradoFor(i)
                        y+=1
                    print("------------------------------------------------------------------------------")
                    countRegistradas+=1

                else:
                    y=0
                    for a in listaAulas:
                        print(f"En el aula {a} el día {listaDias[y]} en horario de: {listaHorarios[y]}")
                        if pyautogui.locateOnScreen(SALON):
                            pyautogui.moveTo(pyautogui.locateCenterOnScreen(SALON))
                            pyautogui.move(55, 0, 0)
                            print(f"Aula: {a}")
                            pyautogui.click()
                            pyautogui.typewrite(carrera)
                            pyautogui.press("Enter")
                            checkerror(i)
                        else:
                            noEncontradoFor(i)

                        if pyautogui.locateOnScreen(DIAS):
                            pyautogui.moveTo(pyautogui.locateCenterOnScreen(DIAS))
                            if listaDias[y] == "LU":
                                pyautogui.move(-60, 20, 0)
                                pyautogui.click()
                                print(f"Dia: {listaDias[y]}")     
                                if pyautogui.locateOnScreen(HORA):
                                    pyautogui.moveTo(pyautogui.locateCenterOnScreen(HORA))
                                    pyautogui.move(50, 0, 0)
                                    print(f"Hora: {listaHorarios[y]}")
                                    pyautogui.click()
                                    pyautogui.typewrite(carrera)
                                    pyautogui.press("Enter")
                                    checkerror(i)

                            elif listaDias[y] == "MA":
                                pyautogui.move(-41, 20, 0)
                                pyautogui.click()
                                print(f"Dia: {listaDias[y]}")     
                                if pyautogui.locateOnScreen(HORA):
                                    pyautogui.moveTo(pyautogui.locateCenterOnScreen(HORA))
                                    pyautogui.move(50, 0, 0)
                                    print(f"Hora: {listaHorarios[y]}")
                                    pyautogui.click()
                                    pyautogui.typewrite(carrera)
                                    pyautogui.press("Enter")
                                    checkerror(i)

                            elif listaDias[y] == "MI":
                                pyautogui.move(-16, 20, 0)
                                pyautogui.click()
                                print(f"Dia: {listaDias[y]}")     
                                if pyautogui.locateOnScreen(HORA):
                                    pyautogui.moveTo(pyautogui.locateCenterOnScreen(HORA))
                                    pyautogui.move(50, 0, 0)
                                    print(f"Hora: {listaHorarios[y]}")
                                    pyautogui.click()
                                    pyautogui.typewrite(carrera)
                                    pyautogui.press("Enter")
                                    checkerror(i)
                                
                            elif listaDias[y] == "JU":
                                pyautogui.move(9, 20, 0)
                                pyautogui.click()
                                print(f"Dia: {listaDias[y]}")     
                                if pyautogui.locateOnScreen(HORA):
                                    pyautogui.moveTo(pyautogui.locateCenterOnScreen(HORA))
                                    pyautogui.move(50, 0, 0)
                                    print(f"Hora: {listaHorarios[y]}")
                                    pyautogui.click()
                                    pyautogui.typewrite(carrera)
                                    pyautogui.press("Enter")
                                    checkerror(i)

                            elif listaDias[y] == "VI":
                                pyautogui.move(33, 20, 0)
                                pyautogui.click()
                                print(f"Dia: {listaDias[y]}")     
                                if pyautogui.locateOnScreen(HORA):
                                    pyautogui.moveTo(pyautogui.locateCenterOnScreen(HORA))
                                    pyautogui.move(50, 0, 0)
                                    print(f"Hora: {listaHorarios[y]}")
                                    pyautogui.click()
                                    pyautogui.typewrite(carrera)
                                    pyautogui.press("Enter")
                                    checkerror(i)

                            elif listaDias[y] == "SA":
                                pyautogui.move(44, 20, 0)
                                pyautogui.click()
                                print(f"Dia: {listaDias[y]}")     
                                if pyautogui.locateOnScreen(HORA):
                                    pyautogui.moveTo(pyautogui.locateCenterOnScreen(HORA))
                                    pyautogui.move(50, 0, 0)
                                    print(f"Hora: {listaHorarios[y]}")
                                    pyautogui.click()
                                    pyautogui.typewrite(carrera)
                                    pyautogui.press("Enter")
                                    checkerror(i)
                        else:
                            noEncontradoFor(i)
                        y+=1
                    print("------------------------------------------------------------------------------")
                    countRegistradas+=1
            time.sleep(3)
'''                    
pyautogui.alert(f"{countRegistradas} Campos registrados")

# print(f"{countErrores} Campos que faltan por registrar (más de un aula)")
