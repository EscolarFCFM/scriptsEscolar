#El programa sirve para registrar los niveles de grupo de todas las materias del plan seleccionado. Correr el programa para cada uno de los planes
from tkinter.filedialog import askdirectory, askopenfilename, askopenfilenames
import pyautogui, sys
import openpyxl
import time
import easygui
from tkinter import messagebox


#Seleccion del archivo de Excel del cual se tomaran los datos
pyautogui.alert("Ingrese la ubicacion del Archivo de Excel (el mensaje se cerrara solo en 2 segundos)", timeout=2000)
path = askopenfilename(filetypes=[("Excel files", ".xlsx .xls")])
wb_obj = openpyxl.load_workbook(path)

#Seccion de ruta de las imagenes de reconocimiento para pythonautogui
BTN_BUSCAR =            r'C:\Users\DELL\Desktop\Programas Alex\REGISTRO DE NIVEL DE GRUPO SIASE\Imgs reco\btn_buscar.png'
BTNSALIR =              r'C:\Users\DELL\Desktop\Programas Alex\REGISTRO DE NIVEL DE GRUPO SIASE\Imgs reco\btnsalir.png'
CARRERA =               r'C:\Users\DELL\Desktop\Programas Alex\REGISTRO DE NIVEL DE GRUPO SIASE\Imgs reco\carrera.png'
CREDITOS=               r'C:\Users\DELL\Desktop\Programas Alex\REGISTRO DE NIVEL DE GRUPO SIASE\Imgs reco\creditos.png'
EMPLEADO=               r'C:\Users\DELL\Desktop\Programas Alex\REGISTRO DE NIVEL DE GRUPO SIASE\Imgs reco\empleado.png'
GRADO_ACADEMICO =       r'C:\Users\DELL\Desktop\Programas Alex\REGISTRO DE NIVEL DE GRUPO SIASE\Imgs reco\grado_academico.png'
GRUPO =                 r'C:\Users\DELL\Desktop\Programas Alex\REGISTRO DE NIVEL DE GRUPO SIASE\Imgs reco\grupo.png'
MATERIA =               r'C:\Users\DELL\Desktop\Programas Alex\REGISTRO DE NIVEL DE GRUPO SIASE\Imgs reco\materia.png'
MODALIDAD =             r'C:\Users\DELL\Desktop\Programas Alex\REGISTRO DE NIVEL DE GRUPO SIASE\Imgs reco\modalidad.png'
NIVEL_ACADEMICO =       r'C:\Users\DELL\Desktop\Programas Alex\REGISTRO DE NIVEL DE GRUPO SIASE\Imgs reco\nivel_academico.png'
NIVEL_LIM_MOV =         r'C:\Users\DELL\Desktop\Programas Alex\REGISTRO DE NIVEL DE GRUPO SIASE\Imgs reco\nivel_lim_mov.png'
NIVEL_LIMITE =          r'C:\Users\DELL\Desktop\Programas Alex\REGISTRO DE NIVEL DE GRUPO SIASE\Imgs reco\nivel_limite.png'
NIVEL_REAL=             r'C:\Users\DELL\Desktop\Programas Alex\REGISTRO DE NIVEL DE GRUPO SIASE\Imgs reco\nivel_real.png'
NO_FASE =               r'C:\Users\DELL\Desktop\Programas Alex\REGISTRO DE NIVEL DE GRUPO SIASE\Imgs reco\no_fase.png'
OPCION =                r'C:\Users\DELL\Desktop\Programas Alex\REGISTRO DE NIVEL DE GRUPO SIASE\Imgs reco\opcion.png'
PERIODO =               r'C:\Users\DELL\Desktop\Programas Alex\REGISTRO DE NIVEL DE GRUPO SIASE\Imgs reco\periodo.png'
PLAN_ESTUDIO =          r'C:\Users\DELL\Desktop\Programas Alex\REGISTRO DE NIVEL DE GRUPO SIASE\Imgs reco\plan_estudio.png'
SITUACION =             r'C:\Users\DELL\Desktop\Programas Alex\R40EGISTRO DE NIVEL DE GRUPO SIASE\Imgs reco\situacion.png'
SITUACION_MOV =         r'C:\Users\DELL\Desktop\Programas Alex\REGISTRO DE NIVEL DE GRUPO SIASE\Imgs reco\situacion_mov.png'
TIPO_INSCRIPCION =      r'C:\Users\DELL\Desktop\Programas Alex\REGISTRO DE NIVEL DE GRUPO SIASE\Imgs reco\tipo_inscripcion.png'
TIPO_PERIODO =          r'C:\Users\DELL\Desktop\Programas Alex\REGISTRO DE NIVEL DE GRUPO SIASE\Imgs reco\tipo_periodo.png'
OPCION_MATERIA_GRUPO =  r'C:\Users\DELL\Desktop\Programas Alex\REGISTRO DE NIVEL DE GRUPO SIASE\Imgs reco\opcionMateriaGrupo.png'
ERROR =                 r'C:\Users\DELL\Desktop\Programas Alex\REGISTRO DE NIVEL DE GRUPO SIASE\Imgs reco\error.png'

#Declaraciones y avisos
sheet_obj = wb_obj.active 
m_row = sheet_obj.max_row 
m_col = sheet_obj.max_column 

planInput=str(easygui.enterbox("Plan de estudios a registrar:", title="Plan"))
print("este es el plan que ingreso al textbox",planInput)
modalidadInput=str(easygui.integerbox("Modalidad del plan:", title="Modalidad"))
print("este es el plan que ingreso al textbox",modalidadInput)
#modalidadInput = "1"
easygui.msgbox("Situarse en la ventana de Grupos (10 Segundos)", title="Iniciando", ok_button="Listo")
time.sleep(10)

#Constantes
nivAcademico = "02"
gradoAcademico = "03"
carrera = "00"
tipoPeriodo = "01"
#AQUI SE MODIFICA EL PERIODO, ESTO DEBE DE IR CAMBIANDO DEPENDIENDO DEL SEMESTRE
periodo = "350" #enero-junio 2025
tipoIns = "01"
noFase = "01"
nivelLimMov = "0"
contador = 0

#Ingresar los datos que son constantes y los solicitados al usuario
try:
    pyautogui.locateOnScreen(NIVEL_ACADEMICO)
    pyautogui.moveTo(pyautogui.locateCenterOnScreen(NIVEL_ACADEMICO))
    pyautogui.move(70, 0, 0)
    pyautogui.click()
    pyautogui.typewrite(nivAcademico)
    pyautogui.press("Enter")
except:
    print("No se ha encontrado la seccion de Nivel Academico")
    mensaje = f"Cerrando programa"
    messagebox.showinfo("Aviso", mensaje)
    sys.exit()

try:
    pyautogui.locateOnScreen(GRADO_ACADEMICO)
    pyautogui.moveTo(pyautogui.locateCenterOnScreen(GRADO_ACADEMICO))
    pyautogui.move(74, 0, 0)
    pyautogui.click()
    pyautogui.typewrite(gradoAcademico)
    pyautogui.press("Enter")
except:
    print("No se ha encontrado la seccion de Grado Academico")
    mensaje = f"Cerrando programa"
    messagebox.showinfo("Aviso", mensaje)
    sys.exit()

try:
    pyautogui.locateOnScreen(MODALIDAD)
    pyautogui.moveTo(pyautogui.locateCenterOnScreen(MODALIDAD))
    pyautogui.move(50, 0, 0)
    pyautogui.click()
    pyautogui.typewrite(modalidadInput)
    pyautogui.press("Enter")
except:
    print("No se ha encontrado la seccion de Modalidad")
    mensaje = f"Cerrando programa"
    messagebox.showinfo("Aviso", mensaje)
    sys.exit()

try:
    pyautogui.locateOnScreen(PLAN_ESTUDIO)
    pyautogui.moveTo(pyautogui.locateCenterOnScreen(PLAN_ESTUDIO))
    pyautogui.move(60, 0, 0)
    pyautogui.click()
    pyautogui.typewrite(planInput)
    pyautogui.press("Enter")
except:
    print("No se ha encontrado la seccion de Plan de Estudio")
    mensaje = f"Cerrando programa"
    messagebox.showinfo("Aviso", mensaje)
    sys.exit()

try:
    pyautogui.locateOnScreen(TIPO_PERIODO)
    pyautogui.moveTo(pyautogui.locateCenterOnScreen(TIPO_PERIODO))
    pyautogui.move(70, 0, 0)
    pyautogui.click()
    pyautogui.typewrite(tipoPeriodo)
    pyautogui.press("Enter")
except:
    print("No se ha encontrado la seccion de Tipo de Periodo")
    mensaje = f"Cerrando programa"
    messagebox.showinfo("Aviso", mensaje)
    sys.exit()

try:
    pyautogui.locateOnScreen(PERIODO)
    pyautogui.moveTo(pyautogui.locateCenterOnScreen(PERIODO))
    pyautogui.move(50, 0, 0)
    pyautogui.click()
    pyautogui.typewrite(periodo)
    pyautogui.press("Enter")
except:
    print("No se ha encontrado la seccion de Periodo")
    mensaje = f"Cerrando programa"
    messagebox.showinfo("Aviso", mensaje)
    sys.exit()

try:
    pyautogui.locateOnScreen(TIPO_INSCRIPCION)
    pyautogui.moveTo(pyautogui.locateCenterOnScreen(TIPO_INSCRIPCION))
    pyautogui.move(77, 0, 0)
    pyautogui.click()
    pyautogui.typewrite(tipoIns)
    pyautogui.press("Enter")
except:
    print("No se ha encontrado la seccion de Tipo de Inscripcion")
    mensaje = f"Cerrando programa"
    messagebox.showinfo("Aviso", mensaje)
    sys.exit()

try:
    pyautogui.locateOnScreen(OPCION)
    pyautogui.moveTo(pyautogui.locateCenterOnScreen(OPCION))
    pyautogui.move(323, 0, 0)
    pyautogui.click()
    time.sleep(1)
    try:
        pyautogui.locateOnScreen(OPCION_MATERIA_GRUPO)
        pyautogui.moveTo(pyautogui.locateCenterOnScreen(OPCION_MATERIA_GRUPO))
        pyautogui.click()
        pyautogui.press("Enter")
        time.sleep(1)
    except:
        print("No se ha encontrado la opción de Materia Grupo")
        mensaje = f"Cerrando programa"
        messagebox.showinfo("Aviso", mensaje)
        sys.exit()
except:
    print("No se ha encontrado el menú de opciones")
    mensaje = f"Cerrando programa"
    messagebox.showinfo("Aviso", mensaje)
    sys.exit()

       
#Funcion para obtener el número de plan segun el año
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
    
def checkerror(i):
    time.sleep(0.05)
    try:
        pyautogui.locateOnScreen(ERROR)
        mensaje = f"Error, cerrando en fila {i} del archivo de Excel"
        print(f"Cerrando en fila {i} del archivo de Excel por error")
        messagebox.showinfo("Aviso", mensaje)
        sys.exit()
    except:
        pass

#Recorrer el excel para obtener y registrar los datos
#NORMALMENTE COMIENZA EN LA FILA 12
#for i in range(12, m_row + 1):
for i in range(1526, m_row + 1):
    clav = sheet_obj.cell(row = i, column = 2)
    claveMateria = str(clav.value)

    grup = sheet_obj.cell(row = i, column = 12)
    grupo = str(grup.value)

    nivGrupo = sheet_obj.cell(row = i, column = 5)
    nivel = str(nivGrupo.value)

    plan = sheet_obj.cell(row = i, column = 7)
    planE = switch_plan(plan.value)

    matNombre = sheet_obj.cell(row = i, column = 3)
    nombreMateria = str(matNombre.value)

    print("-------------------------------------------------")
    print(f"Clave: {claveMateria}, Grupo: {grupo}, Nivel: {nivel}, Plan: {planE}, Materia: {nombreMateria}")
    print(i)
    

#Se llena la información en SIASE420 solo si el plan de la materia corresponde con el ingresado
    if(planE == planInput):
        try:
            pyautogui.locateOnScreen(NO_FASE)
            pyautogui.moveTo(pyautogui.locateCenterOnScreen(NO_FASE))
            pyautogui.move(50, 0, 0)
            pyautogui.click()
            pyautogui.press("Enter")
            checkerror(i)
        except pyautogui.ImageNotFoundException as e:
            print("No se ha encontrado la seccion de No. Fase")
            print("ENTRO A EXCEPT NO FASE")
            print(f"Cerrando en fila {i} del archivo de Excel")
            mensaje = f"Cerrando en fila {i} del archivo de Excel"
            messagebox.showinfo("Aviso", mensaje)
            sys.exit()

        try:
            pyautogui.locateOnScreen(MATERIA)
            pyautogui.moveTo(pyautogui.locateCenterOnScreen(MATERIA))
            pyautogui.move(50, 0, 0)
            pyautogui.click()
            pyautogui.typewrite(claveMateria)
            pyautogui.press("Enter")
            checkerror(i)
        except:
            print("No se ha encontrado la seccion de Nivel Limite Movilidad")
            print(f"Cerrando en fila {i} del archivo de Excel")
            mensaje = f"Cerrando en fila {i} del archivo de Excel"
            messagebox.showinfo("Aviso", mensaje)
            sys.exit()

        try:
            pyautogui.locateOnScreen(GRUPO)
            pyautogui.moveTo(pyautogui.locateCenterOnScreen(GRUPO))
            pyautogui.move(42, 0, 0)
            pyautogui.click()
            pyautogui.typewrite(grupo)
            pyautogui.press("Enter")
            checkerror(i)
        except:
            print("No se ha encontrado la seccion de Nivel Limite Movilidad")
            print(f"Cerrando en fila {i} del archivo de Excel")
            mensaje = f"Cerrando en fila {i} del archivo de Excel"
            messagebox.showinfo("Aviso", mensaje)
            sys.exit()

        try:
            pyautogui.locateOnScreen(NIVEL_LIMITE)
            pyautogui.moveTo(pyautogui.locateCenterOnScreen(NIVEL_LIMITE))
            pyautogui.move(60, 0, 0)
            pyautogui.click()
            pyautogui.click()
            pyautogui.press('backspace')
            pyautogui.typewrite(nivel)
            pyautogui.press("Enter")
            checkerror(i)
        except:
            print("No se ha encontrado la seccion de Nivel Limite Movilidad")
            print(f"Cerrando en fila {i} del archivo de Excel")
            mensaje = f"Cerrando en fila {i} del archivo de Excel"
            messagebox.showinfo("Aviso", mensaje)
            sys.exit()

        try:
            pyautogui.locateOnScreen(NIVEL_LIM_MOV)
            pyautogui.moveTo(pyautogui.locateCenterOnScreen(NIVEL_LIM_MOV))
            pyautogui.move(80, 0, 0)
            pyautogui.click()
            pyautogui.typewrite(nivelLimMov)
            pyautogui.press("Enter")
            checkerror(i)
        except:
            print("No se ha encontrado la seccion de Nivel Limite Movilidad")
            print(f"Cerrando en fila {i} del archivo de Excel")
            mensaje = f"Cerrando en fila {i} del archivo de Excel"
            messagebox.showinfo("Aviso", mensaje)
            sys.exit()

        try:
            pyautogui.locateOnScreen(MATERIA)
            pyautogui.moveTo(pyautogui.locateCenterOnScreen(MATERIA))
            pyautogui.move(50, 0, 0)
            pyautogui.click()
            pyautogui.click()
            pyautogui.press('backspace')
            checkerror(i)
        except:
            print("No se ha encontrado la seccion de Materia")
            print(f"Cerrando en fila {i} del archivo de Excel")
            mensaje = f"Cerrando en fila {i} del archivo de Excel"
            messagebox.showinfo("Aviso", mensaje)
            sys.exit()

        contador = contador + 1
        print("Capturados: " + str(contador))

        print(f"Materia {nombreMateria} registrada con clave {claveMateria}, grupo {grupo} con nivel {nivel}")


mensaje = f"Plan {planInput} terminado"
messagebox.showinfo("Aviso", mensaje)
sys.exit()