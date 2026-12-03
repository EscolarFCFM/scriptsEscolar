#El programa sirve para registrar los niveles de grupo de todas las materias del plan seleccionado. Correr el programa para cada uno de los planes
from tkinter.filedialog import askdirectory, askopenfilename, askopenfilenames
import pyautogui, sys
import openpyxl
import time
import easygui
from tkinter import messagebox

#Se desactiva el "fail-safe" de PyAutoGUI. Ese mecanismo aborta el programa en
#cuanto el mouse queda en una esquina (0,0) de la pantalla, y una vez ahi ni
#siquiera se puede recuperar (el propio movimiento de recuperacion vuelve a
#dispararlo), lo que cortaba el registro a mitad de una tanda de materias
#omitidas. Con esto el proceso continua saltando las materias que SIASE rechaza.
#Para DETENER el programa manualmente: Ctrl+C en la ventana de PowerShell.
pyautogui.FAILSAFE = False

#En versiones nuevas de pyautogui/pyscreeze, locateOnScreen lanza ImageNotFoundException
#en lugar de devolver None cuando no encuentra la imagen. Este wrapper restaura el
#comportamiento antiguo (devuelve None) para que los "if" funcionen correctamente.
def locateOnScreen(image, **kwargs):
    try:
        return pyautogui.locateOnScreen(image, **kwargs)
    except pyautogui.ImageNotFoundException:
        return None

def locateCenter(image, **kwargs):
    """Como locateCenterOnScreen pero devuelve None si no encuentra la imagen
    (en vez de lanzar excepcion o provocar un moveTo a una esquina)."""
    try:
        return pyautogui.locateCenterOnScreen(image, **kwargs)
    except pyautogui.ImageNotFoundException:
        return None

def click_campo(image, dx=0, dy=0, extra_click=False):
    """Ubica un campo por su imagen y da clic dentro de el (desplazado dx,dy).
    Devuelve True si lo encontro y dio clic; False si no lo encontro."""
    c = locateCenter(image)
    if c is None:
        return False
    pyautogui.moveTo(c)
    pyautogui.move(dx, dy, 0)
    pyautogui.click()
    if extra_click:
        pyautogui.click()
    return True

#--- Registro de progreso ---------------------------------------------------
#Se lleva un log de cada fila procesada y un "checkpoint" con la ultima fila
#tocada. Si el programa se cae, el checkpoint dice exactamente donde reanudar.
import os
CARPETA = os.path.dirname(os.path.abspath(__file__))
LOG_PATH = os.path.join(CARPETA, "registro_progreso.log")
#Valores provisionales; se reemplazan por unos por-plan en cuanto se conoce el
#plan ingresado por el usuario (ultima_fila_plan<PLAN>.txt / materias_omitidas_plan<PLAN>.txt).
CHECKPOINT_PATH = os.path.join(CARPETA, "ultima_fila.txt")
SKIPPED_PATH = os.path.join(CARPETA, "materias_omitidas.txt")

def _escribir_log(i, estado, detalle=""):
    marca = time.strftime("%Y-%m-%d %H:%M:%S")
    linea = f"{marca}\tfila={i}\testado={estado}\t{detalle}"
    print(linea)
    try:
        with open(LOG_PATH, "a", encoding="utf-8") as f:
            f.write(linea + "\n")
    except Exception as e:
        print("No se pudo escribir el log:", e)

def registrar_ok(i, detalle=""):
    """Fila completada con exito: se escribe en el log y avanza el checkpoint."""
    _escribir_log(i, "OK", detalle)
    try:
        with open(CHECKPOINT_PATH, "w", encoding="utf-8") as f:
            f.write(str(i))
    except Exception as e:
        print("No se pudo escribir el checkpoint:", e)

def registrar_fallo(i, estado, detalle=""):
    """Fila que fallo: se escribe en el log pero NO avanza el checkpoint,
    de modo que al reanudar se retome exactamente en esta fila."""
    _escribir_log(i, estado, detalle)

def registrar_skip(i, clave, nombre, grupo, nivel):
    """Materia OMITIDA porque SIASE reporto que no existe en grupos.
    Se guarda en un archivo aparte (no en el log de progreso) para tener
    una lista limpia de las materias que hay que revisar/capturar a mano."""
    marca = time.strftime("%Y-%m-%d %H:%M:%S")
    print(f"OMITIDA fila {i}: materia {clave} {nombre} grupo {grupo} nivel {nivel}")
    try:
        nuevo = (not os.path.exists(SKIPPED_PATH)) or os.path.getsize(SKIPPED_PATH) == 0
        with open(SKIPPED_PATH, "a", encoding="utf-8") as f:
            if nuevo:
                f.write("fecha\tfila\tclave\tmateria\tgrupo\tnivel\n")
            f.write(f"{marca}\t{i}\t{clave}\t{nombre}\t{grupo}\t{nivel}\n")
    except Exception as e:
        print("No se pudo escribir el archivo de materias omitidas:", e)

def leer_checkpoint():
    """Devuelve la ultima fila completada con exito, o None si no hay checkpoint."""
    try:
        with open(CHECKPOINT_PATH, "r", encoding="utf-8") as f:
            return int(f.read().strip())
    except Exception:
        return None

#Seleccion del archivo de Excel del cual se tomaran los datos.
#Por defecto se usa el reporte "tempReporteHorariosExcel*.xlsx" que este en esta
#carpeta; solo si no existe se pide la ubicacion con el dialogo.
import glob
_candidatos = sorted(
    glob.glob(os.path.join(CARPETA, "tempReporteHorariosExcel*.xlsx")),
    key=os.path.getmtime,
    reverse=True,
)
if _candidatos:
    path = _candidatos[0]
    print("Usando archivo de Excel por defecto:", path)
else:
    pyautogui.alert("No se encontro el reporte por defecto. Ingrese la ubicacion del Archivo de Excel (el mensaje se cerrara solo en 2 segundos)", timeout=2000)
    path = askopenfilename(filetypes=[("Excel files", ".xlsx .xls")])
wb_obj = openpyxl.load_workbook(path)

#Seccion de ruta de las imagenes de reconocimiento para pythonautogui
BTN_BUSCAR =            r'C:\Users\DELL\Desktop\Programas Alex\Menu Principal\REGISTRO DE NIVEL DE GRUPO SIASE\Imgs reco\btn_buscar.png'
BTNSALIR =              r'C:\Users\DELL\Desktop\Programas Alex\Menu Principal\REGISTRO DE NIVEL DE GRUPO SIASE\Imgs reco\btnsalir.png'
CARRERA =               r'C:\Users\DELL\Desktop\Programas Alex\Menu Principal\REGISTRO DE NIVEL DE GRUPO SIASE\Imgs reco\carrera.png'
CREDITOS=               r'C:\Users\DELL\Desktop\Programas Alex\Menu Principal\REGISTRO DE NIVEL DE GRUPO SIASE\Imgs reco\creditos.png'
EMPLEADO=               r'C:\Users\DELL\Desktop\Programas Alex\Menu Principal\REGISTRO DE NIVEL DE GRUPO SIASE\Imgs reco\empleado.png'
GRADO_ACADEMICO =       r'C:\Users\DELL\Desktop\Programas Alex\Menu Principal\REGISTRO DE NIVEL DE GRUPO SIASE\Imgs reco\grado_academico.png'
GRUPO =                 r'C:\Users\DELL\Desktop\Programas Alex\Menu Principal\REGISTRO DE NIVEL DE GRUPO SIASE\Imgs reco\grupo.png'
MATERIA =               r'C:\Users\DELL\Desktop\Programas Alex\Menu Principal\REGISTRO DE NIVEL DE GRUPO SIASE\Imgs reco\materia.png'
MODALIDAD =             r'C:\Users\DELL\Desktop\Programas Alex\Menu Principal\REGISTRO DE NIVEL DE GRUPO SIASE\Imgs reco\modalidad.png'
NIVEL_ACADEMICO =       r'C:\Users\DELL\Desktop\Programas Alex\Menu Principal\REGISTRO DE NIVEL DE GRUPO SIASE\Imgs reco\nivel_academico.png'
NIVEL_LIM_MOV =         r'C:\Users\DELL\Desktop\Programas Alex\Menu Principal\REGISTRO DE NIVEL DE GRUPO SIASE\Imgs reco\nivel_lim_mov.png'
NIVEL_LIMITE =          r'C:\Users\DELL\Desktop\Programas Alex\Menu Principal\REGISTRO DE NIVEL DE GRUPO SIASE\Imgs reco\nivel_limite.png'
NIVEL_REAL=             r'C:\Users\DELL\Desktop\Programas Alex\Menu Principal\REGISTRO DE NIVEL DE GRUPO SIASE\Imgs reco\nivel_real.png'
NO_FASE =               r'C:\Users\DELL\Desktop\Programas Alex\Menu Principal\REGISTRO DE NIVEL DE GRUPO SIASE\Imgs reco\no_fase.png'
OPCION =                r'C:\Users\DELL\Desktop\Programas Alex\Menu Principal\REGISTRO DE NIVEL DE GRUPO SIASE\Imgs reco\opcion.png'
PERIODO =               r'C:\Users\DELL\Desktop\Programas Alex\Menu Principal\REGISTRO DE NIVEL DE GRUPO SIASE\Imgs reco\periodo.png'
PLAN_ESTUDIO =          r'C:\Users\DELL\Desktop\Programas Alex\Menu Principal\REGISTRO DE NIVEL DE GRUPO SIASE\Imgs reco\plan_estudio.png'
SITUACION =             r'C:\Users\DELL\Desktop\Programas Alex\Menu Principal\REGISTRO DE NIVEL DE GRUPO SIASE\Imgs reco\situacion.png'
SITUACION_MOV =         r'C:\Users\DELL\Desktop\Programas Alex\Menu Principal\REGISTRO DE NIVEL DE GRUPO SIASE\Imgs reco\situacion_mov.png'
TIPO_INSCRIPCION =      r'C:\Users\DELL\Desktop\Programas Alex\Menu Principal\REGISTRO DE NIVEL DE GRUPO SIASE\Imgs reco\tipo_inscripcion.png'
TIPO_PERIODO =          r'C:\Users\DELL\Desktop\Programas Alex\Menu Principal\REGISTRO DE NIVEL DE GRUPO SIASE\Imgs reco\tipo_periodo.png'
OPCION_MATERIA_GRUPO =  r'C:\Users\DELL\Desktop\Programas Alex\Menu Principal\REGISTRO DE NIVEL DE GRUPO SIASE\Imgs reco\opcionMateriaGrupo.png'
ERROR =                 r'C:\Users\DELL\Desktop\Programas Alex\Menu Principal\REGISTRO DE NIVEL DE GRUPO SIASE\Imgs reco\error.png'

#Declaraciones y avisos
sheet_obj = wb_obj.active 
m_row = sheet_obj.max_row 
m_col = sheet_obj.max_column 
planInput=str(easygui.enterbox("Plan de estudios a registrar:", title="Plan"))
print("este es el plan que ingreso al textbox",planInput)
#El checkpoint y la lista de omitidas son por plan.
CHECKPOINT_PATH = os.path.join(CARPETA, f"ultima_fila_plan{planInput}.txt")
SKIPPED_PATH = os.path.join(CARPETA, f"materias_omitidas_plan{planInput}.txt")
modalidadInput=str(easygui.integerbox("Modalidad del plan:", title="Modalidad"))
print("este es el plan que ingreso al textbox",modalidadInput)
#modalidadInput = "1"
easygui.msgbox("Situarse en la ventana de Grupos", title="Iniciando", ok_button="Listo")
time.sleep(1)

#Constantes
nivAcademico = "02"
gradoAcademico = "03"
carrera = "00"
tipoPeriodo = "01"
periodo = "356" #ago-dic 2026 #"348" #ago-dic 2024
tipoIns = "01"
noFase = "01"
nivelLimMov = "0"

#Ingresar los datos que son constantes y los solicitados al usuario
if locateOnScreen(NIVEL_ACADEMICO):
    pyautogui.moveTo(pyautogui.locateCenterOnScreen(NIVEL_ACADEMICO))
    pyautogui.move(70, 0, 0)
    pyautogui.click()
    pyautogui.typewrite(nivAcademico)
    pyautogui.press("Enter")
else:
    print("No se ha encontrado la seccion de Nivel Academico")
    mensaje = f"Cerrando programa"
    messagebox.showinfo("Aviso", mensaje)
    sys.exit()
if locateOnScreen(GRADO_ACADEMICO):
    pyautogui.moveTo(pyautogui.locateCenterOnScreen(GRADO_ACADEMICO))
    pyautogui.move(74, 0, 0)
    pyautogui.click()
    pyautogui.typewrite(gradoAcademico)
    pyautogui.press("Enter")
else:
    print("No se ha encontrado la seccion de Grado Academico")
    mensaje = f"Cerrando programa"
    messagebox.showinfo("Aviso", mensaje)
    sys.exit()
if locateOnScreen(MODALIDAD):
    pyautogui.moveTo(pyautogui.locateCenterOnScreen(MODALIDAD))
    pyautogui.move(50, 0, 0)
    pyautogui.click()
    pyautogui.typewrite(modalidadInput)
    pyautogui.press("Enter")
else:
    print("No se ha encontrado la seccion de Modalidad")
    mensaje = f"Cerrando programa"
    messagebox.showinfo("Aviso", mensaje)
    sys.exit()
if locateOnScreen(PLAN_ESTUDIO):
    pyautogui.moveTo(pyautogui.locateCenterOnScreen(PLAN_ESTUDIO))
    pyautogui.move(60, 0, 0)
    pyautogui.click()
    pyautogui.typewrite(planInput)
    pyautogui.press("Enter")
else:
    print("No se ha encontrado la seccion de Plan de Estudio")
    mensaje = f"Cerrando programa"
    messagebox.showinfo("Aviso", mensaje)
    sys.exit()
if locateOnScreen(TIPO_PERIODO):
    pyautogui.moveTo(pyautogui.locateCenterOnScreen(TIPO_PERIODO))
    pyautogui.move(70, 0, 0)
    pyautogui.click()
    pyautogui.typewrite(tipoPeriodo)
    pyautogui.press("Enter")
else:
    print("No se ha encontrado la seccion de Tipo de Periodo")
    mensaje = f"Cerrando programa"
    messagebox.showinfo("Aviso", mensaje)
    sys.exit()
if locateOnScreen(PERIODO):
    pyautogui.moveTo(pyautogui.locateCenterOnScreen(PERIODO))
    pyautogui.move(50, 0, 0)
    pyautogui.click()
    pyautogui.typewrite(periodo)
    pyautogui.press("Enter")
else:
    print("No se ha encontrado la seccion de Periodo")
    mensaje = f"Cerrando programa"
    messagebox.showinfo("Aviso", mensaje)
    sys.exit()
if locateOnScreen(TIPO_INSCRIPCION):
    pyautogui.moveTo(pyautogui.locateCenterOnScreen(TIPO_INSCRIPCION))
    pyautogui.move(77, 0, 0)
    pyautogui.click()
    pyautogui.typewrite(tipoIns)
    pyautogui.press("Enter")
else:
    print("No se ha encontrado la seccion de Tipo de Inscripcion")
    mensaje = f"Cerrando programa"
    messagebox.showinfo("Aviso", mensaje)
    sys.exit()
if locateOnScreen(OPCION):
    pyautogui.moveTo(pyautogui.locateCenterOnScreen(OPCION))
    pyautogui.move(323, 0, 0)
    pyautogui.click()
    time.sleep(1)
    if locateOnScreen(OPCION_MATERIA_GRUPO):
        pyautogui.moveTo(pyautogui.locateCenterOnScreen(OPCION_MATERIA_GRUPO))
        pyautogui.click()
        pyautogui.press("Enter")
        time.sleep(1)
else:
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
    
def checkerror(i, clave, nombre, grupo, nivel):
    """Revisa si aparecio algun dialogo de error de SIASE (p.ej.
    'No existe la materia' o 'No existe la materia en grupos').
    Si aparece: lo cierra con Enter (boton OK), registra la materia OMITIDA
    (en el log y en el archivo aparte), RE-ANCLA el formulario a un estado
    conocido y devuelve True para que el ciclo salte a la siguiente materia.
    Si no hay error, devuelve False.

    El re-ancla es necesario porque SIASE deja el cursor en un campo distinto
    segun el error (Materia o No. Fase). Para no depender de eso, se da clic en
    No. Fase + Enter (queda el foco en Materia) y se limpia Materia. Asi la
    siguiente fila siempre arranca desde el mismo punto y no hay 'drift'."""
    time.sleep(0.2)
    if locateOnScreen(ERROR):
        #Se registra en ambos lados: en el log de progreso (como ERROR) y en el
        #archivo aparte de materias omitidas (con todos los datos de la materia).
        registrar_fallo(i, "ERROR", f"SIASE: materia no existe / no existe en grupos - materia {clave} grupo {grupo} (omitida)")
        registrar_skip(i, clave, nombre, grupo, nivel)
        pyautogui.press("enter")   #cierra el dialogo (boton OK)
        time.sleep(0.5)
        #Re-anclar: clic en No. Fase + Enter -> foco en Materia; luego limpiar Materia.
        if click_campo(NO_FASE, 50, 0):
            pyautogui.press("enter")
            time.sleep(0.3)
        if click_campo(MATERIA, 50, 0, extra_click=True):
            pyautogui.press("backspace")
            time.sleep(0.2)
        return True
    return False

#Recorrer el excel para obtener y registrar los datos
#NORMALMENTE COMIENZA EN LA FILA 12
FILA_INICIAL = 12

#Si existe un checkpoint de una corrida anterior, ofrecer reanudar desde ahi.
#El checkpoint guarda la ultima fila COMPLETADA con exito, por lo que se
#reanuda en la siguiente (la que fallo la vez pasada).
_ckpt = leer_checkpoint()
if _ckpt is not None:
    if messagebox.askyesno(
        "Reanudar",
        f"Se encontro progreso previo del plan {planInput}.\nUltima fila completada: {_ckpt}\n\n"
        f"Si = reanudar en la fila {_ckpt + 1}\n"
        f"No = empezar desde la fila {FILA_INICIAL}"):
        FILA_INICIAL = _ckpt + 1

try:
  for i in range(FILA_INICIAL, m_row + 1):
    clav = sheet_obj.cell(row = i, column = 2)
    claveMateria = str(clav.value)
    grup = sheet_obj.cell(row = i, column = 12)
    #El reporte ya trae el grupo completo (3 caracteres) con un espacio al final,
    #p.ej. 'C01 ', '011 '. Solo se quita el espacio; NO se antepone un '0'
    #(eso corrompia grupos como 'C01' -> '0C01' y SIASE no encontraba la materia).
    grupo = str(grup.value).strip() if grup.value is not None else ""
    #Excepcion: si viene un grupo numerico de solo 2 digitos (p.ej. 43), se rellena
    #con un 0 a la izquierda para completar los 3 caracteres -> '043'.
    if grupo.isdigit() and len(grupo) == 2:
        grupo = "0" + grupo
    nivGrupo = sheet_obj.cell(row = i, column = 5)
    nivel = str(nivGrupo.value)
    plan = sheet_obj.cell(row = i, column = 7)
    planE = plan.value#switch_plan(plan.value)
    matNombre = sheet_obj.cell(row = i, column = 3)
    nombreMateria = str(matNombre.value)

#Se llena la información en SIASE420 solo si el plan de la materia corresponde con el ingresado
    if(planE == planInput):
        if not grupo.endswith("-E"):
            if locateOnScreen(NO_FASE):
                pyautogui.moveTo(pyautogui.locateCenterOnScreen(NO_FASE))
                pyautogui.move(50, 0, 0)
                pyautogui.click()
                pyautogui.press("Enter")
                if checkerror(i, claveMateria, nombreMateria, grupo, nivel):
                    continue
            else:
                print("No se ha encontrado la seccion de No. Fase")
                registrar_fallo(i, "SECCION_NO_ENCONTRADA", "No se encontro una seccion en pantalla")
                messagebox.showinfo("Aviso", f"Cerrando en fila {i} del archivo de Excel")
                sys.exit()
            if locateOnScreen(MATERIA):
                pyautogui.moveTo(pyautogui.locateCenterOnScreen(MATERIA))
                pyautogui.move(50, 0, 0)
                pyautogui.click()
                #Se limpia el campo antes de escribir (doble clic selecciona el
                #texto y backspace lo borra) por si quedo una clave de una materia
                #omitida en la fila anterior.
                pyautogui.click()
                pyautogui.press("backspace")
                #Pausa antes de teclear: si se escribe de inmediato, SIASE pierde
                #el primer caracter. Se teclea con intervalo por la misma razon.
                time.sleep(0.15)
                pyautogui.typewrite(claveMateria, interval=0.06)
                pyautogui.press("Enter")
                if checkerror(i, claveMateria, nombreMateria, grupo, nivel):
                    continue
            else:
                print("No se ha encontrado la seccion de Nivel Limite Movilidad")
                registrar_fallo(i, "SECCION_NO_ENCONTRADA", "No se encontro una seccion en pantalla")
                messagebox.showinfo("Aviso", f"Cerrando en fila {i} del archivo de Excel")
                sys.exit()
            if locateOnScreen(GRUPO):
                pyautogui.moveTo(pyautogui.locateCenterOnScreen(GRUPO))
                pyautogui.move(42, 0, 0)
                pyautogui.click()
                #Se limpia el campo antes de escribir. Tras una materia OMITIDA
                #SIASE no reinicia el subformulario, por lo que el grupo anterior
                #queda pegado y corrompe las siguientes filas (drift).
                pyautogui.click()
                pyautogui.press('backspace')
                #Pausa + intervalo: sin esto SIASE se come el primer caracter del
                #grupo (p.ej. 'W01' quedaba como '01').
                time.sleep(0.15)
                pyautogui.typewrite(grupo, interval=0.06)
                pyautogui.press("Enter")
                if checkerror(i, claveMateria, nombreMateria, grupo, nivel):
                    continue
            else:
                print("No se ha encontrado la seccion de Nivel Limite Movilidad")
                registrar_fallo(i, "SECCION_NO_ENCONTRADA", "No se encontro una seccion en pantalla")
                messagebox.showinfo("Aviso", f"Cerrando en fila {i} del archivo de Excel")
                sys.exit()
            if locateOnScreen(NIVEL_LIMITE):
                pyautogui.moveTo(pyautogui.locateCenterOnScreen(NIVEL_LIMITE))
                pyautogui.move(60, 0, 0)
                pyautogui.click()
                pyautogui.click()
                pyautogui.press('backspace')
                time.sleep(0.15)
                pyautogui.typewrite(nivel, interval=0.06)
                pyautogui.press("Enter")
                if checkerror(i, claveMateria, nombreMateria, grupo, nivel):
                    continue
            else:
                print("No se ha encontrado la seccion de Nivel Limite Movilidad")
                registrar_fallo(i, "SECCION_NO_ENCONTRADA", "No se encontro una seccion en pantalla")
                messagebox.showinfo("Aviso", f"Cerrando en fila {i} del archivo de Excel")
                sys.exit()
            if locateOnScreen(NIVEL_LIM_MOV):
                pyautogui.moveTo(pyautogui.locateCenterOnScreen(NIVEL_LIM_MOV))
                pyautogui.move(80, 0, 0)
                pyautogui.click()
                pyautogui.click()
                pyautogui.press('backspace')
                time.sleep(0.15)
                pyautogui.typewrite(nivelLimMov, interval=0.06)
                pyautogui.press("Enter")
                if checkerror(i, claveMateria, nombreMateria, grupo, nivel):
                    continue
            else:
                print("No se ha encontrado la seccion de Nivel Limite Movilidad")
                registrar_fallo(i, "SECCION_NO_ENCONTRADA", "No se encontro una seccion en pantalla")
                messagebox.showinfo("Aviso", f"Cerrando en fila {i} del archivo de Excel")
                sys.exit()
            if locateOnScreen(MATERIA):
                pyautogui.moveTo(pyautogui.locateCenterOnScreen(MATERIA))
                pyautogui.move(50, 0, 0)
                pyautogui.click()
                pyautogui.click()
                pyautogui.press('backspace')
                if checkerror(i, claveMateria, nombreMateria, grupo, nivel):
                    continue
            registrar_ok(i, f"Materia {nombreMateria} registrada con clave {claveMateria}, grupo {grupo} con nivel {nivel}")
except SystemExit:
    raise  #Salidas controladas (checkerror / seccion no encontrada): ya quedaron en el log
except Exception as e:
    #Cualquier error inesperado: se registra la fila donde ocurrio y NO avanza el checkpoint
    registrar_fallo(i, "EXCEPCION", f"{type(e).__name__}: {e}")
    messagebox.showinfo("Aviso", f"Error inesperado en la fila {i}:\n{e}\n\nRevise registro_progreso.log")
    raise


mensaje = f"Plan {planInput} terminado"
messagebox.showinfo("Aviso", mensaje)
sys.exit()
