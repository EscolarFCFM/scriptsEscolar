from tkinter.filedialog import askdirectory, askopenfilename, askopenfilenames
import pyautogui, sys
import openpyxl 
import time
import easygui
from easygui import choicebox
from tkinter import messagebox 

# --- INICIO DEL PARCHE PARA CORREGIR EL ERROR ---
# Guardamos la función original que da problemas
_funcion_original_locate = pyautogui.locateOnScreen

# Creamos una versión segura que "atrapa" el error
def locateOnScreen_seguro(*args, **kwargs):
    try:
        return _funcion_original_locate(*args, **kwargs)
    except pyautogui.ImageNotFoundException:
        return None  # Si no encuentra la imagen, devuelve None (como antes)
    except Exception as e:
        # Si es el error específico de pyscreeze, también lo ignoramos
        if "ImageNotFoundException" in str(e):
            return None
        raise e # Si es otro error real, que sí avise

# Reemplazamos la función de pyautogui con nuestra versión segura
pyautogui.locateOnScreen = locateOnScreen_seguro
# --- FIN DEL PARCHE ---

pyautogui.alert("Ingrese la ubicacion del Archivo de Excel (el mensaje se cerrara solo en 2 segundos)", timeout=2000)
path = askopenfilename(filetypes=[("Excel files", ".xlsx .xls")])
wb_obj = openpyxl.load_workbook(path) 
sheet_obj = wb_obj.active #guardamos la hoja de trabajo activa
m_row = sheet_obj.max_row #maximo numero de Filas del archivo a trabajar
m_col = sheet_obj.max_column #maximo numero de Columnas del archivo a trabajar

CAMPOS1 =   r'C:\Users\DELL\Desktop\Programas Alex\LLENADO FECHAS DE PARCIALES SIASE\IMGSRECO\campos1.png'
CAMPOS2 =   r'C:\Users\DELL\Desktop\Programas Alex\LLENADO FECHAS DE PARCIALES SIASE\IMGSRECO\campos2.png'
CAMPOS3 =   r'C:\Users\DELL\Desktop\Programas Alex\LLENADO FECHAS DE PARCIALES SIASE\IMGSRECO\campos3.png'
CAMPOS4 =   r'C:\Users\DELL\Desktop\Programas Alex\LLENADO FECHAS DE PARCIALES SIASE\IMGSRECO\campos4.png'
ERROR =     r'C:\Users\DELL\Desktop\Programas Alex\LLENADO FECHAS DE PARCIALES SIASE\IMGSRECO\error.png'
WARNING =   r'C:\Users\DELL\Desktop\Programas Alex\LLENADO FECHAS DE PARCIALES SIASE\IMGSRECO\warning.png'





def switch_modalidad(case):
    if case == str(401):
        valor = str(1)
        return valor
    elif case == str(420):
        valor = str(1)
        return valor
    elif case == str(430):
        valor = str(4)
        return valor
    elif case == str(440):
        valor = str(5)
        return valor
    else:
        valor = "N/E"
        return valor
    
def switch_parcial(choice):
    if choice == "Primer parcial":
        parcial = "21"
        return parcial
    elif choice == "Segundo parcial":
        parcial = "22"
        return parcial
    elif choice == "Tercer parcial":
        parcial = "23"
        return parcial
    elif choice == "Ordinario":
        parcial = "NA"
        return parcial
    elif choice == "Extraordinario":
        parcial = "NA"
        return parcial
    
def create_error_list(clave,materia):
    lista_errores.append(f"{clave} - {materia} \n")
    print(f"Error! - Clave: {clave}")
    while pyautogui.locateOnScreen(ERROR):
        pyautogui.press("Enter")
        time.sleep(0.3)
    time.sleep(0.3)


tipoPeriodo = '01'
periodoEscolar = str(easygui.enterbox("Periodo Escolar (346, 348, etc...):", title="Periodo"))
nivAcademico = '02'
gradoAcademico = '03'
inscripcion = str(easygui.enterbox("Inscripcion (01, 05?):", title="Tipo de Inscripción"))
fase = '01'
porcentaje = '1.00'
planInput=str(easygui.enterbox("Plan de estudios a registrar (420, 430, etc.):", title="Plan"))
modalidad = switch_modalidad(planInput)
fechaExamen=str(easygui.enterbox("Fecha del examen: ", title="Fecha"))
lista_errores = []

msg ="¿Que examen parcial es?"
title = "Número de parcial"
choices = ["Primer parcial", "Segundo parcial", "Tercer parcial"]
parcialBox = str(choicebox(msg, title, choices))


for i in range(9, m_row + 1):
        universidadCelda = sheet_obj.cell(row = i, column = 3)
        universidad = str(universidadCelda.value)

        if 'UNIVERSIDAD' in universidad:
            sheet_obj.delete_rows(i,8)

wb_obj.save(path) 
time.sleep(0.5)

if pyautogui.locateOnScreen(CAMPOS1):
    pyautogui.moveTo(pyautogui.locateCenterOnScreen(CAMPOS1))
    pyautogui.move(63, -30, 0) #Tipo Periodo
    pyautogui.click()
    pyautogui.click()
    pyautogui.typewrite(tipoPeriodo)
    pyautogui.press("Enter")
    time.sleep(0.4)
    pyautogui.move(0, 18, 0) #Periodo Escolar
    pyautogui.click()
    pyautogui.click()
    pyautogui.typewrite(periodoEscolar)
    pyautogui.press("Enter")
    time.sleep(0.4)
    pyautogui.move(0, 21, 0) #Nivel Academico
    pyautogui.click()
    pyautogui.click()
    pyautogui.typewrite(nivAcademico)
    pyautogui.press("Enter")
    time.sleep(0.4)
    pyautogui.move(0, 22, 0) #Grado Academico
    pyautogui.click()
    pyautogui.click()
    pyautogui.typewrite(gradoAcademico)
    pyautogui.press("Enter")
    time.sleep(0.4)

if pyautogui.locateOnScreen(CAMPOS2):
    pyautogui.moveTo(pyautogui.locateCenterOnScreen(CAMPOS2))
    pyautogui.move(63, -45, 0) #Modalidad
    pyautogui.click()
    pyautogui.click()
    pyautogui.typewrite(modalidad)
    pyautogui.press("Enter")
    time.sleep(0.4)
    pyautogui.move(0, 21, 0) #Plan Estudio
    pyautogui.click()
    pyautogui.click()
    pyautogui.typewrite(planInput)
    pyautogui.press("Enter")
    time.sleep(0.4)
    pyautogui.move(0, 23, 0) #Inscripcion
    pyautogui.click()
    pyautogui.click()
    pyautogui.typewrite(inscripcion)
    pyautogui.press("Enter")
    time.sleep(0.4)
    pyautogui.move(0, 23, 0) #Fase
    pyautogui.click()
    pyautogui.click()
    pyautogui.typewrite(fase)
    pyautogui.press("Enter")
    time.sleep(0.4)
    pyautogui.move(0, 21, 0) #Tipo de Evaluacion
    pyautogui.click()
    pyautogui.click()
    pyautogui.typewrite(switch_parcial(parcialBox))
    pyautogui.press("Enter")
    time.sleep(0.4)
    if pyautogui.locateOnScreen(ERROR):
        pyautogui.press("Enter")

for i in range(9, m_row + 1):
        clavesCelda = sheet_obj.cell(row = i, column = 2)
        clave = str(clavesCelda.value)
        if not (clave == "---") and not (clave == 'None'):
            if len(clave) == 1:
                sheet_obj.cell(row = i, column = 2).value = f"00{clave}"
            if len(clave) == 2:
                sheet_obj.cell(row = i, column = 2).value = f"0{clave}"

for i in range(9, m_row + 1):
        materiaCelda = sheet_obj.cell(row = i, column = 3)
        materia = str(materiaCelda.value)
        clavesCelda = sheet_obj.cell(row = i, column = 2)
        clave = str(clavesCelda.value)

        if not (clave == "---") and not (clave == 'None'):
            if pyautogui.locateOnScreen(CAMPOS3):
                pyautogui.moveTo(pyautogui.locateCenterOnScreen(CAMPOS3))
                pyautogui.move(63, -25, 0) #Materia
                pyautogui.click()
                pyautogui.click()
                pyautogui.typewrite(clave)
                pyautogui.press("Enter")
                time.sleep(0.4)
                if pyautogui.locateOnScreen(ERROR):
                    create_error_list(clave,materia) #Control de errores
                    continue
                if pyautogui.locateOnScreen(WARNING):
                    pyautogui.press("Enter") #Control de materias repetidas
                    if pyautogui.locateOnScreen(ERROR):
                        create_error_list(clave,materia) #Control de errores
                        continue
                    continue
                pyautogui.move(0, 21, 0) #Porcentaje
                pyautogui.click()
                pyautogui.click()
                pyautogui.typewrite(porcentaje)
                pyautogui.press("Enter")
                time.sleep(0.30)
                pyautogui.move(-4, 23, 0) #Fecha Examen
                pyautogui.click()
                pyautogui.click()
                pyautogui.press("delete")
                pyautogui.press("backspace")
                pyautogui.press("backspace")
                pyautogui.typewrite(fechaExamen)
                pyautogui.press("Enter")
                time.sleep(0.30)
            else:
                print(f"NO SE REGISTRÓ: {clave} (fila {i} del Excel)")
               
            if pyautogui.locateOnScreen(CAMPOS4):
                pyautogui.moveTo(pyautogui.locateCenterOnScreen(CAMPOS4))
                pyautogui.move(94, -25, 0) #Muestra calif WEB
                pyautogui.click()
                time.sleep(0.30)
                pyautogui.move(40, 21, 0) #Modifica Evaluacion Internet
                pyautogui.click()
                time.sleep(0.30)
                pyautogui.move(0, 21, 0) #Captura evaluacion web
                pyautogui.click()
                time.sleep(0.5)
                pyautogui.press("Enter")
                print(f"{clave} - {materia} Registrada")
            else:
                 print(f"NO SE REGISTRÓ: {clave} (fila {i} del Excel)")

            
            time.sleep(0.35)
            if pyautogui.locateOnScreen(ERROR):
                   create_error_list(clave,materia)

mensaje = f"Plan terminado!"

if not len(lista_errores) == 0:
    error_list = open(f"ListaClavesError{planInput}-{inscripcion}-{switch_parcial(parcialBox)}.txt", "w")
    error_list.writelines(lista_errores)
    error_list.close()
    mensaje = f"Plan terminado!, {len(lista_errores)} claves de materias que tuvieron error"

time.sleep(3)
messagebox.showinfo("Aviso", mensaje)
sys.exit()