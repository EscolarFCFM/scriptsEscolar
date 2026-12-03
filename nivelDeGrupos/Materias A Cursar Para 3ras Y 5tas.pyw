import pyautogui, sys
from tkinter.filedialog import askdirectory, askopenfilename, askopenfilenames
import openpyxl 
import array as arr
import time
import easygui
import os
import pyperclip

#parar programa en cualquier momento necesario



#constantes a considerar
ErrorSexta = r'C:\Users\DELL\Desktop\Programas Alex\Menu Principal\img Materias a cursar 3 y 5tas\ErrorSexta.png'
ErrorCarrera = r'C:\Users\DELL\Desktop\Programas Alex\Menu Principal\img Materias a cursar 3 y 5tas\ErrorCarrera.png'
nivel_academico = "02"
grado_academico = "03"
tipo_periodo = "01"
periodo_escolar = "350" #CAMBIAR DEPENDIENDO EL PERIODO ESCOLAR

#pedir al usuario que ingrese un archivo
pyautogui.alert("Ingrese la ubicacion del Archivo de Excel (el mensaje se cerrara solo en 2 segundos)", timeout=2000)
path = askopenfilename(filetypes=[("Excel files", ".xlsx .xls")])
wb_obj = openpyxl.load_workbook(path)

#Pedir al usuario que ingrese la modalidad con verificacion si captura 1 o 4 o 5
modalidad = easygui.enterbox("Ingrese la modalidad (1, 4 o 5)", title="Modalidad")
if modalidad == None:
        sys.exit()
while not modalidad == "1" and not modalidad == "4" and not modalidad == "5":
    modalidad = easygui.enterbox(str(modalidad) + " No es opción , Ingrese la modalidad (1, 4 o 5)", title="Modalidad")
    if modalidad == None:
        sys.exit()


sheet_obj = wb_obj.active
m_row = sheet_obj.max_row
max_row = sheet_obj.max_column
print(f"Se abrió {path} con {m_row} filas")

easygui.msgbox("Tienes 10 segundos para ir a Nivel Academico", title="simple gui")
time.sleep(10)

#ingresa los datos de captura de plan
pyautogui.write(str(nivel_academico))
pyautogui.press('Enter')
pyautogui.write(str(grado_academico))
pyautogui.press('Enter')
pyautogui.write(modalidad)
pyautogui.press('Enter')
pyautogui.write(tipo_periodo)
pyautogui.press('Enter')
pyautogui.write(periodo_escolar)
pyautogui.press('Enter')

#Borrar por unica vez la matricula "0000000"
pyautogui.press('right')
pyautogui.press('right')
pyautogui.press('right')
pyautogui.press('right')
pyautogui.press('right')
pyautogui.press('right')
pyautogui.press('right')
pyautogui.press('backspace')
pyautogui.press('backspace')
pyautogui.press('backspace')
pyautogui.press('backspace')
pyautogui.press('backspace')
pyautogui.press('backspace')
pyautogui.press('backspace')
time.sleep(0.3)

#lee la matricula de la hoja de excel y la captura
for i in range(2, m_row+1):
    capturado = sheet_obj.cell(row = i, column = 3)
    matricula = sheet_obj.cell(row = i, column = 1)
    print (matricula.value)

    if not capturado.value == "Capturado":

        pyautogui.write(str(matricula.value))
        pyautogui.press('Enter')
        time.sleep(1)
        try:
            time.sleep(0.2)
            pyautogui.locateOnScreen(ErrorCarrera)
            print("Error carrera")
            pyautogui.press('Enter')
            continue
        except:
            pass
            
#La cantidad de downs depende del tipo de inscipcion (en este caso tipo de inscripcion 5, Asesoria Ordinaria)

        pyautogui.press('down')
        pyautogui.press('Enter')
        time.sleep(0.3)
        pyautogui.press('down')
        pyautogui.press('down')
        pyautogui.press('down')
        pyautogui.press('down')
        pyautogui.press('down')
        pyautogui.press('Enter')  
        time.sleep(0.3)  

        try:
            pyautogui.locateOnScreen(ErrorSexta)
            print("Error Sexta")
            pyautogui.press('Enter')
            sheet_obj[f'D{i}'] = "Sexta Reprobada"
            wb_obj.save(path)
        except:
            pass
    
        sheet_obj[f'C{i}'] = "Capturado"
        wb_obj.save(path)
        
        pyautogui.press('backspace')
        time.sleep(0.2)
    print("Siguiente: " + str(i))

#Mensaje de finalizacion
easygui.msgbox("Proceso Terminado", title="simple gui")
sys.exit()