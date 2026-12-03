import pandas as pd
import os
import pyautogui, time, os, sys, pyperclip, tkinter, inspect

import tkinter as tk
from tkinter import messagebox

from collections.abc import Iterable

from obtener_sem import semestre_baja

filename = r'C:\Users\DELL\Desktop\SS\Programas SS Dic 2022 - Mayo 2023\Fuera de Programa\proceso.txt'
def archivo(filename):
    with open(filename, 'r', encoding='utf-8') as file:
        data = file.read()
    # Columnas deseadas
    columns = [ "Matricula", "Nombre", "Sexo", "Situacion", "Sem", "Carrera", "Ingreso","Semestre Fuera"]

    # Comprueba si todas las columnas requeridas están presentes en los datos
    if filename:
        df = pd.DataFrame(columns=columns)
        for line in data.splitlines():
            if " 6a. " in line:
                periodo = line.split("OPORTUNIDAD DEL ",1)
                periodo = periodo[1]
                #print(f'Este es el periodo: {periodo}')

        for line in data.splitlines():
            if not line.strip():  # skip empty lines
                continue

            # Dividir la cadena en las posiciones especificadas
            matricula = line[6:13].strip()
            nombre = line[17:54].strip()
            sexo = line[61:62].strip()
            situacion = line[68:70].strip()
            sem = line[76:79].strip()
            #carrera = line[80:86].strip()
            ingreso = line[89:].strip()

            # Ignore lines without matricula (e.g., headers)
            if matricula.isnumeric():
                baja= moviendo_siase(matricula)
                print("Valor de BAJA: ",baja)
                print("Tipo de valor de BAJA:",type(baja))
                #print("Lista:",baja)
                
                if isinstance(baja, Iterable):
                    for tupla in baja:
                        if tupla is not None:
                            print("Tupla: ",tupla)
                            if isinstance(tupla,tuple):
                                if len(tupla)== 2:
                                    semestre_afuera, carrera = tupla
                                else:
                                    semestre_afuera, carrera = None, None
                            elif isinstance(tupla, list) and len(tupla) == 1 and isinstance(tupla[0], tuple):
                                semestre_afuera, carrera = tupla[0]
                            else: 
                                semestre_afuera, carrera = None, None
                                
                            if semestre_afuera is not None or carrera is not None:
                                serie_a_agregar = pd.Series([matricula, nombre, sexo, situacion, sem, carrera, ingreso, semestre_afuera], index=columns)
                                df = pd.concat([df, serie_a_agregar.to_frame().T], ignore_index=True)
                                print("añadido")
                        else:
                            print("Es un valor nulo")
                        
                        

        df['PERIODO'] = periodo


        # Define la ruta de la carpeta
        folder_path = "./Fuera/"

        # Comprueba si la carpeta existe, y si no, crea la carpeta
        if not os.path.exists(folder_path):
            os.makedirs(folder_path)

        # Obtiene el nombre base del archivo de entrada
        #nombre_archivo_base = os.path.splitext(os.path.basename(filename))[0]
        nombre_archivo = "Archivo_fuera_de_Programa.xlsx"

        # Une la ruta de la carpeta con el nombre del archivo
        file_path = os.path.join(folder_path, nombre_archivo)

        df.to_excel(file_path, index=False, engine='openpyxl')

        print(f"Archivo {nombre_archivo} creado con éxito en la carpeta Fuera")
    else:
        print("Archivo no correspone al formato")

def moviendo_siase(matricula):
    sel =  r"C:\Users\DELL\Desktop\Programas Alex\Menu Principal\Imagenes Programa\Seleccione.png"
    sel2 = r"C:\Users\DELL\Desktop\Programas Alex\Menu Principal\Imagenes Programa\Seleccione2.png"
    kar =  r"C:\Users\DELL\Desktop\Programas Alex\Menu Principal\Imagenes Programa\So.png"
#def moviendo_siase():
    #salida = r'C:\Users\DELL\Desktop\Programas Alex\Menu Principal\Imagenes Programa\Salir.png'
    ventana = tk.Tk()
    ventana.withdraw()  # Oculta la ventana
    
    imagenes_a_esperar = [r'C:\Users\DELL\Desktop\Programas Alex\Menu Principal\Imagenes Programa\Lcc.png',
                          r'C:\Users\DELL\Desktop\Programas Alex\Menu Principal\Imagenes Programa\Actuaria.png',
                          r'C:\Users\DELL\Desktop\Programas Alex\Menu Principal\Imagenes Programa\Fisica.png',
                          r'C:\Users\DELL\Desktop\Programas Alex\Menu Principal\Imagenes Programa\Lmad.png',
                          r'C:\Users\DELL\Desktop\Programas Alex\Menu Principal\Imagenes Programa\Lsti.png',
                          r'C:\Users\DELL\Desktop\Programas Alex\Menu Principal\Imagenes Programa\Matematicas.png'
    
    ]
    intentos_maximos = 8

    #messagebox.showinfo("Aviso","Preparate...")
    
    #messagebox.showinfo("Aviso","Inicia")
    pyautogui.PAUSE=1.5
    pyautogui.click(pyautogui.locateCenterOnScreen(r"C:\Users\DELL\Desktop\Programas Alex\Menu Principal\Imagenes Programa\Reportes.png"))
    pyautogui.move(0,20)
    pyautogui.move(300,0)
    pyautogui.move(300,0)
    pyautogui.click()
    if pyautogui.locateOnScreen(kar):
        print("AQUI")
        pyautogui.moveTo(pyautogui.locateCenterOnScreen(r"C:\Users\DELL\Desktop\Programas Alex\Menu Principal\Imagenes Programa\So.png",confidence=0.5))
        pyautogui.click()
    else:
        print("No se hallo")
    pyautogui.typewrite(matricula)
    pyautogui.press("enter")
    if pyautogui.locateOnScreen(sel) is not None:
        pyautogui.click(pyautogui.locateCenterOnScreen(r"C:\Users\DELL\Desktop\Programas Alex\Menu Principal\Imagenes Programa\Seleccione.png"))
    elif pyautogui.locateOnScreen(sel2) is not None:
        pyautogui.click(pyautogui.locateCenterOnScreen(r"C:\Users\DELL\Desktop\Programas Alex\Menu Principal\Imagenes Programa\Seleccione2.png"))
    intentos = 0
    
    while intentos < intentos_maximos:
        carreras_encontradas = []
        for imagen_a_esperar in imagenes_a_esperar:
            if pyautogui.locateOnScreen(imagen_a_esperar) is not None:
                carreras_encontradas.append(imagen_a_esperar) 
        if carreras_encontradas:
            # Al menos una imagen deseada fue encontrada
            print(f"Se encontraron {len(carreras_encontradas)} imágenes:")
            for c in carreras_encontradas:
                print(c)
                   
            if len(carreras_encontradas) > 1:
                print("Entramos en una lista grande")
                cont = 0
                valores = []
                for imagen_encontrada in carreras_encontradas:
                    print("CARRERA: \n",imagen_encontrada)
                    if cont > 0:
                        pyautogui.typewrite(matricula)
                        pyautogui.press("enter")
                        try:
                            pyautogui.click(pyautogui.locateCenterOnScreen(r"C:\Users\DELL\Desktop\Programas Alex\Menu Principal\Imagenes Programa\Seleccione2.png"))
                            print("hecho")
                        except:
                            print("Error")
                        pyautogui.click(pyautogui.locateCenterOnScreen(imagen_encontrada))
                        pyautogui.press("enter")
                        pyautogui.press("enter")  
                        pyautogui.press("enter")
                        pyautogui.moveTo(480,490,1)
                        pyautogui.click()
                        with pyautogui.hold("ctrl"):
                            pyautogui.press("a")
                            pyautogui.press("c")
                        kardex = ventana.clipboard_get()
                        with open("proceso.txt", "w", encoding="utf8") as f:
                            f.writelines(kardex)
                        ##2016071
                        p = semestre_baja(filename)
                        print("Semestre donde se dio de baja y carrera perteneciente",p)

                        pyautogui.moveTo(pyautogui.locateCenterOnScreen(r"C:\Users\DELL\Desktop\Programas Alex\Menu Principal\Imagenes Programa\salida.png",confidence=0.8))
                        pyautogui.click()
                        pyautogui.moveTo(pyautogui.locateCenterOnScreen(r'C:\Users\DELL\Desktop\Programas Alex\Menu Principal\Imagenes Programa\Cancelar.png',confidence=0.8))
                        pyautogui.click()
                        valores.append(p)
                        cont+=1  
                    else:
                        pyautogui.click(pyautogui.locateCenterOnScreen(imagen_encontrada))
                        pyautogui.press("enter")
                        pyautogui.press("enter")  
                        pyautogui.press("enter")
                        pyautogui.moveTo(480,490,1)
                        pyautogui.click()
                        with pyautogui.hold("ctrl"):
                            pyautogui.press("a")
                            pyautogui.press("c")
                        kardex = ventana.clipboard_get()
                        with open("proceso.txt", "w", encoding="utf8") as f:
                            f.writelines(kardex)
                        ##2016071
                        valor = semestre_baja(filename)     

                        pyautogui.moveTo(pyautogui.locateCenterOnScreen(r"C:\Users\DELL\Desktop\Programas Alex\Menu Principal\Imagenes Programa\salida.png",confidence=0.8))
                        pyautogui.click()
                        pyautogui.moveTo(pyautogui.locateCenterOnScreen(r'C:\Users\DELL\Desktop\Programas Alex\Menu Principal\Imagenes Programa\Cancelar.png',confidence=0.8))
                        pyautogui.click()
                        cont+=1
                return valor,valores
            
                #print("Ciclo numero: ",cont)
            else:
                for imagen_encontrada in carreras_encontradas:
                    pyautogui.click(pyautogui.locateCenterOnScreen(imagen_encontrada))
                    pyautogui.press("enter")
                    pyautogui.press("enter")  
                    pyautogui.press("enter")
                    pyautogui.moveTo(480,490,1)
                    pyautogui.click()
                    with pyautogui.hold("ctrl"):
                        pyautogui.press("a")
                        pyautogui.press("c")
                    kardex = ventana.clipboard_get()
                    with open("proceso.txt", "w", encoding="utf8") as f:
                        f.writelines(kardex)
                    ##2016071
                    valor = semestre_baja(filename)     

                    pyautogui.moveTo(pyautogui.locateCenterOnScreen(r"C:\Users\DELL\Desktop\Programas Alex\Menu Principal\Imagenes Programa\salida.png",confidence=0.8))
                    pyautogui.click()
                    pyautogui.moveTo(pyautogui.locateCenterOnScreen(r'C:\Users\DELL\Desktop\Programas Alex\Menu Principal\Imagenes Programa\Cancelar.png',confidence=0.8))
                    pyautogui.click()
                    pyautogui.moveTo(pyautogui.locateCenterOnScreen(r'C:\Users\DELL\Desktop\Programas Alex\Menu Principal\Imagenes Programa\SalirBlanco.png',confidence=0.8))
                    pyautogui.click()
                    
                    return [valor]


        intentos += 1
    print("Semestre de baja obtenido")
    pyautogui.moveTo(pyautogui.locateCenterOnScreen(r'C:\Users\DELL\Desktop\Programas Alex\Menu Principal\Imagenes Programa\SalirBlanco.png',confidence=0.8))
    pyautogui.click()



def ubicacion():
     posicion = pyautogui.position()
     print("Ubicacion",posicion)
     pyautogui.moveTo(100,300,1)
#ubicacion()
