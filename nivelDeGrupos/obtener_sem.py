import pandas as pd
import os

import pyautogui
import time

filename = r'C:\Users\DELL\Desktop\SS\Programas SS Dic 2022 - Mayo 2023\Fuera de Programa\proceso.txt'
semestres = ["PRIMER SEMESTRE","SEGUNDO SEMESTRE","TERCER SEMESTRE","CUARTO SEMESTRE","QUINTO SEMESTRE","SEXTO SEMESTRE", "SEPTIMO SEMESTRE","OCTAVO SEMESTRE","NOVENO SEMESTRE","DECIMO SEMESTRE","ONCEAVO SEMESTRE"]
posicion_sem = []
sem_baja = []
carrera = ''
def semestre_baja(filename):
    print("Dentro de semestre_baja")
    with open(filename, 'r', encoding='utf-8') as file:
        data = file.read()
    
    for i,line in enumerate(data.splitlines()):
        if not line.strip():
            continue
        if "LICENCIADO EN CIENCIAS COMPUTA" in line:
            carrera = "LC15"
        elif "LICENCIATURA EN CIENCIAS COMPU" in line:
            carrera = "LC23"
        elif "LIC. EN MULTIMEDIA Y ANIMACION" in line:
            carrera = "MA15"
        elif "LICENCIADO EN ACTUARIA" in line:
            carrera = "LA15"
        elif "LICENCIADO EN FISICA" in line:
            carrera = "LF15"
        elif "LICENCIADO EN MATEMATICAS" in line:
            carrera = "LM15"
        elif "LIC. EN SEGURIDAD EN TEC. DE I" in line:
            carrera = "LS15"
        for semestre in semestres:
            if semestre in line:
                posicion_sem.append(i)


    for i, line in enumerate(data.split()):
        if i in posicion_sem:

            proxima_posicion = None

            for valor in posicion_sem:
                if valor > i:
                    proxima_posicion = valor
                    
                    break
            if proxima_posicion is not None:
                sig_lineas = data.splitlines()[i:proxima_posicion]
                #print("Se pudo")
            else:
                sig_lineas = data.splitlines()[i:]

            #print("Semestre actual: ",sig_lineas[0])
            for linea in sig_lineas[1:]:
                if not linea.strip():
                    continue
                
                if linea[131:] !='':
                    
                    val = linea[131:]
                    print("Valor",linea)
                    print("val: ",val)
                    if val == 'NP' or val == 'NC' or val =='SD' or not val.isdigit():
                        sem_baja.append(sig_lineas[0])
                    elif int(val)<70:
                        sem_baja.append(sig_lineas[0])

                    print("Semestre actual: ",sig_lineas[0])
 
                    #if int(linea[131:]) < 70:
                    #    print(linea[131:])
                

        
    posicion_sem.clear()
    semestre_fuera = 0
    print("Tupla: ",sem_baja)
    
    if not sem_baja:
        print("No hay materias en 6ta oportunidad")
        return
    else:
        print("Continua..")

    if sem_baja[0]:
        print("Estos son los semestres donde hay sextas: ",sem_baja[0])

        if "PRIMER SEMESTRE" in sem_baja[0]:
            semestre_fuera = 1
        elif sem_baja[0] == "    SEGUNDO SEMESTRE":
            semestre_fuera = 2
        elif sem_baja[0] == "    TERCER SEMESTRE":
            semestre_fuera = 3
        elif sem_baja[0] == "    CUARTO SEMESTRE":
            semestre_fuera = 4
        elif sem_baja[0] == "    QUINTO SEMESTRE":
            semestre_fuera = 5
        elif sem_baja[0] == "    SEXTO SEMESTRE":
            semestre_fuera = 6
        elif sem_baja[0] == "    SEPTIMO SEMESTRE":
            semestre_fuera = 7
        elif sem_baja[0] == "    OCTAVO SEMESTRE":
            semestre_fuera = 8
        elif sem_baja[0] == "    NOVENO SEMESTRE":
            semestre_fuera = 9
        elif sem_baja[0] == "    DECIMO SEMESTRE":
            semestre_fuera = 10
        elif sem_baja[0] == "    ONCEAVO SEMESTRE":
            semestre_fuera = 11
    else:
        semestre_fuera = 0
    
    if semestre_fuera !=0:
        print("Semestre donde salio el alumno: ",semestre_fuera)
    else:
        print("El alumno no se encuentra en 6ta")
    
    sem_baja.clear()
    
    return semestre_fuera, carrera
    
def mostrar_ubicacion_del_mouse():
    try:
        while True:
            x, y = pyautogui.position()
            print(f"Ubicación del mouse: x={x}, y={y}")
            time.sleep(1)  # Espera un segundo
    except KeyboardInterrupt:
        # Si se presiona Ctrl+C, se detiene la función
        print("La función se ha detenido.")

# Para ejecutar la función, simplemente llámala
#mostrar_ubicacion_del_mouse()
