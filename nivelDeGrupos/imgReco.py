from tkinter.filedialog import askopenfilename
import pyautogui
import openpyxl 

#C:\Users\DELL\Desktop\SS\Programas SS Dic 2022 - Mayo 2023\CargaHorarios Ene 2023\Img reco
print("selecciona el archivo xlsx de prueba") 
path = askopenfilename()

# path = "C:\\Users\\Usuario\\Documents\\CargaHorarios Ene 2023\\Img reco\\Test.xlsx"
wb_obj = openpyxl.load_workbook(path)
sheet_obj = wb_obj.active 
m_row = sheet_obj.max_row
max_row = sheet_obj.max_column
Error = None

ErrorImg = "C:\\Users\\Usuario\\Documents\\CargaHorarios Ene 2023\\Img reco\\Error.PNG"


ErrorLoc = pyautogui.locateCenterOnScreen(ErrorImg, confidence=0.7)

if ErrorLoc == None:
    x, y = pyautogui.locateCenterOnScreen(
        "C:\\Users\\Usuario\\Documents\\CargaHorarios Ene 2023\\Img reco\\num5.PNG", confidence=0.8)
    pyautogui.moveTo(x, y, duration=0.1)
    pyautogui.leftClick()

    x, y = pyautogui.locateCenterOnScreen(
        "C:\\Users\\Usuario\\Documents\\CargaHorarios Ene 2023\\Img reco\\Suma.PNG", confidence=0.6)
    pyautogui.moveTo(x, y, duration=0.1)
    pyautogui.leftClick()

    x, y = pyautogui.locateCenterOnScreen(
        "C:\\Users\\Usuario\\Documents\\CargaHorarios Ene 2023\\Img reco\\num7.PNG", confidence=0.6)
    pyautogui.moveTo(x, y, duration=0.1)
    pyautogui.leftClick()

    x, y = pyautogui.locateCenterOnScreen(
        "C:\\Users\\Usuario\\Documents\\CargaHorarios Ene 2023\\Img reco\\Igual.PNG", confidence=0.6)
    pyautogui.moveTo(x, y, duration=0.1)
    pyautogui.leftClick()
else:
    alert = pyautogui.alert(text="Operacion terminada",
                            title="Error!", button="OK")
    if alert.upper() == "OK":
        print("Error")
