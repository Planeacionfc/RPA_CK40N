
import os
from dotenv import load_dotenv
import win32com.client
from sap_library.sap_scripting import Sap, Transaction
import datetime
from datetime import datetime  # noqa: F811
import pandas as pd
import tkinter as tk
from tkinter import messagebox
from openpyxl import load_workbook
import pyautogui
import pyperclip
import re   
import time

# pip install C:\Users\prac.planeacionfi\SAP_scripting
load_dotenv()
class CK40N:

    def __init__(self, ticket, referencias, centros):
        self.ticket = ticket
        self.referencias = referencias
        self.centros = centros

    def log_sap(self):
        """
        Se conecta a una instancia de SAP y abre la transacción necesaria.
        """
        sap_instance = Sap(os.getenv("USER_SAP"), os.getenv("PASSWORD_SAP"))
        return CK40N.transaccion(sap_instance, self)

    def transaccion(sap_instance, self):

        try:
            fecha_actual = datetime.now().strftime('%Y-%m-%d')
            df = pd.DataFrame({
                'FECHA': [fecha_actual] * len(self.referencias),
                'TICKET': [self.ticket] * len(self.referencias),
                'REFERENCIA': self.referencias,
                'ESTATUS': ""
            })
            base_dir = os.path.expanduser('~')  # Directorio de usuario
            sub_dirs = ['Prebel S.A BIC', 'Planeación Financiera - Documentos', 'COSTOS', 'Repositorio cálculo de costos CK40N']
            file_name = 'Ref_2024.xlsx'
            ruta_excel = os.path.join(base_dir, *sub_dirs, file_name)

            # Verificar si el archivo ya existe
            if os.path.exists(ruta_excel):
                # Leer el archivo existente
                df_existente = pd.read_excel(ruta_excel)
                # Concatenar los datos nuevos con los existentes
                df_final = pd.concat([df_existente, df], ignore_index=True)
            else:
                # Si el archivo no existe, solo usar los nuevos datos
                df_final = df
            # Guardar el DataFrame actualizado en el archivo Excel
            df_final.to_excel(ruta_excel, index=False)

            sap_instance = Transaction(sap_instance.get_session(),"CK40N") 
            sap_instance.open_transaction()

            # A partir de aqui empieza el proceso de la transaccion seleccionada
            sap_instance.sap_session.findById("wnd[0]/tbar[1]/btn[5]").press()

            # DATOS CC
            import db
            num = db.calc_num()
            sap_instance.sap_session.findById("wnd[0]/usr/ctxtKALA-KALAID").text = 'CAL_'+num
            fecha_actual = datetime.now().strftime('%d.%m.%y')
            sap_instance.sap_session.findById("wnd[0]/usr/ctxtKALA-KALADAT").text = fecha_actual
            sap_instance.sap_session.findById("wnd[0]/usr/txtKALA-KALABEZ").text ='Ticket#'+self.ticket
            sap_instance.sap_session.findById("wnd[0]/usr/ssubSC_MAIN_SUBSCREEN:SAPLCKCC01:2100/subSC_COMMONDATA:SAPLCKCC02:3100/tabsCOMDATASTRIP/tabpCOST/ssubCOSTING:SAPLCKCC02:3110/ctxtKALV-KLVAR").text ='ZPC1'
            sap_instance.sap_session.findById("wnd[0]/usr/ssubSC_MAIN_SUBSCREEN:SAPLCKCC01:2100/subSC_COMMONDATA:SAPLCKCC02:3100/tabsCOMDATASTRIP/tabpCOST/ssubCOSTING:SAPLCKCC02:3110/ctxtKALA-TVERS").text = "01"
            sap_instance.sap_session.findById("wnd[0]/usr/ssubSC_MAIN_SUBSCREEN:SAPLCKCC01:2100/subSC_COMMONDATA:SAPLCKCC02:3100/tabsCOMDATASTRIP/tabpCOST/ssubCOSTING:SAPLCKCC02:3110/ctxtKALA-KOKRS").text = "PRBE"
            sap_instance.sap_session.findById("wnd[0]/usr/ssubSC_MAIN_SUBSCREEN:SAPLCKCC01:2100/subSC_COMMONDATA:SAPLCKCC02:3100/tabsCOMDATASTRIP/tabpCOST/ssubCOSTING:SAPLCKCC02:3110/ctxtKALA-BUKRS").text = "1000"
            sap_instance.sap_session.findById("wnd[0]/usr/ssubSC_MAIN_SUBSCREEN:SAPLCKCC01:2100/subSC_COMMONDATA:SAPLCKCC02:3100/tabsCOMDATASTRIP/tabpCOST/ssubCOSTING:SAPLCKCC02:3110/ctxtKALA-BUKRS").caretPosition = 4

            # Apreta enter para seguir con los siguientes campos del calculo
            sap_instance.sap_session.findById("wnd[0]/usr/btnB_ENTER").press()

            # FECHAS
            sap_instance.sap_session.findById("wnd[0]/usr/ssubSC_MAIN_SUBSCREEN:SAPLCKCC01:2100/subSC_COMMONDATA:SAPLCKCC02:3100/tabsCOMDATASTRIP/tabpDATE/ssubDATES:SAPLCKCC02:3120/ctxtKALA-KADAT").text = fecha_actual
            sap_instance.sap_session.findById("wnd[0]/usr/ssubSC_MAIN_SUBSCREEN:SAPLCKCC01:2100/subSC_COMMONDATA:SAPLCKCC02:3100/tabsCOMDATASTRIP/tabpDATE/ssubDATES:SAPLCKCC02:3120/ctxtKALA-ALDAT").text = fecha_actual
            sap_instance.sap_session.findById("wnd[0]/usr/ssubSC_MAIN_SUBSCREEN:SAPLCKCC01:2100/subSC_COMMONDATA:SAPLCKCC02:3100/tabsCOMDATASTRIP/tabpDATE/ssubDATES:SAPLCKCC02:3120/ctxtKALA-BWDAT").text = fecha_actual

            # GUARDAR LA EJECUCION
            sap_instance.sap_session.findById("wnd[0]/tbar[0]/btn[11]").press()

            # SELECCIONAR LA COLUMNA DE LOS CALCULOS
            sap_instance.sap_session.findById("wnd[0]/usr/ssubSC_MAIN_SUBSCREEN:SAPLCKCC01:2100/subSC_PROCESS:SAPLCKCC02:3200/cntlC_PROCESS/shellcont/shell").currentCellColumn = "PARAMETER"
            sap_instance.sap_session.findById("wnd[0]/usr/ssubSC_MAIN_SUBSCREEN:SAPLCKCC01:2100/subSC_PROCESS:SAPLCKCC02:3200/cntlC_PROCESS/shellcont/shell").selectedRows = "0"
            sap_instance.sap_session.findById("wnd[0]/usr/ssubSC_MAIN_SUBSCREEN:SAPLCKCC01:2100/subSC_PROCESS:SAPLCKCC02:3200/cntlC_PROCESS/shellcont/shell").clickCurrentCell

            # ====================================================== #
            # PRIMER EJECUCION - EJECUCION DEL PROCESO CC (PRIMEZ PEZ)
            # ====================================================== #

            sap_instance.sap_session.findById("wnd[0]/usr/ssubSC_MAIN_SUBSCREEN:SAPLCKCC01:2100/subSC_PROCESS:SAPLCKCC02:3200/cntlC_PROCESS/shellcont/shell").selectedRows = "0"
            sap_instance.sap_session.findById("wnd[0]/usr/ssubSC_MAIN_SUBSCREEN:SAPLCKCC01:2100/subSC_PROCESS:SAPLCKCC02:3200/cntlC_PROCESS/shellcont/shell").clickCurrentCell()
            # DataFrame donde estan las referencias
            df_ref = pd.DataFrame({'REFERENCIA': self.referencias})

            # Convierte la serie a un DataFrame temporal para evitar el encabezado en el portapapeles
            df_ref_temp = pd.DataFrame(df_ref)
            df_ref_temp.to_csv(None, index=False, header=False, sep='\t', mode='w')
            df_ref_temp.to_clipboard(index=False, header=False)

            # ANEXAR REFERENCIAS
            sap_instance.sap_session.findById("wnd[0]/usr/btn%_CK_MATNR_%_APP_%-VALU_PUSH").press()
            sap_instance.set_values_in_multiple_selection()

            # ANEXAR CENTROS

            sap_instance.sap_session.findById("wnd[0]/usr/btn%_CK_WERKS_%_APP_%-VALU_PUSH").press()
            
            for i in range(3):  # Solo hay 3 campos en este caso
                try:
                    # Intentar acceder al índice correspondiente en self.centros
                    valor = self.centros[i]
                except IndexError:
                    # Si el índice no existe, asignar un valor predeterminado vacío
                    valor = ""
                
                # Actualizar el campo en SAP
                try:
                    # Requerimos guardar este paso del script en una variable para funcionalidad del ciclo
                    sap_id = f"wnd[1]/usr/tabsTAB_STRIP/tabpSIVA/ssubSCREEN_HEADER:SAPLALDB:3010/tblSAPLALDBSINGLE/ctxtRSCSEL_255-SLOW_I[1,{i}]"
                    sap_instance.sap_session.findById(sap_id).text = valor
                except Exception as e:
                    print(f"Error al actualizar el campo {i}: {e}")
            
            sap_instance.sap_session.findById("wnd[1]/tbar[0]/btn[0]").press()
            sap_instance.sap_session.findById("wnd[1]/tbar[0]/btn[8]").press()
            
            # DESMARCAR EJECUCION DE FONDO
            sap_instance.sap_session.findById("wnd[0]/usr/chkBACKGR").selected = False
            sap_instance.sap_session.findById("wnd[0]/tbar[0]/btn[11]").press()
            sap_instance.sap_session.findById("wnd[0]/tbar[0]/btn[3]").press()

            # VALIDAR PRIMER PEZ
            sap_instance.sap_session.findById("wnd[0]/usr/ssubSC_MAIN_SUBSCREEN:SAPLCKCC01:2100/subSC_PROCESS:SAPLCKCC02:3200/cntlC_PROCESS/shellcont/shell").currentCellColumn = "EXECUTE"
            sap_instance.sap_session.findById("wnd[0]/usr/ssubSC_MAIN_SUBSCREEN:SAPLCKCC01:2100/subSC_PROCESS:SAPLCKCC02:3200/cntlC_PROCESS/shellcont/shell").selectedRows = "0"
            sap_instance.sap_session.findById("wnd[0]/usr/ssubSC_MAIN_SUBSCREEN:SAPLCKCC01:2100/subSC_PROCESS:SAPLCKCC02:3200/cntlC_PROCESS/shellcont/shell").clickCurrentCell()

            # VALIDAR QUE NO HUBO ERROR PARA PODER EJECUTAR EL SIGUIENTE PEZ
            sap_instance.sap_session.findById("wnd[0]/usr/ssubSC_MAIN_SUBSCREEN:SAPLCKCC01:2100/subSC_PROCESS:SAPLCKCC02:3200/cntlC_PROCESS/shellcont/shell").setCurrentCell(0, "DESCRIPTION")
            sap_instance.sap_session.findById("wnd[0]/usr/ssubSC_MAIN_SUBSCREEN:SAPLCKCC01:2100/subSC_PROCESS:SAPLCKCC02:3200/cntlC_PROCESS/shellcont/shell").selectedRows = "0"
            pyautogui.hotkey('ctrl', 'c')
            status_pez1 = pyperclip.paste()
            status_no_error = r"(@5B\\QSin errores@)"
            match_no_error = re.search(status_no_error, status_pez1)
            if match_no_error: # SI ENTRA AQUI ES PORQUE NO HAY ERROR EN LA PRIMERA EJECUCION
                
                # =================================================== #
                # SEGUNDA EJECUCION - EXPLOSION ESTRUCT (SEGUNDO PEZ) #
                # =================================================== #

                # ENTRAR AL SEGUNDO PEZ
                sap_instance.sap_session.findById("wnd[0]/usr/ssubSC_MAIN_SUBSCREEN:SAPLCKCC01:2100/subSC_PROCESS:SAPLCKCC02:3200/cntlC_PROCESS/shellcont/shell").setCurrentCell(1, "PARAMETER")
                sap_instance.sap_session.findById("wnd[0]/usr/ssubSC_MAIN_SUBSCREEN:SAPLCKCC01:2100/subSC_PROCESS:SAPLCKCC02:3200/cntlC_PROCESS/shellcont/shell").selectedRows = "1"
                sap_instance.sap_session.findById("wnd[0]/usr/ssubSC_MAIN_SUBSCREEN:SAPLCKCC01:2100/subSC_PROCESS:SAPLCKCC02:3200/cntlC_PROCESS/shellcont/shell").clickCurrentCell()

                # ACCIONES DEL SEGUNDO PEZ
                sap_instance.sap_session.findById("wnd[0]/usr/chkBACKGR").selected = False
                sap_instance.sap_session.findById("wnd[0]/tbar[0]/btn[11]").press()
                sap_instance.sap_session.findById("wnd[0]/tbar[0]/btn[3]").press()

                # VALIDAR SEGUNDO PEZ
                sap_instance.sap_session.findById("wnd[0]/usr/ssubSC_MAIN_SUBSCREEN:SAPLCKCC01:2100/subSC_PROCESS:SAPLCKCC02:3200/cntlC_PROCESS/shellcont/shell").setCurrentCell(1, "EXECUTE")
                sap_instance.sap_session.findById("wnd[0]/usr/ssubSC_MAIN_SUBSCREEN:SAPLCKCC01:2100/subSC_PROCESS:SAPLCKCC02:3200/cntlC_PROCESS/shellcont/shell").selectedRows = "1"
                sap_instance.sap_session.findById("wnd[0]/usr/ssubSC_MAIN_SUBSCREEN:SAPLCKCC01:2100/subSC_PROCESS:SAPLCKCC02:3200/cntlC_PROCESS/shellcont/shell").clickCurrentCell()

                # VALIDAR QUE NO HUBO ERROR PARA PODER EJECUTAR EL SIGUIENTE PEZ
                sap_instance.sap_session.findById("wnd[0]/usr/ssubSC_MAIN_SUBSCREEN:SAPLCKCC01:2100/subSC_PROCESS:SAPLCKCC02:3200/cntlC_PROCESS/shellcont/shell").setCurrentCell(1, "DESCRIPTION")
                sap_instance.sap_session.findById("wnd[0]/usr/ssubSC_MAIN_SUBSCREEN:SAPLCKCC01:2100/subSC_PROCESS:SAPLCKCC02:3200/cntlC_PROCESS/shellcont/shell").selectedRows = "1"
                pyautogui.hotkey('ctrl', 'c')
                status_pez2 = pyperclip.paste()
                status_no_error = r"(@5B\\QSin errores@)"
                match_no_error = re.search(status_no_error, status_pez2)
                if match_no_error: # SI ENTRA AQUI ES PORQUE NO HAY ERROR EN LA SEGUNDA EJECUCION

                    # ================================================= #
                    # TERCERA EJECUCION - CALCULO DE COSTE (TERCER PEZ) #
                    # ================================================= #

                    # ENTRAR AL TERCER PEZ
                    sap_instance.sap_session.findById("wnd[0]/usr/ssubSC_MAIN_SUBSCREEN:SAPLCKCC01:2100/subSC_PROCESS:SAPLCKCC02:3200/cntlC_PROCESS/shellcont/shell").setCurrentCell(2, "PARAMETER")
                    sap_instance.sap_session.findById("wnd[0]/usr/ssubSC_MAIN_SUBSCREEN:SAPLCKCC01:2100/subSC_PROCESS:SAPLCKCC02:3200/cntlC_PROCESS/shellcont/shell").selectedRows = "2"
                    sap_instance.sap_session.findById("wnd[0]/usr/ssubSC_MAIN_SUBSCREEN:SAPLCKCC01:2100/subSC_PROCESS:SAPLCKCC02:3200/cntlC_PROCESS/shellcont/shell").clickCurrentCell()

                    # ACCIONES DEL TERCER PEZ
                    sap_instance.sap_session.findById("wnd[0]/usr/chkBACKGR").selected = False
                    sap_instance.sap_session.findById("wnd[0]/usr/chkPARALLEL").selected = True
                    sap_instance.sap_session.findById("wnd[0]/usr/txtSERVNUM").text = "4"
                    sap_instance.sap_session.findById("wnd[0]/tbar[0]/btn[11]").press()
                    sap_instance.sap_session.findById("wnd[0]/tbar[0]/btn[3]").press()

                    # VALIDAR TERCER PEZ
                    sap_instance.sap_session.findById("wnd[0]/usr/ssubSC_MAIN_SUBSCREEN:SAPLCKCC01:2100/subSC_PROCESS:SAPLCKCC02:3200/cntlC_PROCESS/shellcont/shell").setCurrentCell(2, "EXECUTE")
                    time.sleep(1.5)
                    sap_instance.sap_session.findById("wnd[0]/usr/ssubSC_MAIN_SUBSCREEN:SAPLCKCC01:2100/subSC_PROCESS:SAPLCKCC02:3200/cntlC_PROCESS/shellcont/shell").currentCellRow = 2
                    time.sleep(1.5)
                    sap_instance.sap_session.findById("wnd[0]/usr/ssubSC_MAIN_SUBSCREEN:SAPLCKCC01:2100/subSC_PROCESS:SAPLCKCC02:3200/cntlC_PROCESS/shellcont/shell").selectedRows = "2"
                    time.sleep(1.5)
                    sap_instance.sap_session.findById("wnd[0]/usr/ssubSC_MAIN_SUBSCREEN:SAPLCKCC01:2100/subSC_PROCESS:SAPLCKCC02:3200/cntlC_PROCESS/shellcont/shell").clickCurrentCell()
                    time.sleep(1.5)
                    sap_instance.sap_session.findById("wnd[0]/usr/ssubSC_MAIN_SUBSCREEN:SAPLCKCC01:2100/subSC_PROCESS:SAPLCKCC02:3200/cntlC_PROCESS/shellcont/shell").setCurrentCell(2, "EXECUTE")
                    time.sleep(1.5)
                    sap_instance.sap_session.findById("wnd[0]/usr/ssubSC_MAIN_SUBSCREEN:SAPLCKCC01:2100/subSC_PROCESS:SAPLCKCC02:3200/cntlC_PROCESS/shellcont/shell").currentCellRow = 2
                    time.sleep(1.5)
                    sap_instance.sap_session.findById("wnd[0]/usr/ssubSC_MAIN_SUBSCREEN:SAPLCKCC01:2100/subSC_PROCESS:SAPLCKCC02:3200/cntlC_PROCESS/shellcont/shell").selectedRows = "2"
                    time.sleep(1.5)
                    sap_instance.sap_session.findById("wnd[0]/usr/ssubSC_MAIN_SUBSCREEN:SAPLCKCC01:2100/subSC_PROCESS:SAPLCKCC02:3200/cntlC_PROCESS/shellcont/shell").clickCurrentCell()
                    time.sleep(1.5)

                    # VALIDAR QUE NO HUBO ERROR PARA PODER EJECUTAR EL SIGUIENTE PEZ
                    sap_instance.sap_session.findById("wnd[0]/usr/ssubSC_MAIN_SUBSCREEN:SAPLCKCC01:2100/subSC_PROCESS:SAPLCKCC02:3200/cntlC_PROCESS/shellcont/shell").setCurrentCell(2, "DESCRIPTION")
                    sap_instance.sap_session.findById("wnd[0]/usr/ssubSC_MAIN_SUBSCREEN:SAPLCKCC01:2100/subSC_PROCESS:SAPLCKCC02:3200/cntlC_PROCESS/shellcont/shell").selectedRows = "2"
                    pyautogui.hotkey('ctrl', 'c')
                    status_pez3 = pyperclip.paste()
                    status_no_error = r"(@5B\\QSin errores@)"
                    match_no_error = re.search(status_no_error, status_pez3)
                    if match_no_error: # SI ENTRA AQUI ES PORQUE NO HAY ERROR EN LA TERCERA EJECUCION

                        # ======================================== #
                        # CUARTA EJECUCION - ANÁLISIS (CUARTO PEZ) #
                        # ======================================== #
                        def mensaje_analisis():
                            # Crear una instancia de la ventana de Tkinter
                            root = tk.Tk()
                            root.title("VALIDAR COSTO")
                            root.geometry("400x150")
                            # Variable para controlar el estado de la ventana
                            continue_var = tk.BooleanVar(value=False)

                            def on_continue():
                                continue_var.set(True)
                                root.destroy()  # Cierra la ventana

                            message_label = tk.Label(root, text="Por favor continue cuando acabe su analisis de los costos".upper())
                            message_label.pack(pady=20)
                            ok_button = tk.Button(root, text="Continuar", command=on_continue)
                            ok_button.pack(pady=10)

                            # Manejar el cierre de la ventana con el botón de cerrar
                            root.protocol("WM_DELETE_WINDOW", on_continue)

                            # Mostrar la ventana y esperar a que el usuario cierre la ventana
                            root.mainloop()

                            # Esperar hasta que el usuario presione el botón "Continuar" o cierre la ventana
                            return continue_var.get()

                        # ENTRAR AL CUARTO PEZ
                        sap_instance.sap_session.findById("wnd[0]/usr/ssubSC_MAIN_SUBSCREEN:SAPLCKCC01:2100/subSC_PROCESS:SAPLCKCC02:3200/cntlC_PROCESS/shellcont/shell").setCurrentCell(3, "PARAMETER")
                        sap_instance.sap_session.findById("wnd[0]/usr/ssubSC_MAIN_SUBSCREEN:SAPLCKCC01:2100/subSC_PROCESS:SAPLCKCC02:3200/cntlC_PROCESS/shellcont/shell").selectedRows = "3"
                        sap_instance.sap_session.findById("wnd[0]/usr/ssubSC_MAIN_SUBSCREEN:SAPLCKCC01:2100/subSC_PROCESS:SAPLCKCC02:3200/cntlC_PROCESS/shellcont/shell").clickCurrentCell()

                        # ACCIONES CUARTO PEZ
                        sap_instance.sap_session.findById("wnd[1]/usr/cntlALV_CONTAINER_1/shellcont/shell").currentCellRow = 1
                        sap_instance.sap_session.findById("wnd[1]/usr/cntlALV_CONTAINER_1/shellcont/shell").selectedRows = "1"
                        sap_instance.sap_session.findById("wnd[1]/tbar[0]/btn[2]").press()
                        sap_instance.sap_session.findById("wnd[0]/usr/btn%_SO_WERKS_%_APP_%-VALU_PUSH").press()
                        # Este ciclo recorre los campos donde hay que poner los centros
                        for i in range(3):  
                            try:
                                valor = self.centros[i]
                            except IndexError:
                                valor = ""
                            try:
                                sap_id = f"wnd[1]/usr/tabsTAB_STRIP/tabpSIVA/ssubSCREEN_HEADER:SAPLALDB:3010/tblSAPLALDBSINGLE/ctxtRSCSEL_255-SLOW_I[1,{i}]"
                                sap_instance.sap_session.findById(sap_id).text = valor
                            except Exception as e:
                                print(f"Error al actualizar el campo {i}: {e}")
                        sap_instance.sap_session.findById("wnd[1]/tbar[0]/btn[0]").press()
                        sap_instance.sap_session.findById("wnd[1]").close()
                        sap_instance.sap_session.findById("wnd[2]/usr/btnSPOP-OPTION1").press()
                        sap_instance.sap_session.findById("wnd[0]/tbar[0]/btn[11]").press()
                        sap_instance.sap_session.findById("wnd[0]/tbar[0]/btn[3]").press()

                        # VALIDAR CUARTO PEZ
                        sap_instance.sap_session.findById("wnd[0]/usr/ssubSC_MAIN_SUBSCREEN:SAPLCKCC01:2100/subSC_PROCESS:SAPLCKCC02:3200/cntlC_PROCESS/shellcont/shell").setCurrentCell(3, "EXECUTE")
                        sap_instance.sap_session.findById("wnd[0]/usr/ssubSC_MAIN_SUBSCREEN:SAPLCKCC01:2100/subSC_PROCESS:SAPLCKCC02:3200/cntlC_PROCESS/shellcont/shell").currentCellRow = 3
                        sap_instance.sap_session.findById("wnd[0]/usr/ssubSC_MAIN_SUBSCREEN:SAPLCKCC01:2100/subSC_PROCESS:SAPLCKCC02:3200/cntlC_PROCESS/shellcont/shell").selectedRows = "3"
                        sap_instance.sap_session.findById("wnd[0]/usr/ssubSC_MAIN_SUBSCREEN:SAPLCKCC01:2100/subSC_PROCESS:SAPLCKCC02:3200/cntlC_PROCESS/shellcont/shell").clickCurrentCell()
                        time.sleep(2)
                        mensaje_analisis()
                        sap_instance.sap_session.findById("wnd[0]/tbar[0]/btn[3]").press()
                        sap_instance.sap_session.findById("wnd[1]/usr/btnSPOP-OPTION1").press()

                        # VALIDAR QUE NO HUBO ERROR PARA PODER EJECUTAR EL SIGUIENTE PEZ
                        sap_instance.sap_session.findById("wnd[0]/usr/ssubSC_MAIN_SUBSCREEN:SAPLCKCC01:2100/subSC_PROCESS:SAPLCKCC02:3200/cntlC_PROCESS/shellcont/shell").setCurrentCell(3, "DESCRIPTION")
                        sap_instance.sap_session.findById("wnd[0]/usr/ssubSC_MAIN_SUBSCREEN:SAPLCKCC01:2100/subSC_PROCESS:SAPLCKCC02:3200/cntlC_PROCESS/shellcont/shell").selectedRows = "3"
                        pyautogui.hotkey('ctrl', 'c')
                        status_pez4 = pyperclip.paste()
                        status_no_error = r"(@5B\\QSin errores@)"
                        match_no_error = re.search(status_no_error, status_pez4)
                        if match_no_error: # SI ENTRA AQUI ES PORQUE NO HAY ERROR EN LA CUARTA EJECUCION

                            # ===================================== #
                            # QUINTA EJECUCION - MARCA (QUINTO PEZ) #
                            # ===================================== #

                            # ENTRAR AL QUINTO PEZ
                            sap_instance.sap_session.findById("wnd[0]/usr/ssubSC_MAIN_SUBSCREEN:SAPLCKCC01:2100/subSC_PROCESS:SAPLCKCC02:3200/cntlC_PROCESS/shellcont/shell").setCurrentCell(4, "PARAMETER")
                            sap_instance.sap_session.findById("wnd[0]/usr/ssubSC_MAIN_SUBSCREEN:SAPLCKCC01:2100/subSC_PROCESS:SAPLCKCC02:3200/cntlC_PROCESS/shellcont/shell").selectedRows = "4"
                            sap_instance.sap_session.findById("wnd[0]/usr/ssubSC_MAIN_SUBSCREEN:SAPLCKCC01:2100/subSC_PROCESS:SAPLCKCC02:3200/cntlC_PROCESS/shellcont/shell").clickCurrentCell()
                            
                            # ACCIONES QUINTO PEZ
                            sap_instance.sap_session.findById("wnd[0]/usr/chkP_TEST").selected = False
                            sap_instance.sap_session.findById("wnd[0]/usr/chkP_BATCH").selected = False
                            sap_instance.sap_session.findById("wnd[0]/tbar[0]/btn[11]").press()
                            sap_instance.sap_session.findById("wnd[0]/tbar[0]/btn[3]").press()

                            # VALIDAR QUINTO PEZ
                            sap_instance.sap_session.findById("wnd[0]/usr/ssubSC_MAIN_SUBSCREEN:SAPLCKCC01:2100/subSC_PROCESS:SAPLCKCC02:3200/cntlC_PROCESS/shellcont/shell").setCurrentCell(4, "EXECUTE")
                            sap_instance.sap_session.findById("wnd[0]/usr/ssubSC_MAIN_SUBSCREEN:SAPLCKCC01:2100/subSC_PROCESS:SAPLCKCC02:3200/cntlC_PROCESS/shellcont/shell").currentCellRow = 4
                            sap_instance.sap_session.findById("wnd[0]/usr/ssubSC_MAIN_SUBSCREEN:SAPLCKCC01:2100/subSC_PROCESS:SAPLCKCC02:3200/cntlC_PROCESS/shellcont/shell").selectedRows = "4"
                            sap_instance.sap_session.findById("wnd[0]/usr/ssubSC_MAIN_SUBSCREEN:SAPLCKCC01:2100/subSC_PROCESS:SAPLCKCC02:3200/cntlC_PROCESS/shellcont/shell").clickCurrentCell()
                            sap_instance.sap_session.findById("wnd[0]/tbar[0]/btn[3]").press()
                            sap_instance.sap_session.findById("wnd[0]/usr/btnB_ENTER").press()

                            # VALIDAR QUE NO HUBO ERROR PARA PODER EJECUTAR EL SIGUIENTE PEZ
                            sap_instance.sap_session.findById("wnd[0]/usr/ssubSC_MAIN_SUBSCREEN:SAPLCKCC01:2100/subSC_PROCESS:SAPLCKCC02:3200/cntlC_PROCESS/shellcont/shell").setCurrentCell(4, "DESCRIPTION")
                            sap_instance.sap_session.findById("wnd[0]/usr/ssubSC_MAIN_SUBSCREEN:SAPLCKCC01:2100/subSC_PROCESS:SAPLCKCC02:3200/cntlC_PROCESS/shellcont/shell").selectedRows = "4"
                            pyautogui.hotkey('ctrl', 'c')
                            status_pez5 = pyperclip.paste()
                            status_no_error = r"(@5B\\QSin errores@)"
                            match_no_error = re.search(status_no_error, status_pez5)
                            if match_no_error: # SI ENTRA AQUI ES PORQUE NO HAY ERROR EN LA QUINTA EJECUCION

                                # ===================================== #
                                # SEXTA EJECUCION - LIBERAC (SEXTO PEZ) #
                                # ===================================== #

                                # ENTRAR AL SEXTO PEZ
                                sap_instance.sap_session.findById("wnd[0]/usr/ssubSC_MAIN_SUBSCREEN:SAPLCKCC01:2100/subSC_PROCESS:SAPLCKCC02:3200/cntlC_PROCESS/shellcont/shell").setCurrentCell(5, "PARAMETER")
                                sap_instance.sap_session.findById("wnd[0]/usr/ssubSC_MAIN_SUBSCREEN:SAPLCKCC01:2100/subSC_PROCESS:SAPLCKCC02:3200/cntlC_PROCESS/shellcont/shell").selectedRows = "5"
                                sap_instance.sap_session.findById("wnd[0]/usr/ssubSC_MAIN_SUBSCREEN:SAPLCKCC01:2100/subSC_PROCESS:SAPLCKCC02:3200/cntlC_PROCESS/shellcont/shell").clickCurrentCell()
                                
                                # ACCIONES SEXTO PEZ
                                sap_instance.sap_session.findById("wnd[0]/usr/chkP_TEST").selected = False
                                sap_instance.sap_session.findById("wnd[0]/usr/chkP_BATCH").selected = False
                                sap_instance.sap_session.findById("wnd[0]/tbar[0]/btn[11]").press()
                                sap_instance.sap_session.findById("wnd[0]/tbar[0]/btn[3]").press()

                                # VALIDAR SEXTO PEZ
                                sap_instance.sap_session.findById("wnd[0]/usr/ssubSC_MAIN_SUBSCREEN:SAPLCKCC01:2100/subSC_PROCESS:SAPLCKCC02:3200/cntlC_PROCESS/shellcont/shell").setCurrentCell(5, "EXECUTE")
                                sap_instance.sap_session.findById("wnd[0]/usr/ssubSC_MAIN_SUBSCREEN:SAPLCKCC01:2100/subSC_PROCESS:SAPLCKCC02:3200/cntlC_PROCESS/shellcont/shell").currentCellRow = 5
                                sap_instance.sap_session.findById("wnd[0]/usr/ssubSC_MAIN_SUBSCREEN:SAPLCKCC01:2100/subSC_PROCESS:SAPLCKCC02:3200/cntlC_PROCESS/shellcont/shell").selectedRows = "5"
                                sap_instance.sap_session.findById("wnd[0]/usr/ssubSC_MAIN_SUBSCREEN:SAPLCKCC01:2100/subSC_PROCESS:SAPLCKCC02:3200/cntlC_PROCESS/shellcont/shell").clickCurrentCell()
                                sap_instance.sap_session.findById("wnd[0]/tbar[0]/btn[3]").press()
                                sap_instance.sap_session.findById("wnd[0]/usr/btnB_ENTER").press()

                                # VALIDAR QUE NO HUBO ERROR PARA PODER EJECUTAR EL SIGUIENTE PEZ
                                sap_instance.sap_session.findById("wnd[0]/usr/ssubSC_MAIN_SUBSCREEN:SAPLCKCC01:2100/subSC_PROCESS:SAPLCKCC02:3200/cntlC_PROCESS/shellcont/shell").setCurrentCell(5, "DESCRIPTION")
                                sap_instance.sap_session.findById("wnd[0]/usr/ssubSC_MAIN_SUBSCREEN:SAPLCKCC01:2100/subSC_PROCESS:SAPLCKCC02:3200/cntlC_PROCESS/shellcont/shell").selectedRows = "5"
                                pyautogui.hotkey('ctrl', 'c')
                                status_pez6 = pyperclip.paste()
                                status_no_error = r"(@5B\\QSin errores@)"
                                match_no_error = re.search(status_no_error, status_pez6)
                                if match_no_error: # SI ENTRA AQUI ES PORQUE NO HAY ERROR EN LA SEXTA EJECUCION

                                    messagebox.showinfo("¡SUCCESFULY!", "Todos los procesos se ejecutaron correctamente, se enviara un mail de confirmacion")
                                    
                                    # * CAMBIAR ESTATUS DEL EXCEL DE LAS REFERENCIAS BUENAS * #
                                    base_dir = os.path.expanduser('~')
                                    sub_dirs = ['Prebel S.A BIC', 'Planeación Financiera - Documentos', 'COSTOS', 'Repositorio cálculo de costos CK40N']
                                    file_name = 'Ref_2024.xlsx'
                                    ruta_excel = os.path.join(base_dir, *sub_dirs, file_name)
                                    # Actualizar el estatus de las referencias buenas
                                    libro = load_workbook(ruta_excel)
                                    hoja = libro.active 

                                    # Iterar sobre las filas para actualizar el estatus
                                    for row in hoja.iter_rows(min_row=2, max_row=hoja.max_row):
                                        ticket_cell = row[1]  # Columna 'TICKET'
                                        status_cell = row[3]  # Columna 'ESTATUS'

                                        if ticket_cell.value == self.ticket:
                                            status_cell.value = 'OK'
                                    libro.save(ruta_excel)

                                    # * ENVIAR MAIL * #
                                    print("**** Mensaje enviado con éxito ****")
                                    CK40N.send_good_mail(self)
                                    return 'OK'
                                else:
                                    messagebox.showerror("ERROR", "HUBO ERROR EN LA EJECUCION DE LA LIBERAC")
                            else:
                                messagebox.showerror("ERROR", "HUBO ERROR EN LA EJECUCION DE LA MARCA")
                        else:
                            messagebox.showerror("ERROR", "HUBO ERROR EN LA EJECUCION DEL ANALISIS")
                            CK40N.transaccion(sap_instance, self)
                    else:
                        sap_instance.sap_session.findById("wnd[0]/usr/ssubSC_MAIN_SUBSCREEN:SAPLCKCC01:2100/subSC_PROCESS:SAPLCKCC02:3200/cntlC_PROCESS/shellcont/shell").setCurrentCell(2,"DISPLAY_LOG")
                        sap_instance.sap_session.findById("wnd[0]/usr/ssubSC_MAIN_SUBSCREEN:SAPLCKCC01:2100/subSC_PROCESS:SAPLCKCC02:3200/cntlC_PROCESS/shellcont/shell").selectedRows = "2"
                        sap_instance.sap_session.findById("wnd[0]/usr/ssubSC_MAIN_SUBSCREEN:SAPLCKCC01:2100/subSC_PROCESS:SAPLCKCC02:3200/cntlC_PROCESS/shellcont/shell").clickCurrentCell()

                        # Capturar la pantalla completa
                        messagebox.showwarning("¡RAPIDO!", "Cierra esta ventana y entra al log si no se entró automaticamente, se tomará captura y se enviara un correo".upper())
                        time.sleep(7)
                        screenshot = pyautogui.screenshot()
                        screenshot_path = os.path.join(os.path.expanduser('~'), 'Documents', 'imagen_error.png')
                        screenshot.save(screenshot_path)
                        # ENVIAR MAIL
                        time.sleep(5)
                        CK40N.send_bad_mail(self, screenshot_path)
                else:
                    messagebox.showerror("ERROR", "HUBO ERROR EN LA EJECUCION DE LA EXPLOSION ESTRUC")
            else:
                messagebox.showerror("ERROR", "HUBO ERROR EN LA EJECUCION DE LA SELECCION")
        except:  # noqa: E722
            return "BAD"
    def send_bad_mail(self, screenshot_path):
        """
        Envia un email indicando el calculo de coste se hizo de forma incorrecta.
        """
        # Conectar con la aplicación Outlook
        outlook = win32com.client.Dispatch("Outlook.Application")
        namespace = outlook.GetNamespace("MAPI")
        inbox = namespace.GetDefaultFolder(6)  # 6 es el índice para la bandeja de entrada

        # Número de ticket a buscar
        ticket_number = '#' + self.ticket
        messages = inbox.Items
        messages.Sort("[ReceivedTime]", True)

        for message in messages:
            if re.search(ticket_number, message.Subject, re.IGNORECASE):
                # Encontramos el correo más reciente con el número de ticket
                print(f'Correo encontrado: {message.Subject}')

                # Crear el mensaje de respuesta
                reply = message.ReplyAll()
                reply.HTMLBody = '<p>El calculo presenta el siguiente error:</p>' + reply.HTMLBody

                # Adjuntar la imagen
                reply.Attachments.Add(screenshot_path)

                # Enviar la respuesta
                reply.Send()
                messagebox.showinfo("EXITOSO", "El mail se envio con exito")
                break 
        else:
            messagebox.showerror("ERROR", "No se encontraron correos que coincidan con el ticket")

    import win32com.client
    import re
    from tkinter import messagebox

    def send_good_mail(self):
        """
        Envía un email indicando que todas las ejecuciones del cálculo de coste se realizaron correctamente,
        adaptado para el nuevo modelo de Outlook.
        """
        try:
            # Conectar con la aplicación Outlook
            outlook = win32com.client.Dispatch("Outlook.Application")
            namespace = outlook.GetNamespace("MAPI")

            # Seleccionar la bandeja de entrada
            inbox = namespace.GetDefaultFolder(6)  # 6 es el índice para la bandeja de entrada en Outlook tradicional
            messages = inbox.Items
            messages.Sort("[ReceivedTime]", True)  # Ordenar por fecha de recepción en orden descendente

            # Número de ticket a buscar
            ticket_number = f'{self.ticket}'
            print(ticket_number)

            # Buscar correos que coincidan con el número de ticket
            found_message = None
            for message in messages:
                try:
                    # Evitar errores con mensajes corruptos o inaccesibles
                    if re.search(ticket_number, message.Subject, re.IGNORECASE):
                        found_message = message
                        break
                except Exception as e:
                    print(f"Error al procesar mensaje: {e}")
                    continue

            if found_message:
                # Crear el mensaje de respuesta
                reply = found_message.ReplyAll()
                reply.HTMLBody = '<p>Hola buen día,</p>' + \
                                 '<p>el cálculo del costo se ha realizado de manera correcta, continuar con el proceso.</p>' + \
                                 '<p>Cordialmente,</p>' + \
                                 reply.HTMLBody
                # Enviar la respuesta
                reply.Send()
                messagebox.showinfo("EXITO!!", "El mail se envió correctamente")
            else:
                messagebox.showerror("ERROR!!", "No se encontraron correos que coincidan con el ticket")

        except Exception as e:
            # Manejo de excepciones genéricas
            print(f"Error general: {e}")
            messagebox.showerror("ERROR!!", f"Ocurrió un error al enviar el correo: {e}")

def main(self, ticket, referencias, centros):
    CK40N.__init__(self, ticket, referencias, centros)
    CK40N_instance = CK40N(ticket, referencias, centros)
    return CK40N_instance.log_sap()
