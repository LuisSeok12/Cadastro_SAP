import win32com.client
import subprocess
import time
import sys
import os
import ttkbootstrap as tb
from ttkbootstrap.constants import *
from datetime import datetime

# Caminho do arquivo onde o usuário e senha serão salvos
CRED_FILE = "credenciais.txt"

class SapGui():
    def __init__(self, bname, bcode):
        self.bname = bname
        self.bcode = bcode
        self.path = r"C:\Program Files (x86)\SAP\FrontEnd\SAPgui\saplogon.exe"
        subprocess.Popen(self.path)
        time.sleep(5)

        self.SapGuiAuto = win32com.client.GetObject("SAPGUI")
        if not type(self.SapGuiAuto) == win32com.client.CDispatch:
            return

        application = self.SapGuiAuto.GetScriptingEngine
        self.connection = application.OpenConnection("R/3 - PRD - Produção", True)
        time.sleep(3)
        self.session = self.connection.Children(0)
        self.session.findById("wnd[0]").maximize()

    def sapLogin(self):
        try:
            self.session.findById("wnd[0]/usr/txtRSYST-MANDT").text = "100"
            self.session.findById("wnd[0]/usr/txtRSYST-BNAME").text = self.bname
            self.session.findById("wnd[0]/usr/pwdRSYST-BCODE").text = self.bcode
            self.session.findById("wnd[0]/usr/txtRSYST-LANGU").text = "PT"
            self.session.findById("wnd[0]").sendVKEY(0)

            # Ações após login
            self.session.findById("wnd[0]").maximize()
            self.session.findById("wnd[0]/tbar[0]/okcd").text = "XD01"
            self.session.findById("wnd[0]").sendVKey(0)
            self.session.findById("wnd[1]/usr/ctxtRF02D-BUKRS").text = "LC01"
            self.session.findById("wnd[1]/usr/ctxtRF02D-VKORG").text = "OVLC"
            self.session.findById("wnd[1]/usr/ctxtRF02D-VTWEG").text = "CL"
            self.session.findById("wnd[1]/usr/ctxtRF02D-SPART").text = "CE"
            self.session.findById("wnd[1]/usr/ctxtRF02D-REF_KUNNR").text = "12938"
            self.session.findById("wnd[1]/usr/ctxtRF02D-REF_BUKRS").text = "LC01"
            self.session.findById("wnd[1]/usr/ctxtRF02D-REF_VKORG").text = "OVLC"
            self.session.findById("wnd[1]/usr/ctxtRF02D-REF_VTWEG").text = "CL"
            self.session.findById("wnd[1]/usr/ctxtRF02D-REF_SPART").text = "CE"
            self.session.findById("wnd[1]").sendVKey(0)
            self.session.findById("wnd[0]/usr/subSUBTAB:SAPLATAB:0100/tabsTABSTRIP100/tabpTAB01/ssubSUBSC:SAPLATAB:0201/subAREA1:SAPMF02D:7111/subADDRESS:SAPLSZA1:0300/subCOUNTRY_SCREEN:SAPLSZA1:0301/txtADDR1_DATA-NAME1").text = "Luis Eduardo"
            self.session.findById("wnd[0]/usr/subSUBTAB:SAPLATAB:0100/tabsTABSTRIP100/tabpTAB01/ssubSUBSC:SAPLATAB:0201/subAREA1:SAPMF02D:7111/subADDRESS:SAPLSZA1:0300/subCOUNTRY_SCREEN:SAPLSZA1:0301/txtADDR1_DATA-STREET").text = "Rua Domicio da Gama"
            self.session.findById("wnd[0]/usr/subSUBTAB:SAPLATAB:0100/tabsTABSTRIP100/tabpTAB01/ssubSUBSC:SAPLATAB:0201/subAREA1:SAPMF02D:7111/subADDRESS:SAPLSZA1:0300/subCOUNTRY_SCREEN:SAPLSZA1:0301/txtADDR1_DATA-HOUSE_NUM1").text = "58"
            self.session.findById("wnd[0]/usr/subSUBTAB:SAPLATAB:0100/tabsTABSTRIP100/tabpTAB01/ssubSUBSC:SAPLATAB:0201/subAREA1:SAPMF02D:7111/subADDRESS:SAPLSZA1:0300/subCOUNTRY_SCREEN:SAPLSZA1:0301/txtADDR1_DATA-CITY2").text = "Tijuca"
            self.session.findById("wnd[0]/usr/subSUBTAB:SAPLATAB:0100/tabsTABSTRIP100/tabpTAB01/ssubSUBSC:SAPLATAB:0201/subAREA1:SAPMF02D:7111/subADDRESS:SAPLSZA1:0300/subCOUNTRY_SCREEN:SAPLSZA1:0301/txtADDR1_DATA-POST_CODE1").text = "20260-150"
            self.session.findById("wnd[0]/usr/subSUBTAB:SAPLATAB:0100/tabsTABSTRIP100/tabpTAB01/ssubSUBSC:SAPLATAB:0201/subAREA1:SAPMF02D:7111/subADDRESS:SAPLSZA1:0300/subCOUNTRY_SCREEN:SAPLSZA1:0301/txtADDR1_DATA-CITY1").text = "Rio de Janeiro"
            self.session.findById("wnd[0]/usr/subSUBTAB:SAPLATAB:0100/tabsTABSTRIP100/tabpTAB01/ssubSUBSC:SAPLATAB:0201/subAREA1:SAPMF02D:7111/subADDRESS:SAPLSZA1:0300/subCOUNTRY_SCREEN:SAPLSZA1:0301/ctxtADDR1_DATA-REGION").text = "RJ"
            self.session.findById("wnd[0]/usr/subSUBTAB:SAPLATAB:0100/tabsTABSTRIP100/tabpTAB01/ssubSUBSC:SAPLATAB:0201/subAREA1:SAPMF02D:7111/subADDRESS:SAPLSZA1:0300/subCOUNTRY_SCREEN:SAPLSZA1:0301/ctxtADDR1_DATA-REGION").caretPosition = 2
            self.session.findById("wnd[0]/usr/subSUBTAB:SAPLATAB:0100/tabsTABSTRIP100/tabpTAB01/ssubSUBSC:SAPLATAB:0201/subAREA1:SAPMF02D:7111/subADDRESS:SAPLSZA1:0300/subCOUNTRY_SCREEN:SAPLSZA1:0301/btnG_ICON_SMTP").press()
            self.session.findById("wnd[1]/usr/tblSAPLSZA6T_CONTROL6/txtADSMTP-SMTP_ADDR[0,0]").text = "gestaoclientes@light.com.br"
            self.session.findById("wnd[1]/usr/tblSAPLSZA6T_CONTROL6/txtADSMTP-SMTP_ADDR[0,0]").caretPosition = 27
            self.session.findById("wnd[1]/tbar[0]/btn[13]").press()
            self.session.findById("wnd[1]/usr/tblSAPLSZA6T_CONTROL6/chkADSMTP-FLG_NOUSE[2,1]").selected = True
            self.session.findById("wnd[1]/usr/tblSAPLSZA6T_CONTROL6/chkADSMTP-FLG_NOUSE[2,0]").selected = True
            self.session.findById("wnd[1]/usr/tblSAPLSZA6T_CONTROL6/txtADSMTP-SMTP_ADDR[0,1]").text = "luisdinizmelo@gmail.com"
            self.session.findById("wnd[1]/usr/tblSAPLSZA6T_CONTROL6/txtADSMTP-REMARK[3,0]").text = "LC01"
            self.session.findById("wnd[1]/usr/tblSAPLSZA6T_CONTROL6/txtADSMTP-REMARK[3,1]").text = "LC01"
            self.session.findById("wnd[1]/tbar[0]/btn[0]").press()
            self.session.findById("wnd[0]/usr/subSUBTAB:SAPLATAB:0100/tabsTABSTRIP100/tabpTAB02").select()
            self.session.findById("wnd[0]/usr/subSUBTAB:SAPLATAB:0100/tabsTABSTRIP100/tabpTAB02/ssubSUBSC:SAPLATAB:0202/subAREA2:SAPMF02D:7122/txtKNA1-STCD1").text = "14870416751"
            self.session.findById("wnd[0]/usr/subSUBTAB:SAPLATAB:0100/tabsTABSTRIP100/tabpTAB02/ssubSUBSC:SAPLATAB:0202/subAREA2:SAPMF02D:7122/txtKNA1-STCD3").text = "0795485"

        except:
            print(sys.exc_info()[0])
        time.sleep(2)

# Interface gráfica moderna
def iniciar_interface():
    app = tb.Window(themename="darkly") # Outras opções: superhero, flatly, darkly, cyborg, morph, solar, etc.
    app.title("Login SAP")
    app.geometry("300x225")
    app.resizable(False, False)

    # Carrega usuário e senha salvos, se existirem
    saved_user = ""
    saved_pass = ""
    if os.path.exists(CRED_FILE):
        with open(CRED_FILE, "r") as file:
            lines = file.readlines()
            if len(lines) >= 2:
                saved_user = lines[0].strip()
                saved_pass = lines[1].strip()

    # Campo usuário
    tb.Label(app, text="Usuário:", anchor="w").pack(fill=X, padx=10, pady=(10, 0))
    entry_user = tb.Entry(app)
    entry_user.insert(0, saved_user)
    entry_user.pack(fill=X, padx=10, pady=5)

    # Campo senha
    tb.Label(app, text="Senha:", anchor="w").pack(fill=X, padx=10, pady=(10, 0))
    entry_pass = tb.Entry(app, show="*")
    entry_pass.insert(0, saved_pass)
    entry_pass.pack(fill=X, padx=10, pady=5)

    # Checkbox "Lembrar login"
    lembrar_var = tb.IntVar(value=1 if saved_user else 0)
    lembrar_check = tb.Checkbutton(app, text="Lembrar login", variable=lembrar_var, bootstyle="info")
    lembrar_check.pack(anchor="w", padx=10, pady=(5, 0))

    # Botão de login
    def login_sap():
        bname = entry_user.get()
        bcode = entry_pass.get()

        if lembrar_var.get():
            with open(CRED_FILE, "w") as file:
                file.write(bname + "\n" + bcode)
        else:
            if os.path.exists(CRED_FILE):
                os.remove(CRED_FILE)

        sap = SapGui(bname, bcode)
        sap.sapLogin()

    tb.Button(app, text="Login SAP", bootstyle=PRIMARY, command=login_sap).pack(pady=15)

    app.mainloop()

if __name__ == '__main__':
    iniciar_interface()