import pandas as pd
import numpy as np
import os
import sys
from time import sleep
from datetime import datetime, timedelta
import pendulum

# Conditional import of Windows-specific COM libraries for SAP GUI Scripting
try:
    import win32com.client
    from win32com.client import Dispatch
    import pythoncom
except ImportError:
    win32com = None
    pythoncom = None

from sap_automation_core import sap_gui as sap, util, LOGGER as CustomLOGGER, calendario
log = CustomLOGGER("FACTORY HOURS CONTROL")
from Util import UtilidadesHoraFabrica
from Paths import PATH

class DADOS:
    def __init__(self, log):
        self.log = log
        
        # Configuration parameters driven by environment variables with generic fallbacks
        self.sap_trans_production_hours = os.getenv("SAP_TRANS_PRODUCTION_HOURS", "ZPP_PRODUCTION_HOURS")
        self.sap_trans_cohv = os.getenv("SAP_TRANS_COHV", "cohv")
        self.sap_trans_cost_report = os.getenv("SAP_TRANS_COST_REPORT", "ZFI_COST_REPORT")
        self.sap_trans_planned_orders = os.getenv("SAP_TRANS_PLANNED_ORDERS", "ZPP_PLANNED_ORDERS")
        
        self.variant_sap_horas = os.getenv("SAP_VARIANT_HOURS", "GENERIC_LAYOUT_HOURS")
        self.variant_sap_cohv = os.getenv("SAP_VARIANT_COHV", "GENERIC_LAYOUT_COHV")
        self.variant_sap_plaf = os.getenv("SAP_VARIANT_PLAF", "GENERIC_LAYOUT_PLAF")
        
        self.sap_user_id = os.getenv("SAP_USER_ID", "DEMO_USER_ID")

        self.colunas = ['OP', 'Tp.', 'CenTrab', 'Standard', 'Atvd.a ser conf.',
                        'Standard.2', 'Atvd.a ser conf..2', 'RCtrP',
                        'Dt.lçto.', 'Últ.data início', 'Qtd.total de ordens', "InícExecução"]
        
        self.tipos = {'OP' : str,
                      'RCtrP' : str,
                      'Planejador MRP' : str,
                      'CenTrab' : str}

        self.utilidade = UtilidadesHoraFabrica()
        self.path = PATH()

        self.min_date, self.max_date = self.utilidade.range_datas(meses_atras = 7, meses_frente = 1)
        self.min_date_str = (self.min_date).strftime("%d.%m.%Y")
        self.max_date_str = (self.max_date).strftime("%d.%m.%Y")

        calendar = calendario.Calendario()
        df_calendar = calendar.dias_uteis
        
        df_ultimos_5_dias = df_calendar[
            (df_calendar["Data"] < datetime.today().date()) &
            (df_calendar["Data"] > (datetime.today() - timedelta(days=60)).date())
        ]

        data_max_5dias = df_ultimos_5_dias["Data"].max()
        data_min_5dias = df_ultimos_5_dias["Data"].min()

        self.ontem_maior = data_max_5dias.strftime("%d.%m.%Y") if not pd.isna(data_max_5dias) else datetime.today().strftime("%d.%m.%Y")
        self.ontem_menor = data_min_5dias.strftime("%d.%m.%Y") if not pd.isna(data_min_5dias) else (datetime.today() - timedelta(days=5)).strftime("%d.%m.%Y")
        
        self.ano_fiscal = pendulum.today().year if pendulum.today().quarter < 4 else pendulum.today().year + 1

    def conecta_sap(self, session_number = 0):
        """
        Establishes connection with active SAP GUI session.
        Bypasses to simulated Mock Session when in DRY-RUN mode or on non-Windows platforms.
        """
        if os.getenv("SAP_DRY_RUN", "False").lower() in ("true", "1", "t") or not sys.platform.startswith("win"):
            self.log.info(f"[DRY-RUN] Simulating SAP connection on window/session {session_number}")
            from sap_automation_core.sap_gui import MockSapSession
            return MockSapSession()

        pythoncom.CoInitialize()
        sap_g = win32com.client.GetObject("SAPGUI").GetScriptingEngine
        session = sap_g.FindById(f'ses[{session_number}]')
        return session

    def abre_sap(self):
        """
        Logs into SAP GUI and opens multiple working sessions.
        """
        if os.getenv("SAP_DRY_RUN", "False").lower() in ("true", "1", "t") or not sys.platform.startswith("win"):
            self.log.info("[DRY-RUN] Simulating login and session opening in SAP GUI...")
            util.fecha_excel()
            return

        inst_sap = sap.SapGui(logger=self.log.logger)
        util.fecha_excel()
        inst_sap.login()
        inst_sap.abre_sessoes(5)


class ApontamentoHoras(DADOS):
    def __init__(self):
        super().__init__(log)

    def extrator_apontamentos(self):
        session = self.conecta_sap(4)
        session.findById("wnd[0]").maximize()
        session.findById("wnd[0]/tbar[0]/okcd").text = f"/n{self.sap_trans_production_hours}"
        session.findById("wnd[0]").sendVKey(0)
        session.findById("wnd[0]/usr/ctxtSP$00009-LOW").text = self.min_date_str
        session.findById("wnd[0]/usr/ctxtSP$00009-HIGH").text = self.max_date_str
        session.findById("wnd[0]/usr/ctxtSP$00003-LOW").text = os.getenv("SAP_PLANT", "0001")
        session.findById("wnd[0]/usr/ctxt%LAYOUT").text = self.variant_sap_horas
        session.findById("wnd[0]/usr/ctxt%LAYOUT").caretPosition = 10
        session.findById("wnd[0]").sendVKey(8)
        session.findById("wnd[0]/usr/cntlCONTAINER/shellcont/shell").pressToolbarContextButton("&MB_EXPORT")
        session.findById("wnd[0]/usr/cntlCONTAINER/shellcont/shell").selectContextMenuItem("&XXL")
        session.findById("wnd[0]").sendVKey(0)
        session.findById("wnd[1]/usr/ctxtDY_PATH").text = self.path.DIRETORIO_SAP
        session.findById("wnd[1]/usr/ctxtDY_FILENAME").text = "ApontamentoHoras.xlsx"
        session.findById("wnd[1]/usr/ctxtDY_FILENAME").caretPosition = 10
        session.findById("wnd[1]/tbar[0]/btn[11]").press()
        util.fecha_excel()      

    def le_base(self):
        self.df_novo = pd.read_excel(os.path.join(self.path.DIRETORIO_SAP, "ApontamentoHoras.xlsx"),
                                usecols=self.colunas,
                                dtype = self.tipos)
        self.df_novo.dropna(subset=["OP", "RCtrP"], inplace=True)

    def trata_base(self):
        self.df_novo["OP"] = self.df_novo["OP"].astype(str)
        self.df_novo["Tp."] = self.df_novo["Tp."].astype("category")
        self.df_novo["CenTrab"] = self.df_novo["CenTrab"].astype("category")
        self.df_novo["Standard"] = self.df_novo["Standard"].astype(np.float64)
        self.df_novo["Atvd.a ser conf."] = self.df_novo["Atvd.a ser conf."].astype(np.float64)
        self.df_novo["Standard.2"] = self.df_novo["Standard.2"].astype(np.float64)
        self.df_novo["Atvd.a ser conf..2"] = self.df_novo["Atvd.a ser conf..2"].astype(np.float64)
        self.df_novo["RCtrP"] = self.df_novo["RCtrP"].astype("category")

        self.df_novo["InícExecução"] = pd.to_datetime(
            self.df_novo["Dt.lçto."].astype(str) + " " + self.df_novo["InícExecução"].astype(str), 
            format="%Y-%m-%d %H:%M:%S",
            errors="coerce"
        )

        self.df_novo["Dt.lçto."] = pd.to_datetime(self.df_novo["Dt.lçto."])
        self.df_novo["Últ.data início"] = pd.to_datetime(self.df_novo["Últ.data início"])
        self.df_novo["Qtd.total de ordens"] = self.df_novo["Qtd.total de ordens"].astype(np.float64)

    def salvar_dados(self):
        self.utilidade.gera_arquivos(df = self.df_novo,
                                    date_col = 'Últ.data início',
                                    path_saida = self.path.DIRETORIO_HISTORICO_APONTAMENTOS,
                                    agrupamento = "%Y_%m",
                                    type_file = ".parquet")

    def executor(self):
        print("[Factory Hours Management - SAP Extraction - ApontamentoHoras] - SAP data extraction")
        self.extrator_apontamentos()
        print("[Factory Hours Management - SAP Extraction - ApontamentoHoras] - Extraction completed")
        
        # Avoid long delay during dry-run testing
        sleep_time = 1 if os.getenv("SAP_DRY_RUN", "False").lower() in ("true", "1", "t") else 30
        sleep(sleep_time)
        
        self.le_base()
        self.trata_base()
        print("[Factory Hours Management - SAP Extraction - ApontamentoHoras] - Saving data")
        self.salvar_dados()
        print("[Factory Hours Management - SAP Extraction - ApontamentoHoras] - Data saved.")


class COHV(DADOS):
    def __init__(self):
        super().__init__(log)

    def extrator_cohv(self):
        session = self.conecta_sap(1)
        session.findById("wnd[0]").maximize()
        session.findById("wnd[0]/tbar[0]/okcd").text = f"/n{self.sap_trans_cohv}"
        session.findById("wnd[0]").sendVKey(0)
        session.findById("wnd[0]/mbar/menu[2]/menu[0]/menu[0]").select()
        session.findById("wnd[1]/usr/txtV-LOW").text = self.variant_sap_cohv
        session.findById("wnd[1]/usr/txtENAME-LOW").text = ""
        session.findById("wnd[1]/usr/txtENAME-LOW").setFocus()
        session.findById("wnd[1]/usr/txtENAME-LOW").caretPosition = 0
        session.findById("wnd[1]").sendVKey(8)
        session.findById("wnd[0]/usr/tabsTABSTRIP_SELBLOCK/tabpSEL_00/ssub%_SUBSCREEN_SELBLOCK:PPIO_ENTRY:1200/ctxtS_TERST-LOW").text = self.min_date_str
        session.findById("wnd[0]/usr/tabsTABSTRIP_SELBLOCK/tabpSEL_00/ssub%_SUBSCREEN_SELBLOCK:PPIO_ENTRY:1200/ctxtS_TERST-HIGH").text = self.max_date_str
        session.findById("wnd[0]/usr/tabsTABSTRIP_SELBLOCK/tabpSEL_00/ssub%_SUBSCREEN_SELBLOCK:PPIO_ENTRY:1200/ctxtS_TERST-HIGH").setFocus()
        session.findById("wnd[0]/usr/tabsTABSTRIP_SELBLOCK/tabpSEL_00/ssub%_SUBSCREEN_SELBLOCK:PPIO_ENTRY:1200/ctxtS_TERST-HIGH").caretPosition = 8
        session.findById("wnd[0]").sendVKey(8)
        session.findById("wnd[0]/usr/cntlCUSTOM/shellcont/shell/shellcont/shell").pressToolbarButton("&NAVIGATION_PROFILE_TOOLBAR_EXPAND")
        session.findById("wnd[0]/usr/cntlCUSTOM/shellcont/shell/shellcont/shell").pressToolbarContextButton("&MB_EXPORT")
        session.findById("wnd[0]/usr/cntlCUSTOM/shellcont/shell/shellcont/shell").selectContextMenuItem("&XXL")
        session.findById("wnd[0]").sendVKey(0)
        session.findById("wnd[1]/usr/ctxtDY_PATH").text = self.path.DIRETORIO_SAP
        session.findById("wnd[1]/usr/ctxtDY_FILENAME").text = "COHV.xlsx"
        session.findById("wnd[1]/usr/ctxtDY_FILENAME").caretPosition = 9
        session.findById("wnd[1]").sendVKey(11)
        util.fecha_excel()

    def leitura_base(self):
        self.df_novo = pd.read_excel(os.path.join(self.path.DIRETORIO_SAP, "COHV.xlsx"),
                                     dtype=str)

    def trata_base(self):
        self.df_novo["Ordem"] = self.df_novo["Ordem"].astype(str)
        self.df_novo["Tipo de ordem"] = self.df_novo["Tipo de ordem"].astype("category")
        self.df_novo["Material roteiro"] = self.df_novo["Material roteiro"].astype(str)
        self.df_novo["Respon.ctrl.produção"] = self.df_novo["Respon.ctrl.produção"].astype("category")
        self.df_novo["Texto breve material"] = self.df_novo["Texto breve material"].astype(str)
        self.df_novo["Status do sistema"] = self.df_novo["Status do sistema"].astype(str)
        self.df_novo["Quantidade da ordem (GMEIN)"] = self.df_novo["Quantidade da ordem (GMEIN)"].astype(np.float64)
        self.df_novo["Qtd.fornecida (GMEIN)"] = self.df_novo["Qtd.fornecida (GMEIN)"].astype(np.float64)
        self.df_novo["Data início (prog.)"] = pd.to_datetime(self.df_novo["Data início (prog.)"])

    def salvar_dados(self):
        self.utilidade.gera_arquivos(df = self.df_novo,
                                    date_col = 'Data início (prog.)',
                                    path_saida = self.path.DIRETORIO_HISTORICO_COHV,
                                    agrupamento = "%Y_%m",
                                    type_file = ".parquet")

    def executor(self):
        print("[Factory Hours Management - SAP Extraction - COHV] - SAP data extraction")
        self.extrator_cohv()
        print("[Factory Hours Management - SAP Extraction - COHV] - Extraction completed")
        
        sleep_time = 1 if os.getenv("SAP_DRY_RUN", "False").lower() in ("true", "1", "t") else 30
        sleep(sleep_time)
        
        self.leitura_base()
        self.trata_base()
        print("[Factory Hours Management - SAP Extraction - COHV] - Saving data")
        self.salvar_dados()
        print("[Factory Hours Management - SAP Extraction - COHV] - Data saved.")


class CustoHoras(DADOS):
    def __init__(self):
        super().__init__(log)

    def extrator_custos(self):
        session = self.conecta_sap(2)
        session.findById("wnd[0]").maximize()
        session.findById("wnd[0]/tbar[0]/okcd").text = f"/n{self.sap_trans_cost_report}"
        session.findById("wnd[0]").sendVKey(0)
        session.findById("wnd[0]/tbar[1]/btn[17]").press()
        session.findById("wnd[1]/usr/txtV-LOW").text = ""
        session.findById("wnd[1]/usr/txtENAME-LOW").text = self.sap_user_id
        session.findById("wnd[1]/usr/txtENAME-LOW").setFocus()
        session.findById("wnd[1]/usr/txtENAME-LOW").caretPosition = 8
        session.findById("wnd[1]").sendVKey(8)

        session.findById("wnd[1]/usr/cntlALV_CONTAINER_1/shellcont/shell").setCurrentCell(-1, "EDAT")
        session.findById("wnd[1]/usr/cntlALV_CONTAINER_1/shellcont/shell").selectColumn("EDAT")
        session.findById("wnd[1]/usr/cntlALV_CONTAINER_1/shellcont/shell").pressToolbarButton("&SORT_ASC")
        session.findById("wnd[1]/usr/cntlALV_CONTAINER_1/shellcont/shell").selectedRows = "0"
        session.findById("wnd[1]/usr/cntlALV_CONTAINER_1/shellcont/shell").doubleClickCurrentCell()

        session.findById("wnd[0]/usr/txtS_GJAHR-LOW").text = str(self.ano_fiscal)
        session.findById("wnd[0]/usr/txtS_GJAHR-LOW").setFocus()
        session.findById("wnd[0]/usr/txtS_GJAHR-LOW").caretPosition = 4
        session.findById("wnd[0]").sendVKey(0)
        session.findById("wnd[0]").sendVKey(8)
        session.findById("wnd[0]/mbar/menu[0]/menu[1]/menu[1]").select()
        session.findById("wnd[0]").sendVKey(0)
        session.findById("wnd[1]/usr/ctxtDY_PATH").text = self.path.DIRETORIO_SAP
        session.findById("wnd[1]/usr/ctxtDY_FILENAME").text = "CustoHoras.xlsx"
        session.findById("wnd[1]/usr/ctxtDY_FILENAME").caretPosition = 9
        session.findById("wnd[1]").sendVKey(11)
        util.fecha_excel()
        
    def executor(self):
        print("[Factory Hours Management - SAP Extraction - CustoHoras] - SAP data extraction")
        self.extrator_custos()


class ApontamentoHorasDiario(DADOS):
    def __init__(self):
        super().__init__(log)

    def extrator_apontamentos(self):
        session = self.conecta_sap(3)
        session.findById("wnd[0]").maximize()
        session.findById("wnd[0]/tbar[0]/okcd").text = f"/n{self.sap_trans_production_hours}"
        session.findById("wnd[0]").sendVKey(0)
        session.findById("wnd[0]/usr/ctxtSP$00006-LOW").text = self.ontem_menor
        session.findById("wnd[0]/usr/ctxtSP$00006-HIGH").text = self.ontem_maior
        session.findById("wnd[0]/usr/ctxtSP$00003-LOW").text = os.getenv("SAP_PLANT", "0001")
        session.findById("wnd[0]/usr/ctxt%LAYOUT").text = self.variant_sap_horas
        session.findById("wnd[0]/usr/ctxt%LAYOUT").caretPosition = 10
        session.findById("wnd[0]").sendVKey(8)
        session.findById("wnd[0]/usr/cntlCONTAINER/shellcont/shell").pressToolbarContextButton("&MB_EXPORT")
        session.findById("wnd[0]/usr/cntlCONTAINER/shellcont/shell").selectContextMenuItem("&XXL")
        session.findById("wnd[0]").sendVKey(0)
        session.findById("wnd[1]/usr/ctxtDY_PATH").text = self.path.DIRETORIO_SAP
        session.findById("wnd[1]/usr/ctxtDY_FILENAME").text = "ApontamentoHorasDiario.xlsx"
        session.findById("wnd[1]/usr/ctxtDY_FILENAME").caretPosition = 10
        session.findById("wnd[1]/tbar[0]/btn[11]").press()
        util.fecha_excel()    

    def le_base(self):
        self.df_novo = pd.read_excel(os.path.join(self.path.DIRETORIO_SAP, "ApontamentoHorasDiario.xlsx"),
                                usecols=self.colunas,
                                dtype = self.tipos)
        self.df_novo.dropna(subset=["OP", "RCtrP"], inplace=True)

    def trata_base(self):
        self.df_novo["OP"] = self.df_novo["OP"].astype(str)
        self.df_novo["Tp."] = self.df_novo["Tp."].astype("category")
        self.df_novo["CenTrab"] = self.df_novo["CenTrab"].astype("category")
        self.df_novo["Standard"] = self.df_novo["Standard"].astype(np.float64)
        self.df_novo["Atvd.a ser conf."] = self.df_novo["Atvd.a ser conf."].astype(np.float64)
        self.df_novo["Standard.2"] = self.df_novo["Standard.2"].astype(np.float64)
        self.df_novo["Atvd.a ser conf..2"] = self.df_novo["Atvd.a ser conf..2"].astype(np.float64)
        self.df_novo["RCtrP"] = self.df_novo["RCtrP"].astype("category")

        self.df_novo["InícExecução"] = pd.to_datetime(
            self.df_novo["Dt.lçto."].astype(str) + " " + self.df_novo["InícExecução"].astype(str), 
            format="%Y-%m-%d %H:%M:%S",
            errors="coerce"
        )

        self.df_novo["Dt.lçto."] = pd.to_datetime(self.df_novo["Dt.lçto."])
        self.df_novo["Últ.data início"] = pd.to_datetime(self.df_novo["Últ.data início"])
        self.df_novo["Qtd.total de ordens"] = self.df_novo["Qtd.total de ordens"].astype(np.float64)

    def salvar_dados(self):
        self.utilidade.gera_arquivos(df = self.df_novo,
                                    date_col = 'Dt.lçto.',
                                    path_saida = self.path.DIRETORIO_EXECUCAO_DIARIA,
                                    agrupamento = "%Y_%m_%d",
                                    type_file = ".parquet")

    def executor(self):
        print("[Factory Hours Management - SAP Extraction - ApontamentoHorasDiario] - SAP data extraction")
        self.extrator_apontamentos()
        print("[Factory Hours Management - SAP Extraction - ApontamentoHorasDiario] - Extraction completed")
        
        sleep_time = 1 if os.getenv("SAP_DRY_RUN", "False").lower() in ("true", "1", "t") else 30
        sleep(sleep_time)
        
        self.le_base()
        self.trata_base()
        print("[Factory Hours Management - SAP Extraction - ApontamentoHorasDiario] - Saving data")
        self.salvar_dados()
        print("[Factory Hours Management - SAP Extraction - ApontamentoHorasDiario] - Data saved.")


class PLAF(DADOS):

    @staticmethod
    def conecta_sap(session_number = 1):
        if os.getenv("SAP_DRY_RUN", "False").lower() in ("true", "1", "t") or not sys.platform.startswith("win"):
            print(f"[DRY-RUN] Simulating SAP connection on window/session {session_number}")
            from sap_automation_core.sap_gui import MockSapSession
            return MockSapSession()

        pythoncom.CoInitialize()
        sap_g = win32com.client.GetObject("SAPGUI").GetScriptingEngine
        session = sap_g.FindById(f'ses[{session_number}]')
        return session

    def __init__(self):
        super().__init__(log)
        self._hoje = datetime.today()
        self._hoje_format = self._hoje.strftime("%d_%m_%Y")

        self.path_base = os.path.join(PATH.DIRETORIO_ORIGIN, "planned_orders")
        
        self.path_hist_exc = os.path.join(self.path_base, "history_plaf_excel")
        self.path_hist_parquet = os.path.join(self.path_base, "history_plaf_parquet")

        self.arq_base = os.path.join(self.path_base, "PLAF.xlsx")
        self.arq_base_parquet = os.path.join(self.path_base, "PLAF.parquet")

        self.hist_exc = os.path.join(self.path_hist_exc, f"{self._hoje_format}.xlsx")
        self.hist_parquet = os.path.join(self.path_hist_parquet, f"{self._hoje_format}.parquet")

    def oplas_PLAF(self):
        session = self.conecta_sap(0)
        session.findById("wnd[0]").maximize()
        session.findById("wnd[0]/tbar[0]/okcd").text = f"/n{self.sap_trans_planned_orders}"
        session.findById("wnd[0]").sendVKey(0)
        session.findById("wnd[0]/usr/txtP_TABLE").text = "plaf"
        session.findById("wnd[0]/usr/txtP_TABLE").caretPosition = 4
        session.findById("wnd[0]").sendVKey(8)
        session.findById("wnd[0]/mbar/menu[2]/menu[0]/menu[0]").select()
        session.findById("wnd[1]/usr/ctxtGS_SE16N_LT-NAME").text = self.variant_sap_plaf
        session.findById("wnd[1]/usr/txtGS_SE16N_LT-UNAME").text = self.sap_user_id
        session.findById("wnd[1]/usr/ctxtGS_SE16N_LT-NAME").caretPosition = 9
        session.findById("wnd[1]/tbar[0]/btn[0]").press()
        session.findById("wnd[0]").sendVKey(8)
        session.findById("wnd[0]/usr/cntlRESULT_LIST/shellcont/shell").pressToolbarContextButton("&MB_EXPORT")
        session.findById("wnd[0]/usr/cntlRESULT_LIST/shellcont/shell").selectContextMenuItem("&XXL")
        session.findById("wnd[0]").sendVKey(0)
        session.findById("wnd[1]/usr/ctxtDY_PATH").text = self.path_base
        session.findById("wnd[1]/usr/ctxtDY_FILENAME").text = "PLAF_total.xlsx"
        session.findById("wnd[1]/usr/ctxtDY_FILENAME").caretPosition = len("PLAF_total.xlsx")
        session.findById("wnd[1]").sendVKey(11)
        util.fecha_excel()
        
    def tratamento_inicial(self):
        self.df_plaf = pd.read_excel(os.path.join(self.path_base, "PLAF_total.xlsx"),
                                     dtype={"Respon.ctrl.produção" : str},
                                     usecols=["Material", "Centro planej.", "Tipo proposta pedido", "Tipo de suprimento", "Qtd.ordem planejada",
                                              "Data-base do início", "Data-base do fim", "Data abertura plan.", "Planejador MRP", "Código conversão",
                                              "Nº reserva", "Depósito", "Consumo", "Estoque especial", "Elemento PEP",
                                              "Utiliz.lista técnica", "Respon.ctrl.produção", "Erro de programação", "Consumo", "UM básica", "Ordem planejada"])
        self.df_plaf.rename(columns = {"Utiliz.lista técnica": "Util.LisTéc.",
                                       "UM básica": "Unid.medida básica"}, inplace=True)

    def ajusta_tipos(self):
        self.df_plaf['Material'] = self.df_plaf['Material'].astype(str)
        self.df_plaf['Centro planej.'] = self.df_plaf['Centro planej.'].astype(str)
        self.df_plaf['Tipo proposta pedido'] = self.df_plaf['Tipo proposta pedido'].astype("category")
        self.df_plaf['Tipo de suprimento'] = self.df_plaf['Tipo de suprimento'].astype("category")
        self.df_plaf['Qtd.ordem planejada'] = self.df_plaf['Qtd.ordem planejada'].astype(int)
        self.df_plaf['Data-base do início'] = pd.to_datetime(self.df_plaf['Data-base do início'])
        self.df_plaf['Data-base do fim'] = pd.to_datetime(self.df_plaf['Data-base do fim'])
        self.df_plaf['Data abertura plan.'] = pd.to_datetime(self.df_plaf['Data abertura plan.'])
        self.df_plaf['Planejador MRP'] = self.df_plaf['Planejador MRP'].astype("category")
        self.df_plaf['Código conversão'] = self.df_plaf['Código conversão'].astype("category")
        self.df_plaf['Nº reserva'] = self.df_plaf['Nº reserva'].astype("category")
        self.df_plaf['Depósito'] = self.df_plaf['Depósito'].astype("category")
        self.df_plaf['Consumo'] = self.df_plaf['Consumo'].astype("category")
        self.df_plaf['Estoque especial'] = self.df_plaf['Estoque especial'].astype("category")
        self.df_plaf['Elemento PEP'] = self.df_plaf['Elemento PEP'].astype(str)
        self.df_plaf['Util.LisTéc.'] = self.df_plaf['Util.LisTéc.'].astype("category")
        self.df_plaf['Respon.ctrl.produção'] = self.df_plaf['Respon.ctrl.produção'].astype("category")
        self.df_plaf['Erro de programação'] = self.df_plaf['Erro de programação'].astype("category")
        self.df_plaf['Consumo'] = self.df_plaf['Consumo'].astype("category")
        self.df_plaf['Unid.medida básica'] = self.df_plaf['Unid.medida básica'].astype("category")
        self.df_plaf['Ordem planejada'] = self.df_plaf['Ordem planejada'].astype(str)

    def salva_dados(self):
        # Create history output folders if they do not exist
        os.makedirs(self.path_hist_exc, exist_ok=True)
        os.makedirs(self.path_hist_parquet, exist_ok=True)
        self.df_plaf.to_excel(self.hist_exc, index=False)
        self.df_plaf.to_parquet(self.hist_parquet, engine = 'fastparquet')
        
    def executor(self):
        print("[Factory Hours Management - SAP Extraction - PLAF] - PLAF extraction started")
        self.oplas_PLAF()
        print("[Factory Hours Management - SAP Extraction - PLAF] - Processing started")
        self.tratamento_inicial()
        print("[Factory Hours Management - SAP Extraction - PLAF] - Adjusting data types")
        self.ajusta_tipos()
        print("[Factory Hours Management - SAP Extraction - PLAF] - Saving data")
        self.salva_dados()
        print("[Factory Hours Management - SAP Extraction - PLAF] - Process completed") 


if __name__ == "__main__":
    self = DADOS(log)
