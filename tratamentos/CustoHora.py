import pandas as pd
import numpy as np
from Paths import PATH
from Util import UtilidadesHoraFabrica
from datetime import datetime
import os

util = UtilidadesHoraFabrica()

class CustoHora:

    def load_data(self):

        self.df = pd.read_excel(os.path.join(PATH.DIRETORIO_SAP, "CustoHoras.xlsx"),
                        dtype={"Filial" : str,
                                "Ano" : str,
                                "Período" : str,
                                "Centro de Custo" : str,
                                "Conta" : str,
                                "Ciclo" : str})
        self.df.dropna(subset=['Filial'], inplace = True)
        self.df['Período'] = self.df['Período'].str.strip()

        ## CC/Conta negativas, não utilizar no calculo
        self.df = self.df[~self.df["Conta"].isin(["900000001", "900000002", "900000003"])]
        self.df = self.df[~self.df["Centro de Custo"].isin(["90000001", "90000002", "90000003"])]
        ## CC/Conta negativas, não utilizar no calculo
    
    def definicao_dados(self):
        self.df['Ano|Mes'] = self.df['Ano'] + "_" + self.df['Período'].astype(str).str.zfill(2)

        self.df['Mês'] = self.df['Período'].map({
            "1": "01 - Oct",
            "2": "02 - Nov",
            "3": "03 - Dec",
            "4": "04 - Jan",
            "5": "05 - Feb",
            "6": "06 - Mar",
            "7": "07 - Apr",
            "8": "08 - May",
            "9": "09 - Jun",
            "10": "10 - Jul",
            "11": "11 - Aug",
            "12": "12 - Sep"
        })

        # periodo_atual = int(datetime.today().strftime("%m"))
        
        peridos = {1 : 4, 2 : 5, 3 : 6, 4 : 7,
                   5 : 8, 6 : 9, 7 : 10, 8 : 11,
                   9 : 12, 10 : 1, 11 : 2, 12 : 3}

        self.df['Período'] = self.df['Período'].astype(int)
        self.df['Valor Consolidado'] = np.where(
            (self.df['REAL'] == float(0)) &
            (self.df['Período'] > peridos[int(datetime.today().strftime("%m"))] - 2) &
            (self.df['Período'] < peridos[int(datetime.today().strftime("%m"))] + 2),
                                                self.df['ORÇADO'],
                                                self.df['REAL'])
        
        self.df['Date Col'] = self.df.apply(lambda row: datetime(int(row['Ano']), int(row['Período']), 1), axis=1)

    def save_data(self):
        util.gera_arquivos(self.df, 'Date Col', PATH.DIRETORIO_HISTORICO_CUSTOS, agrupamento = "%Y_%m", type_file = ".parquet")
    
    def executor(self):
        self.load_data()
        self.definicao_dados()
        self.save_data()

# self = CustoHora()
# self.executor()

