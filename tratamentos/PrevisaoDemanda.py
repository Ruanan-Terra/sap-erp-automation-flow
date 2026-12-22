import datetime
import os
from time import sleep
import warnings
import numpy as np
from tqdm import tqdm
import pandas as pd

from Paths import PATH
from Util import UtilidadesHoraFabrica
from sap_automation_core import calendario

warnings.simplefilter(action='ignore', category=FutureWarning)
tqdm.pandas()

class PrevisaoDemanda:

    def __init__(self):
        self.hoje = datetime.datetime.today()
        self.calendario_fabril = calendario.Calendario()
    
    def _dias_uteis(self, date_base, date_calc, dias):
        dias = self.calendario_fabril.diferenca_dias_uteis(date_base, date_calc) + dias
        dias = int(dias)
        
        self.calendario_fabril.dias_uteis["Data"] = self.calendario_fabril.dias_uteis["Data"].apply(
            lambda d: d if isinstance(d, datetime.date) else d.date()
        )

        df = self.calendario_fabril.dias_uteis[self.calendario_fabril.dias_uteis["Data"] >= pd.to_datetime(date_base).date()].reset_index(drop=True)

        if len(df) > dias:
            return df.iloc[dias]["Data"]
        else:
            raise IndexError(f"Não há dias úteis suficientes para somar {dias} a partir de {date_base}.")

    def base_carteira(self):
        carteira_path = os.path.join(PATH.DIRETORIO_ORIGIN, "Carteira_Pedidos", "Carteira Completa.xlsx")
        carteira = pd.read_excel(carteira_path)
        carteira = carteira[carteira['Semana Planejada SAP'] != "NÃO PLANEJADA"]
        carteira['Data'] = pd.to_datetime(carteira['Data Mapa'])
        p_dia = datetime.datetime(self.hoje.year, (self.hoje.month), 1)
        carteira = carteira[carteira['Data'] >= p_dia]
        i_mes = p_dia + datetime.timedelta(days=120)
        carteira = carteira[carteira['Data'] <= i_mes]
        self.obras_analisadas_df = carteira[['Obra', 'Data']]

    def load_data(self):
        mapl_df = pd.read_excel(os.path.join(PATH.DIRETORIO_CARGA_MAQUINA, "MAPL_t.xlsx"))
        mapl_df = mapl_df.drop_duplicates(subset=['Grupo listas tarefas'])
        mapl_df = mapl_df.set_index('Grupo listas tarefas')

        self.cewb_df = pd.read_csv(os.path.join(PATH.DIRETORIO_SAP, "CEWB.txt"),
                                   sep = "\t",
                                   engine = "python",
                                   skiprows = 3,
                                   encoding = "latin_1",
                                   usecols = ['GrLisTar', 'CenTrab', 'Oper', 'Standard', 'Standard.1', 'TmpEspCenT'],
                                   dtype = {'GrLisTar' : int,
                                            'CenTrab' : str,
                                            'Oper' : int})
        self.cewb_df["CenTrab"] = self.cewb_df["CenTrab"].astype(str)
        self.cewb_df  = self.cewb_df[~self.cewb_df["CenTrab"].str.contains("EXTERNO|TERCEIRO")]

        for col in ['CenTrab', 'TmpEspCenT']:
            self.cewb_df[col] = self.cewb_df[col].astype(str).str.replace(" ", "").str.replace(",", ".")
        
        self.cewb_df['Standard'] = pd.to_numeric(self.cewb_df['Standard'].astype(str).str.replace(",", "."))
        self.cewb_df['Standard.1'] = pd.to_numeric(self.cewb_df['Standard.1'].astype(str).str.replace(",", "."))

        self.cewb_df['TmpEspCenT'] = self.cewb_df['TmpEspCenT'].fillna(0)
        self.cewb_df['TmpEspCenT'] = self.cewb_df['TmpEspCenT'].astype(str).astype(np.float64).astype(int)

        self.cewb_df['Material'] = self.cewb_df['GrLisTar'].map(mapl_df['Material'])
        self.cewb_df.sort_values(by = ['Material', 'Oper'], inplace=True)
        
        self.df_plaf = pd.read_parquet(UtilidadesHoraFabrica().get_most_recent_file(folder_path = PATH.BASE_PLAF),
                                       columns=['Material', 'Qtd.ordem planejada', 'Data-base do início',
                                    'Planejador MRP', 'Respon.ctrl.produção', 'Ordem planejada'])
        
        self.df_plaf = self.df_plaf[~self.df_plaf["Respon.ctrl.produção"].isin(["P01", "P02", "P03", "P04", "P05", "P06", "P07", "P08"])]
        self.df_plaf = self.df_plaf[self.df_plaf["Data-base do início"] <= (datetime.datetime.today() + datetime.timedelta(weeks = 52))]

    def data_types(self):
        self.df_plaf['Material'] = self.df_plaf['Material'].astype(str)
        self.df_plaf['Qtd.ordem planejada'] = self.df_plaf['Qtd.ordem planejada'].astype(np.float64)
        self.df_plaf['Data-base do início'] = pd.to_datetime(self.df_plaf['Data-base do início'])
        self.df_plaf['Planejador MRP'] = self.df_plaf['Planejador MRP'].astype("category")
        self.df_plaf['Respon.ctrl.produção'] = self.df_plaf['Respon.ctrl.produção'].astype("category")
        self.df_plaf['Ordem planned'] = self.df_plaf['Ordem planejada'].astype(str)
    
    def merge_data(self):
        self.df_marged = pd.merge(self.df_plaf, self.cewb_df, on='Material', how="left")
        self.df_marged['TmpEspCenT'].fillna(0, inplace=True)
        self.df_marged.sort_values(by = ['Ordem planejada', 'Material', 'Oper'], inplace=True)
        self.df_marged['Tempo (min)'] = self.df_marged['Standard'] + (self.df_marged['Standard.1'] * self.df_marged['Qtd.ordem planejada'])
        self.df_marged['Tempo (h)'] = self.df_marged['Tempo (min)'] / 60

    def calcular_datas_operacao(self):
        list_buffer = []

        def calcula_datas(grupo):
            data_temp = pd.NaT
            registros = []
            for idx, row in grupo.iterrows():
                data_inicio = pd.Timestamp(row['Data-base do início'])
                tmp_esp = int(row['TmpEspCenT'])
                
                data_temp = data_inicio if data_temp is pd.NaT else data_temp
                data_calculada = data_temp if tmp_esp == 0 else self._dias_uteis(data_inicio, data_temp, tmp_esp)

                data_temp = data_calculada
                
                registros.append({
                    "Ordem planejada": row['Ordem planejada'],
                    "Data planejada": row['Data-base do início'],
                    "Planejador MRP": row['Planejador MRP'],
                    "Respon.ctrl.produção": row['Respon.ctrl.produção'],
                    "CenTrab": row['CenTrab'],
                    "Material": row['Material'],
                    "Quantidade": row['Qtd.ordem planejada'],
                    "Oper": row['Oper'],
                    "Tempo (min)": row['Tempo (min)'],
                    "Tempo (h)": row['Tempo (h)'],
                    "Tempo operacao": row['TmpEspCenT'],
                    "Data calculada": pd.to_datetime(data_calculada)
                })
            return registros

        list_buffer = self.df_marged.groupby(['Material', 'Ordem planejada']).progress_apply(calcula_datas)
        list_buffer = [item for sublist in list_buffer for item in sublist]

        self.df_predito = pd.DataFrame(list_buffer)

    def base_configuravel(self):
        gab_config = pd.read_csv(os.path.join(PATH.DIRETORIO_APOIOS, "configuraveis.txt"))
        value = gab_config.columns[0]
        lista = gab_config[gab_config.columns[0]].unique().tolist()
        lista.append(value)

        self.df_n_config = self.df_predito[~self.df_predito["Material"].isin(lista)]
        self.df_config = self.df_predito[self.df_predito["Material"].isin(lista)]

    def retira_duplicada(self):
        self.df_config.drop_duplicates(subset=['Ordem planejada', 'CenTrab', 'Material'], inplace=True)

    def junta_base(self):
        self.df_base_final = pd.concat([self.df_n_config, self.df_config], ignore_index=True)
        self.df_base_final.to_excel(os.path.join(PATH.DIRETORIO_TRATAMENTOS, "BasePrevista.xlsx"), index=False)

    def baseDiaria(self):
        self.df_filter = self.df_base_final[self.df_base_final["Data calculada"] <= (datetime.datetime.today() + datetime.timedelta(weeks=7))]
        self.df_diario = (
            self.df_filter
            .groupby(['Data calculada', 'Respon.ctrl.produção', 'CenTrab'], as_index=False)[['Tempo (h)']]
            .sum()
            .rename(
                columns={
                    "Tempo (h)": "Predito",
                    "Data calculada": "Data",
                    "Respon.ctrl.produção": "RCtrP"
                }
            )
        )

        self.df_diario['Ano'] = self.df_diario['Data'].dt.strftime("%Y")
        self.df_diario['Mês/Ano'] = self.df_diario['Data'].dt.strftime("%Y/%m")
        self.df_diario['Semana/Ano'] = self.df_diario['Data'].dt.strftime("%U/%Y")
        
        self.df_diario.to_excel(os.path.join(PATH.DIRETORIO_TRATAMENTOS, "DiariaPrevista.xlsx"), index=False)

    def baseDetalhada(self):
        self.df_detalhado = (self.df_filter.groupby(['Data calculada', 'Ordem planejada', 'Planejador MRP', 'Respon.ctrl.produção', 'CenTrab'], as_index=False)[['Tempo (min)', 'Tempo (h)']]
                             .sum()
                             .rename(columns = {"Data calculada" : "Últ.data início",
                                                "Ordem planejada" : "OP",
                                                "Respon.ctrl.produção" : "RCtrP",
                                                "Planejador MRP" : "Tp."}))
        
        self.df_detalhado["Dt.lçto."] = pd.NaT
        self.df_detalhado["Dias dif"] = None
        self.df_detalhado["Status"] = "Predito"
        self.df_detalhado['Month'] = self.df_detalhado['Últ.data início'].dt.strftime("%Y/%b")

        self.df_detalhado["Ano_Mês_Fiscal_lancamento"] = self.df_detalhado["Últ.data início"].apply(UtilidadesHoraFabrica().transformar_data_fiscal)
        self.df_detalhado['Mês_fiscal'] = self.df_detalhado['Últ.data início'].dt.month.map({
            10: "01 - Oct",
            11: "02 - Nov",
            12: "03 - Dec",
            1: "04 - Jan",
            2: "05 - Feb",
            3: "06 - Mar",
            4: "07 - Apr",
            5: "08 - May",
            6: "09 - Jun",
            7: "10 - Jul",
            8: "11 - Aug",
            9: "12 - Sep"
        })
       
        detalhado_previsto_path = os.path.join(PATH.DIRETORIO_TRATAMENTOS, "DetalhamentoPrevisto.xlsx")
        if os.path.exists(detalhado_previsto_path):
            os.remove(detalhado_previsto_path)
            sleep(1)
        
        self.df_detalhado.to_excel(detalhado_previsto_path, index=False)
        
    def get_database(self):
        return self.df_detalhado, self.df_diario

    def executor(self):
        print("[Factory Hours Management] Demand forecasting - Execution started")
        self.base_carteira()
        self.load_data()
        self.data_types()
        print("[Factory Hours Management] Demand forecasting - Basic processing completed")
        self.merge_data()
        print("[Factory Hours Management] Demand forecasting - Forecasting started")
        self.calcular_datas_operacao()
        print("[Factory Hours Management] Demand forecasting - Forecasting completed")
        self.base_configuravel()
        self.retira_duplicada()
        self.junta_base()
        print("[Factory Hours Management] Demand forecasting - Configurables processing completed")
        self.baseDiaria()
        self.baseDetalhada()
        print("[Factory Hours Management] Demand forecasting - Saving process completed")

if __name__ == "__main__":
    self = PrevisaoDemanda()
    self.executor()
