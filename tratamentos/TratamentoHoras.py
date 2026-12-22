import pandas as pd
import polars as pl
import numpy as np
from datetime import datetime
import os
import warnings
warnings.filterwarnings("ignore")

from Util import UtilidadesHoraFabrica
from Paths import PATH

class HorasFabrica:

    @staticmethod
    def pecent_posto(base_teste):
        for group, df in base_teste.groupby(['Month', 'RCtrP', 'CenTrab']):
            base_teste.loc[(base_teste['Month'] == group[0]) &
                           (base_teste['RCtrP'] == group[1]) &
                           (base_teste['CenTrab'] == group[2]), "Total (h)"] = df['Tempo (h)'].sum(axis = 0)
        base_teste['% tempo'] = ((base_teste['Tempo (h)'] / base_teste['Total (h)'])).round(2).fillna(0)
        return base_teste
    
    def __init__(self):
        self.colunas = ['OP', 'Tp.', 'CenTrab', 'Standard', 'Atvd.a ser conf.',
                        'Standard.2', 'Atvd.a ser conf..2', 'RCtrP',
                        'Dt.lçto.', 'Últ.data início', 'Qtd.total de ordens']
        
        self.tipos = {'OP' : str,
                      'RCtrP' : str,
                      'Planejador MRP' : str,
                      'CenTrab' : str}
        
        self.utilidades = UtilidadesHoraFabrica()
        self.path = PATH()

    def load_data(self):
        self.df_planejado = self.utilidades.agrupa_arquivos(path_arquivos = self.path.DIRETORIO_HISTORICO_APONTAMENTOS, type_file = "parquet")
        self.df_planejado = self.df_planejado[self.colunas]

        self.df_planejado.dropna(subset=['OP', 'RCtrP'], inplace = True)
        self.df_planejado  = self.df_planejado[~self.df_planejado["CenTrab"].str.contains("EXTERNO|TERCEIRO")]
        self.df_plan = self.df_planejado.copy()

    def drop_values(self):
        df_ordens_canceladas = self.utilidades.agrupa_arquivos(self.path.DIRETORIO_HISTORICO_COHV,
                                                               type_file = 'parquet')
        df_ordens_canceladas["Ordem"] = df_ordens_canceladas["Ordem"].astype(str)
        self.df_plan = self.df_plan[~self.df_plan["OP"].isin(df_ordens_canceladas['Ordem'])]

        self.horas_erradas = pd.read_excel(os.path.join(self.path.DIRETORIO_APOIOS, "Ordens_Erro_CO11N.xlsx"), usecols=["ORDEM"], dtype=str)
        mascara_remocao = (
            self.df_plan["OP"].isin(self.horas_erradas["ORDEM"]) &
            ((self.df_plan['Atvd.a ser conf.'] + self.df_plan['Atvd.a ser conf..2']) == 0)
        )

        self.df_plan = self.df_plan[~mascara_remocao]

        self.ordens_manuais_retirada = pd.read_excel(os.path.join(self.path.DIRETORIO_APOIOS, "Remocao_Manual.xlsx"), usecols=["ORDEM"], dtype=str)
        
        mascara_remocao = (self.df_plan["OP"].isin(self.ordens_manuais_retirada["ORDEM"]))
        self.df_plan = self.df_plan[~mascara_remocao]
        
    def ajusta_resp(self):
        df_responsavel = pd.read_excel(os.path.join(self.path.DIRETORIO_APOIOS, 'Responsavel.xlsx'),
                                             dtype = str)
        
        self.df_plan["RCtrP"] = self.df_plan["CenTrab"].map(df_responsavel.set_index("CntrTrab")['RCtrP'])

    def basic_tratament(self):
        self.df_plan = self.df_plan[self.colunas]

        self.df_plan["RCtrP"].dropna(inplace=True)
        self.df_plan = self.df_plan[self.df_plan["RCtrP"].str.contains('001|002|003|004|005|006|007|008|009|010|011', na=False)]

        self.df_plan['OP'] = self.df_plan['OP'].astype(str)
        self.df_plan['Tp.'] = self.df_plan['Tp.'].astype('category')
        self.df_plan['CenTrab'] = self.df_plan['CenTrab'].astype(str)
        self.df_plan['RCtrP'] = self.df_plan['RCtrP'].astype('category')
        self.df_plan['Dt.lçto.'] = pd.to_datetime(self.df_plan['Dt.lçto.'])
        self.df_plan['Últ.data início'] = pd.to_datetime(self.df_plan['Últ.data início'])

        self.df_plan['Tempo (min)'] = self.df_plan.apply(
                lambda x: (x['Atvd.a ser conf.'] + x['Atvd.a ser conf..2']) 
                if (x['Atvd.a ser conf.'] + x['Atvd.a ser conf..2']) > 0 
                else (x['Standard'] + (x['Standard.2'] * x['Qtd.total de ordens'])),
                axis=1
            )
        
        self.df_plan['Tempo (h)'] = self.df_plan['Tempo (min)']/60

    def bases_horas(self):
        df_plan = self.df_plan.copy()

        teste = pl.DataFrame(df_plan)
        base_polars = teste.group_by(['Últ.data início', 'Dt.lçto.', 'Tp.', 'OP', 'RCtrP', 'CenTrab'], maintain_order=True).sum()

        self.base_teste = base_polars.to_pandas()
        self.base_teste['Dias dif'] = (self.base_teste['Últ.data início'] - self.base_teste['Dt.lçto.']).dt.days

        self.base_teste['Month'] = self.base_teste['Últ.data início'].dt.strftime("%Y/%b")

        self.base_teste['Últ.data início'] = pd.to_datetime(self.base_teste['Últ.data início'])
        self.base_teste['Dt.lçto.'] = pd.to_datetime(self.base_teste['Dt.lçto.'])

        self.base_teste.loc[self.base_teste['Dt.lçto.'] == self.base_teste['Últ.data início'],'Status'] = "OnTime"
        self.base_teste.loc[self.base_teste['Dt.lçto.'] > self.base_teste['Últ.data início'],'Status'] = "Atraso"
        self.base_teste.loc[self.base_teste['Dt.lçto.'] < self.base_teste['Últ.data início'],'Status'] = "Adiantado"
        self.base_teste.loc[(self.base_teste['Dt.lçto.'].isna()) & (self.base_teste['Últ.data início'].dt.date > datetime.today().date()),'Status'] = "Horas previstas"
        self.base_teste.loc[(self.base_teste['Dt.lçto.'].isna()) & (self.base_teste['Últ.data início'].dt.date < datetime.today().date()),'Status'] = "Horas em arraste"
        self.base_teste.loc[(self.base_teste['Dt.lçto.'].isna()) & (self.base_teste['Últ.data início'].dt.date == datetime.today().date()),'Status'] = "Pendente OnTime"

        self.base_teste = self.base_teste[['Últ.data início', 'Dt.lçto.', 'Tp.', 'OP', 'RCtrP', 'CenTrab',
                                            'Tempo (min)', 'Tempo (h)', 'Dias dif', 'Month', 'Status']]

        self.base_teste["Ano_Mês_Fiscal_lancamento"] = self.base_teste["Dt.lçto."].apply(self.utilidades.transformar_data_fiscal)
        
        self.base_teste['Mês_fiscal'] = self.base_teste['Dt.lçto.'].dt.month.map({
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
        self.base_teste.to_parquet(self.path.BASE_DETALHADA, engine="fastparquet")

    def percent_mes(self):
        temp = pl.DataFrame(self.base_teste)
        temp_meses = temp.group_by(['Month','RCtrP' ,'CenTrab' , 'Status'], maintain_order=True).agg([pl.count("OP"), pl.mean("Tempo (h)")])
        base_meses = temp_meses.to_pandas()

        base_meses = self.pecent_posto(base_meses)
        base_meses.to_parquet(self.path.BASE_MESES, engine="fastparquet")
    
    def _calcular_e_mesclar(self, df_base, filtro, col_agrupamento, col_soma, col_nova, df_datas):
        df_filtrado = df_base[filtro] if filtro is not None else df_base

        df_agrupado = (
            df_filtrado.groupby(col_agrupamento)[col_soma]
            .sum()
            .reset_index()
            .rename(columns={col_agrupamento[0] : "Data", col_soma: col_nova})
        )

        df_datas = df_datas.merge(
            df_agrupado,
            on=["Data", "RCtrP", "CenTrab"],
            how="left"
        )

        return df_datas

    def _planejado_dia(self, df_datas):
        return self._calcular_e_mesclar(
            self.base_teste, 
            filtro=None,
            col_agrupamento=["Últ.data início", "RCtrP", "CenTrab"],
            col_soma="Tempo (h)",
            col_nova="Planejado dia",
            df_datas=df_datas
        )
    
    def _adiantado_do_planejado(self, df_datas):
        filtro = self.base_teste["Últ.data início"] > self.base_teste["Dt.lçto."]
        return self._calcular_e_mesclar(
            self.base_teste,
            filtro=filtro,
            col_agrupamento=["Últ.data início", "RCtrP", "CenTrab"],
            col_soma="Tempo (h)",
            col_nova="Adiantado (planejado)",
            df_datas=df_datas
        )
    
    def _realizado_do_planejado(self, df_datas):
        filtro = self.base_teste["Últ.data início"] == self.base_teste["Dt.lçto."]
        return self._calcular_e_mesclar(
            self.base_teste,
            filtro=filtro,
            col_agrupamento=["Últ.data início", "RCtrP", "CenTrab"],
            col_soma="Tempo (h)",
            col_nova="Realizado (planejado)",
            df_datas=df_datas
        )
    
    def _atrasado_do_planejado(self, df_datas):
        filtro = self.base_teste["Últ.data início"] < self.base_teste["Dt.lçto."]
        return self._calcular_e_mesclar(
            self.base_teste,
            filtro=filtro,
            col_agrupamento=["Últ.data início", "RCtrP", "CenTrab"],
            col_soma="Tempo (h)",
            col_nova="Atrasado (planejado)",
            df_datas=df_datas
        )

    def _arraste_do_planejado(self, df_datas):
        filtro = self.base_teste["Dt.lçto."].isna()
        return self._calcular_e_mesclar(
            self.base_teste,
            filtro=filtro,
            col_agrupamento=["Últ.data início", "RCtrP", "CenTrab"],
            col_soma="Tempo (h)",
            col_nova="Arraste (planejado)",
            df_datas=df_datas
        )

    def _percentual(self, df, coluna, numerador, denominador):
        df[coluna] = (df[numerador] / df[denominador]).round(2).fillna(0)

    def _total_realizado(self, df_datas):
        filtro = ~self.base_teste["Dt.lçto."].isna()
        return self._calcular_e_mesclar(
            self.base_teste,
            filtro=filtro,
            col_agrupamento=["Dt.lçto.", "RCtrP", "CenTrab"],
            col_soma="Tempo (h)",
            col_nova="Realizado (total)",
            df_datas=df_datas
        )

    def _total_adiantado(self, df_datas):
        filtro = self.base_teste["Últ.data início"] > self.base_teste["Dt.lçto."]
        return self._calcular_e_mesclar(
            self.base_teste,
            filtro=filtro,
            col_agrupamento=["Dt.lçto.", "RCtrP", "CenTrab"],
            col_soma="Tempo (h)",
            col_nova="Adiantado (total)",
            df_datas=df_datas
        )
    
    def _total_atrasado(self, df_datas):
        filtro = self.base_teste["Últ.data início"] < self.base_teste["Dt.lçto."]
        return self._calcular_e_mesclar(
            self.base_teste,
            filtro=filtro,
            col_agrupamento=["Dt.lçto.", "RCtrP", "CenTrab"],
            col_soma="Tempo (h)",
            col_nova="Atrasado (total)",
            df_datas=df_datas
        )

    def calendario(self):
        df_temp = self.base_teste.copy()

        df_calendario = pd.concat(
            [
                df_temp['Últ.data início'].dropna().rename("Data"),
                df_temp['Dt.lçto.'].dropna().rename("Data")
            ],
            ignore_index=True
        ).drop_duplicates().reset_index(drop=True)

        df_datas = pd.merge(
            df_calendario.to_frame(),
            self.base_teste[["RCtrP", "CenTrab"]].drop_duplicates(),
            how="cross"
        ).sort_values(by=["Data", "RCtrP"]).reset_index(drop=True)

        self.df_datas = df_datas
    
    def colunas_analise(self):
        self.df_datas['Ano'] = self.df_datas['Data'].dt.strftime("%Y")
        self.df_datas['Mês/Ano'] = self.df_datas['Data'].dt.strftime("%Y/%m")
        self.df_datas['Semana/Ano'] = self.df_datas['Data'].dt.strftime("%U/%Y")

        funcoes = [
            self._planejado_dia,
            self._adiantado_do_planejado,
            self._realizado_do_planejado,
            self._atrasado_do_planejado,
            self._arraste_do_planejado,
            self._total_adiantado,
            self._total_realizado,
            self._total_atrasado
        ]

        for func in funcoes:
            self.df_datas = func(self.df_datas)

        self.df_datas.replace(0, np.nan, inplace=True)
        self.df_datas.dropna(subset=['Planejado dia', 'Adiantado (planejado)','Realizado (planejado)',
                                    'Atrasado (planejado)', 'Arraste (planejado)', 'Adiantado (total)',
                                    'Realizado (total)', 'Atrasado (total)'], how='all', inplace=True)

        self.df_datas.to_parquet(self.path.BASE_DIARIA, engine="fastparquet")

    def get_database(self):
        return self.base_teste, self.df_datas
    
    def executor(self):
        print("[Factory Hours Management] Data processing - Execution started")
        print("[Factory Hours Management] Data processing - Loading data")
        self.load_data()
        print("[Factory Hours Management] Data processing - Cleaning closed OPs and adjusting problematic owners")
        self.drop_values()
        self.ajusta_resp()
        print("[Factory Hours Management] Data processing - Processing and consolidation started")
        self.basic_tratament()
        print("[Factory Hours Management] Data processing - Orders reading completed")
        self.bases_horas()
        print("[Factory Hours Management] Data processing - Initial processing completed")
        self.percent_mes()
        self.calendario()
        self.colunas_analise()
        print("[Factory Hours Management] Data processing - Daily base completed")
        print("[Factory Hours Management] Data processing - Execution completed")

if __name__ == "__main__":
    self = HorasFabrica()
