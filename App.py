import os
from threading import Thread
import warnings
from datetime import datetime
import pandas as pd

from tratamentos.TratamentoHoras import HorasFabrica
from extracao.Dados import COHV, ApontamentoHoras, CustoHoras, DADOS, ApontamentoHorasDiario, PLAF
from tratamentos.PrevisaoDemanda import PrevisaoDemanda
from Paths import PATH
from tratamentos.ControleTurno import ControleTurnos
from tratamentos.CustoHora import CustoHora
from sap_automation_core import util, LOGGER as CustomLOGGER

warnings.filterwarnings("ignore")
log = CustomLOGGER("FACTORY HOURS CONTROL")

dados = DADOS(log)

cohv = COHV()
apontamento_horas = ApontamentoHoras()
apontamento_horas_dia = ApontamentoHorasDiario()
custo_horas = CustoHoras()
plaf = PLAF()

tratament = HorasFabrica()
predict = PrevisaoDemanda()
turnos = ControleTurnos()
CustHora = CustoHora()

log.info(f"Min extraction date - {dados.min_date_str}")
log.info(f"Max extraction date - {dados.max_date_str}")

def run():
    log.info("Execution started")

    def executor_sap():
        dados.abre_sap()

        p1 = Thread(target=cohv.executor)
        p2 = Thread(target=apontamento_horas.executor)
        p3 = Thread(target=custo_horas.executor)
        p4 = Thread(target=apontamento_horas_dia.executor)
        p5 = Thread(target=plaf.executor)

        p1.start()
        p2.start()
        p3.start()
        p4.start()
        p5.start()

        p1.join()
        p2.join()
        p3.join()
        p4.join()
        p5.join()
    
    def executor_logicas():
        p1 = Thread(target=tratament.executor)
        p2 = Thread(target=predict.executor)
        p3 = Thread(target=turnos.executor)

        p1.start()
        p2.start()
        p3.start()

        p1.join()
        p2.join()
        p3.join()

        CustHora.executor()

    executor_sap()
    log.info("Data extraction completed")

    executor_logicas()
    log.info("Data processing completed")

    detalhado, diario = tratament.get_database()
    detalhado_predito, diario_predito = predict.get_database()

    BaseTotalDetalhada = pd.concat([detalhado, detalhado_predito], ignore_index=True)
    BaseTotalDiaria = diario.merge(diario_predito, on = ["Ano", "Mês/Ano", "Semana/Ano", "Data", "RCtrP", "CenTrab"], how = "outer")

    BaseTotalDetalhada.to_parquet(os.path.join(PATH.DIRETORIO_TRATAMENTOS, "DetalhamentoTotal.parquet"))

    BaseTotalDiaria.to_parquet(os.path.join(PATH.DIRETORIO_TRATAMENTOS, "DiariaTotal.parquet"))
    BaseTotalDiaria.to_excel(os.path.join(PATH.DIRETORIO_HISTORICO_DIARIO, f"{datetime.today().strftime('%d_%m_%Y')}.xlsx"))
    log.info("Final datasets generated")

    util.fecha_excel()
    util.fecha_processo("saplogon.exe")

if __name__ == "__main__":
    run()
