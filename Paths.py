import os
from pathlib import Path
from sap_automation_core import diretorios

# Base directory relative to the workspace, configurable via environment variables
BASE_DIR = Path(os.getenv("ERP_AUTOMATION_BASE_DIR", "./data"))

class PATH:
    DIRETORIO_ORIGIN = str(BASE_DIR)

    DIRETORIO_SAP = str(BASE_DIR / "sap_raw")
    DIRETORIO_TRATAMENTOS = str(BASE_DIR / "processed")
    DIRETORIO_HISTORICO_APONTAMENTOS = str(BASE_DIR / "history_hours")
    DIRETORIO_HISTORICO_COHV = str(BASE_DIR / "history_cohv")
    DIRETORIO_HISTORICO_DIARIO = str(BASE_DIR / "history_daily")
    DIRETORIO_HISTORICO_CUSTOS = str(BASE_DIR / "history_costs")
    DIRETORIO_APOIOS = str(BASE_DIR / "control_base")
    DIRETORIO_ORD_ENCE = str(BASE_DIR / "history_cohv")
    DIRETORIO_EXECUCAO_DIARIA = str(BASE_DIR / "history_daily_executed")
    
    BASE_DETALHADA = str(BASE_DIR / "processed" / "BaseDetalhada.parquet")
    BASE_MESES = str(BASE_DIR / "processed" / "BaseMeses.parquet")
    BASE_DIARIA = str(BASE_DIR / "processed" / "BaseDiaria.parquet")

    BASE_TURNOS = str(BASE_DIR / "processed" / "DetalhadoTurnos.parquet")
    BASE_DIARIA_TURNOS = str(BASE_DIR / "processed" / "BaseDiariaTurnos.parquet")

    BASE_PLAF = str(BASE_DIR / "planned_orders" / "history_plaf_parquet")

    DIRETORIO_CARGA_MAQUINA = diretorios.DIRETORIO_CARGA_MAQUINA
