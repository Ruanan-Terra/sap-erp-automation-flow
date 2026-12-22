import os
from pathlib import Path

# Relative base path for the data directory (can be overridden via environment variables)
BASE_DIR = Path(os.getenv("ERP_AUTOMATION_BASE_DIR", "./data"))

DIRETORIO_CARGA_MAQUINA = str(BASE_DIR / "machine_load")
