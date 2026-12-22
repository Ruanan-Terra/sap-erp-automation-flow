# ERP Manufacturing Automation - Production Hours Control

[![Python Version](https://img.shields.io/badge/python-3.8%2B-blue.svg)](https://www.python.org/)
[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](https://opensource.org/licenses/MIT)

This repository is a **generic, enterprise-grade Proof of Concept (PoC)** for extracting (via SAP GUI Scripting), processing, and forecasting hours applied in manufacturing production lines. The main goal of the pipeline is to calculate the efficiency of order planning by comparing planned versus actual executed hours, controlling time dispersion, and early/late industrial reporting.

---

## 🏗️ System Architecture

The project is structured in a modular and organized way into specific packages:

```
├── main_horaFabrica.py    # Application entry point
├── App.py                 # Main orchestrator (runs extraction and logic in parallel)
├── Paths.py               # Centralizer for relative and configurable paths of the local data lake
├── Util.py                # Utilities for grouping, file generation, and fiscal date calculations
├── generate_mock_data.py  # Script to generate synthetic mock data for local testing
├── requirements.txt       # Minimum required dependencies
├── sap_automation_core/   # Generic wrapper replacing private corporate libraries
│   ├── __init__.py
│   ├── sap_gui.py         # SAP Logon COM Scripting connection orchestrator and Dry-Run
│   ├── calendario.py      # Generic fiscal calendar generator and business days calculation
│   ├── diretorios.py      # Base data directory setup
│   ├── logger.py          # Standardized logging wrapper via builtin logging library
│   └── utils.py           # Management of windows and support processes (Excel, SAP)
├── extracao/              # Extraction robots for SAP ERP
│   ├── __init__.py
│   └── Dados.py           # SAP GUI connection and simulated reports export (APPOINTMENTS, COHV, COSTS, PLAF)
└── tratamentos/           # Analytical logic and ETL modules
    ├── __init__.py
    ├── TratamentoHoras.py # Main ETL and appointment classification
    ├── ControleTurno.py   # Shift distribution and date adjustments
    ├── PrevisaoDemanda.py # Future demand hours forecasting (based on PLAF and CEWB tables)
    └── CustoHora.py       # Consolidated budgeted vs actual cost consolidation for manufacturing CCs
```

---

## ⚙️ Environment Variables and Configuration

The ERP automation robot is flexible and secure, decoupling corporate data and credentials through environment variables.

### Connection and Simulation Settings
| Variable | Description | Default Value |
| :--- | :--- | :--- |
| `SAP_DRY_RUN` | If `True` (or `1`, `t`), bypasses physical SAP COM connection and runs in simulation mode. *Note: Automatically set to True on macOS/Linux.* | `False` |
| `ERP_AUTOMATION_BASE_DIR` | Root directory for temporary input and output files. | `./data` |
| `SAP_LOGON_PATH` | Installation path of the SAP Logon executable on Windows. | `C:\Program Files (x86)\SAP\FrontEnd\SAPgui\saplogon.exe` |
| `SAP_CONNECTION_NAME` | Server/Connection name configured in SAP Logon. | `ERP_PRODUCTION_SYSTEM` |
| `SAP_CLIENT` | Client ID code of the SAP system. | `100` |
| `SAP_USER` | Username for SAP GUI logon. | `DEMO_USER` |
| `SAP_USER_ID` | Identifier (Personnel Number/User ID) for internal transaction filters. | `DEMO_USER_ID` |
| `SAP_PASSWORD` | Password for SAP GUI logon. | `""` |
| `SAP_LANG` | Default language for the SAP session. | `PT` |

### Transactions and Layout Variants Settings
| Variable | Description | Default Value |
| :--- | :--- | :--- |
| `SAP_TRANS_PRODUCTION_HOURS`| SAP transaction for the production hours report. | `ZPP_PRODUCTION_HOURS` |
| `SAP_TRANS_COHV` | SAP transaction for bulk order header querying/processing. | `cohv` |
| `SAP_TRANS_COST_REPORT` | SAP transaction for the cost report. | `ZFI_COST_REPORT` |
| `SAP_TRANS_PLANNED_ORDERS` | SAP transaction to export the PLAF planned orders table. | `ZPP_PLANNED_ORDERS` |
| `SAP_VARIANT_HOURS` | Layout variant for production hours export. | `GENERIC_LAYOUT_HOURS` |
| `SAP_VARIANT_COHV` | Layout variant for COHV export. | `GENERIC_LAYOUT_COHV` |
| `SAP_VARIANT_PLAF` | Layout variant for PLAF table export. | `GENERIC_LAYOUT_PLAF` |

---

## 🚀 How to Run Locally (Simulated Mode)

Any developer or recruiter can test the full processing flow completely autonomously (even on operating systems like macOS/Linux that do not natively support SAP GUI Scripting) using the **Simulation Mode (Dry-Run)**.

### 1. Clone the Repository
```bash
git clone https://github.com/your-username/erp-manufacturing-hours-automation.git
cd erp-manufacturing-hours-automation
```

### 2. Set Up a Virtual Environment (Recommended)

**On Linux/macOS:**
```bash
python3 -m venv venv
source venv/bin/activate
pip install -r requirements.txt
```

**On Windows:**
```powershell
python -m venv venv
.\venv\Scripts\activate
pip install -r requirements.txt
```

### 3. Generate Simulated Database (Mock Data)
This command will create a `./data/` folder structure and populate all tables (such as `ApontamentoHoras`, `COHV`, `PLAF`, `CustoHoras`, `CEWB` and support files) with mock test data, automatically calculating dates to fit in the correct range for fiscal analysis.
```bash
python generate_mock_data.py
```

### 4. Run the Pipeline (Simulation Mode)
*On macOS/Linux, the pipeline will detect the OS and automatically activate simulation mode (Dry-Run).*

**On Linux/macOS:**
```bash
python main_horaFabrica.py
```

**On Windows (manually enabling simulation):**
```powershell
$env:SAP_DRY_RUN="True"
python main_horaFabrica.py
```

---

## 📊 Produced Outputs

After successful pipeline execution, the automation consolidates raw ERP tables into the following datasets, ready for ingestion in BI tools (Power BI, Tableau) or Data Lakes:

### Processed Datasets (`./data/processed/`)
* `DetalhamentoTotal.parquet`: Full unified historical database (consolidated history + future forecasts).
* `DiariaTotal.parquet`: Pivot table by day and Work Center, merging actual/planned data with forecasts.
* `BaseDetalhada.parquet`: Detailed history of processed hours marked with status flags.
* `BaseDiaria.parquet`: Daily comparison (planned vs early vs actual vs late) grouped by day and Work Center.
* `BaseMeses.parquet`: Monthly percentage distribution of time by status (OnTime, Late, Early, etc.).
* `DetalhadoTurnos.parquet`: Detailed hour postings history with operational shift classification (Shift 1, 2, and 3).
* `BaseDiariaTurnos.parquet`: Consolidated daily shift classification.
* `BasePrevista.xlsx`: Future demand forecast of gross hours based on planned orders (`PLAF`) and routings (`CEWB`).
* `DiariaPrevista.xlsx`: Consolidated daily forecast of future demand hours by Work Center.
* `DetalhamentoPrevisto.xlsx`: Consolidated formatted detailed forecast.

### Operational Reports and Monthly History
* `data/history_daily/DD_MM_YYYY.xlsx`: Daily operational spreadsheet report generated at execution completion.
* `data/history_hours/YYYY_MM.parquet`: Raw hour postings history segmented by posting year/month.
* `data/history_cohv/YYYY_MM.parquet`: History of completed/modified order headers.
* `data/history_costs/YYYY_MM.parquet`: Monthly consolidated history of accounts and cost centers.

---

## ⚖️ Legal Compliance & Information Security

This repository was developed under strict principles of compliance and anonymization:
1. **Zero Corporate Data**: There are no real company names, internal network servers, credentials, emails, custom layouts, or employee records in the code or git history.
2. **Decoupling of Proprietary Elements**: The internal corporate library was replaced by the `sap_automation_core` package built on top of public open-source packages.
3. **Abstraction of Custom Transactions**: Custom transactions and reports were parameterized and renamed to generic placeholders (e.g., `ApontamentoHoras`, `CustoHoras`, and `PLAF`).
