import os
import pandas as pd
import numpy as np
from datetime import datetime, timedelta

def generate_mock_data():
    base_dir = "./data"
    
    # 1. Create directories
    dirs = [
        os.path.join(base_dir, "sap_raw"),
        os.path.join(base_dir, "processed"),
        os.path.join(base_dir, "history_hours"),
        os.path.join(base_dir, "history_cohv"),
        os.path.join(base_dir, "history_daily"),
        os.path.join(base_dir, "history_costs"),
        os.path.join(base_dir, "control_base"),
        os.path.join(base_dir, "history_daily_executed"),
        os.path.join(base_dir, "planned_orders", "history_plaf_parquet"),
        os.path.join(base_dir, "machine_load"),
        os.path.join(base_dir, "Carteira_Pedidos")
    ]
    
    for d in dirs:
        os.makedirs(d, exist_ok=True)
        
    print("Mock directories created.")

    # Reference dates relative to execution time
    today = datetime.today()
    
    # Generate dates within the last 7 months and next 1 month
    date_list = [today - timedelta(days=x) for x in range(0, 180, 5)]
    future_date_list = [today + timedelta(days=x) for x in range(5, 30, 5)]
    
    # 2. Mock ApontamentoHoras.xlsx and ApontamentoHorasDiario.xlsx
    zp_ops = [str(1000000 + i) for i in range(len(date_list))]
    zp_data = {
        'OP': zp_ops,
        'Tp.': ['PP01' if i % 2 == 0 else 'PP02' for i in range(len(date_list))],
        'CenTrab': ['MAQ_A' if i % 3 == 0 else 'MAQ_B' if i % 3 == 1 else 'MAQ_C' for i in range(len(date_list))],
        'Standard': [10.5 + i for i in range(len(date_list))],
        'Atvd.a ser conf.': [0.0 if i % 5 == 0 else 8.0 + i for i in range(len(date_list))],
        'Standard.2': [2.0 for _ in range(len(date_list))],
        'Atvd.a ser conf..2': [0.0 if i % 5 == 0 else 1.5 for i in range(len(date_list))],
        'RCtrP': ['001' if i % 2 == 0 else '002' for i in range(len(date_list))],
        'Dt.lçto.': [d.strftime("%Y-%m-%d") for d in date_list],
        'Últ.data início': [(d - timedelta(days=i % 2)).strftime("%Y-%m-%d") for i, d in enumerate(date_list)],
        'Qtd.total de ordens': [5.0 for _ in range(len(date_list))],
        'InícExecução': ['08:30:00' if i % 3 == 0 else '17:45:00' if i % 3 == 1 else '03:15:00' for i in range(len(date_list))]
    }
    df_zp = pd.DataFrame(zp_data)
    df_zp.to_excel(os.path.join(base_dir, "sap_raw", "ApontamentoHoras.xlsx"), index=False)
    
    # Diária is a subset (e.g. recent dates)
    df_zp_dia = df_zp.head(10).copy()
    df_zp_dia.to_excel(os.path.join(base_dir, "sap_raw", "ApontamentoHorasDiario.xlsx"), index=False)
    
    # 3. Mock COHV.xlsx
    cohv_ops = [str(2000000 + i) for i in range(10)]
    cohv_data = {
        'Ordem': cohv_ops,
        'Tipo de ordem': ['PP01' for _ in range(10)],
        'Material roteiro': [f'MAT_{100+i}' for i in range(10)],
        'Respon.ctrl.produção': ['001' if i % 2 == 0 else '002' for i in range(10)],
        'Texto breve material': [f'Material de teste {i}' for i in range(10)],
        'Status do sistema': ['ENCE' if i % 2 == 0 else 'LIB' for i in range(10)],
        'Quantidade da ordem (GMEIN)': [10.0 for _ in range(10)],
        'Qtd.fornecida (GMEIN)': [10.0 for _ in range(10)],
        'Data início (prog.)': [d.strftime("%Y-%m-%d") for d in date_list[:10]]
    }
    df_cohv = pd.DataFrame(cohv_data)
    df_cohv.to_excel(os.path.join(base_dir, "sap_raw", "COHV.xlsx"), index=False)
    
    # 4. Mock CustoHoras.xlsx (Costs)
    months_fiscal = ["1", "2", "3", "4", "5", "6", "7", "8", "9", "10", "11", "12"]
    zk_rows = []
    for m in months_fiscal:
        zk_rows.append({
            'Filial': '0001',
            'Ano': str(today.year),
            'Período': m,
            'Centro de Custo': '10000001',
            'Conta': '100000001',
            'Ciclo': '001',
            'REAL': 5000.00 + float(m)*100,
            'ORÇADO': 5500.00
        })
    df_zk = pd.DataFrame(zk_rows)
    df_zk.to_excel(os.path.join(base_dir, "sap_raw", "CustoHoras.xlsx"), index=False)
    
    # 5. Mock CEWB.txt (Roteiros)
    # The file has 3 commented/skipped lines before header
    cewb_lines = [
        "=========================================",
        " SAP CEWB Export - Mock Data For testing",
        "=========================================",
        "GrLisTar\tCenTrab\tOper\tStandard\tStandard.1\tTmpEspCenT",
        f"1001\tMAQ_A\t10\t5,5\t1,2\t2",
        f"1002\tMAQ_B\t10\t8,0\t0,5\t0",
        f"1003\tMAQ_C\t20\t12,3\t2,1\t4"
    ]
    with open(os.path.join(base_dir, "sap_raw", "CEWB.txt"), "w", encoding="latin_1") as f:
        f.write("\n".join(cewb_lines))
        
    # 6. Mock PLAF.parquet (Planned Orders) inside planned_orders/history_plaf_parquet
    plaf_data = {
        'Material': ['MAT_101', 'MAT_102', 'MAT_103'],
        'Qtd.ordem planejada': [10.0, 20.0, 15.0],
        'Data-base do início': [pd.Timestamp(d) for d in future_date_list[:3]],
        'Planejador MRP': ['P01', 'P02', 'P01'],
        'Respon.ctrl.produção': ['001', '002', '001'],
        'Ordem planejada': ['PL10001', 'PL10002', 'PL10003']
    }
    df_plaf = pd.DataFrame(plaf_data)
    
    # Also write PLAF_total.xlsx in planned_orders
    plaf_total_data = {
        'Material': ['MAT_101', 'MAT_102', 'MAT_103'],
        'Centro planej.': ['0001', '0001', '0001'],
        'Tipo proposta pedido': ['PE', 'PE', 'PE'],
        'Tipo de suprimento': ['E', 'E', 'E'],
        'Qtd.ordem planejada': [10, 20, 15],
        'Data-base do início': [d.strftime("%Y-%m-%d") for d in future_date_list[:3]],
        'Data-base do fim': [(d + timedelta(days=2)).strftime("%Y-%m-%d") for d in future_date_list[:3]],
        'Data abertura plan.': [d.strftime("%Y-%m-%d") for d in future_date_list[:3]],
        'Planejador MRP': ['P01', 'P02', 'P01'],
        'Código conversão': ['', '', ''],
        'Nº reserva': ['R1', 'R2', 'R3'],
        'Depósito': ['0001', '0001', '0001'],
        'Consumo': ['', '', ''],
        'Estoque especial': ['', '', ''],
        'Elemento PEP': ['', '', ''],
        'Utiliz.lista técnica': ['1', '1', '1'],
        'Respon.ctrl.produção': ['001', '002', '001'],
        'Erro de programação': ['', '', ''],
        'UM básica': ['PC', 'PC', 'PC'],
        'Ordem planejada': ['PL10001', 'PL10002', 'PL10003']
    }
    df_plaf_total = pd.DataFrame(plaf_total_data)
    df_plaf_total.to_excel(os.path.join(base_dir, "planned_orders", "PLAF_total.xlsx"), index=False)
    
    # Most recent parquet filename schema matches todays date
    plaf_parquet_path = os.path.join(base_dir, "planned_orders", "history_plaf_parquet", f"{today.strftime('%d_%m_%Y')}.parquet")
    df_plaf.to_parquet(plaf_parquet_path, index=False)

    # 7. Mock support control files inside control_base
    # Ordens_Erro_CO11N.xlsx
    pd.DataFrame({'ORDEM': ['999999']}).to_excel(os.path.join(base_dir, "control_base", "Ordens_Erro_CO11N.xlsx"), index=False)
    
    # Remocao_Manual.xlsx
    pd.DataFrame({'ORDEM': ['888888']}).to_excel(os.path.join(base_dir, "control_base", "Remocao_Manual.xlsx"), index=False)
    
    # Responsavel.xlsx
    resp_data = {
        'CntrTrab': ['MAQ_A', 'MAQ_B', 'MAQ_C'],
        'RCtrP': ['001', '002', '003']
    }
    pd.DataFrame(resp_data).to_excel(os.path.join(base_dir, "control_base", "Responsavel.xlsx"), index=False)
    
    # configuraveis.txt
    with open(os.path.join(base_dir, "control_base", "configuraveis.txt"), "w") as f:
        f.write("Material\nMAT_CONFIG_1\nMAT_CONFIG_2\n")

    # 8. Mock machine_load/MAPL_t.xlsx
    mapl_data = {
        'Grupo listas tarefas': [1001, 1002, 1003],
        'Material': ['MAT_101', 'MAT_102', 'MAT_103']
    }
    pd.DataFrame(mapl_data).to_excel(os.path.join(base_dir, "machine_load", "MAPL_t.xlsx"), index=False)

    # 9. Mock Carteira_Pedidos/Carteira Completa.xlsx
    carteira_data = {
        'Obra': ['OBRA_001', 'OBRA_002'],
        'Data Mapa': [d.strftime("%Y-%m-%d") for d in future_date_list[:2]],
        'Semana Planejada SAP': ['28/2026', '29/2026']
    }
    pd.DataFrame(carteira_data).to_excel(os.path.join(base_dir, "Carteira_Pedidos", "Carteira Completa.xlsx"), index=False)

    print("All mock data successfully created under the './data/' folder.")

if __name__ == "__main__":
    generate_mock_data()
