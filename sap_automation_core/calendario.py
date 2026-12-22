import pandas as pd
import numpy as np
from datetime import datetime, date, timedelta

class Calendario:
    def __init__(self):
        # Generate generic business days (dias úteis) for the mock calendar
        # Typically covers from 2 years in the past to 1 year in the future
        hoje = datetime.today()
        inicio = hoje - timedelta(days=730)
        fim = hoje + timedelta(days=365)
        
        datas = pd.date_range(start=inicio, end=fim)
        # Filter out weekends (Monday=0, ..., Friday=4, Saturday=5, Sunday=6)
        dias_uteis_series = datas[datas.dayofweek < 5]
        
        # We need a DataFrame with a "Data" column containing date objects (or datetime.date)
        # to match original code structure: df_calendar["Data"]
        self.dias_uteis = pd.DataFrame({"Data": [d.date() for d in dias_uteis_series]})

    def diferenca_dias_uteis(self, data_init, data_fim) -> int:
        """
        Calculates the difference in business days between two dates.
        """
        # Convert inputs to pandas Timestamps, then to datetime.date
        d_init = pd.to_datetime(data_init).date()
        d_fim = pd.to_datetime(data_fim).date()
        
        # Determine order and compute working days using numpy
        if d_init > d_fim:
            # Negative difference
            return -int(np.busday_count(d_fim, d_init))
        else:
            return int(np.busday_count(d_init, d_fim))
