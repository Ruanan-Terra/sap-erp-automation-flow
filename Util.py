import pandas as pd
import numpy as np
import os
from datetime import datetime, date, timedelta
import warnings
from calendar import monthrange
from typing import List, Tuple
from pathlib import Path

warnings.filterwarnings("ignore")

class UtilidadesHoraFabrica:
    
    def __init__(self):
        pass

    def agrupa_arquivos(self, path_arquivos: str, type_file: str = 'parquet') -> pd.DataFrame:
        """
        Function to group files from a directory into a single DataFrame.

        Parameters:
            path_arquivos (str): The path to the directory where the files are located.
            type_file (str): The type of file to be read. Can be:
                - 'excel': for .xlsx files.
                - 'parquet': for .parquet files.
                Default is 'parquet'.

        Returns:
            pd.DataFrame: A DataFrame containing the combined data of all files read.

        Rules:
            - Only files with the specified extension will be read.
            - Subdirectories in the specified path will be ignored.
            - Files are concatenated vertically, creating a single DataFrame.
            - The final index is reset to be continuous.

        Usage example:
            df_final = agrupa_arquivos("path/to/files", type_file="excel")
        """

        if type_file == 'excel':
            leitor = pd.read_excel
            extensao = '*.xlsx'
        elif type_file == 'parquet':
            leitor = pd.read_parquet
            extensao = '*.parquet'
        else:
            raise ValueError("The argument 'type_file' must be 'excel' or 'parquet'.")

        diretorio = Path(path_arquivos)

        lista_base = []
        
        for arquivo in list(diretorio.glob(extensao)):
            df = leitor(arquivo)
            lista_base.append(df)
        
        new_df = pd.DataFrame()
        if lista_base:
            new_df = pd.concat(lista_base, ignore_index = True)
    
        return new_df

    def gera_arquivos(self, df: pd.DataFrame, date_col: str, path_saida: str, agrupamento: str = "%m", type_file: str = ".parquet"):
        """
        Generates individual files based on a date grouping.

        Parameters:
            df (pd.DataFrame): The input DataFrame containing the data.
            date_col (str): The name of the column containing the dates.
            path_saida (str): The path to the directory where the files will be saved.
            agrupamento (str): The date grouping format (default: '%m').
                            Examples:
                            - '%m' to group by month.
                            - '%Y-%m' for year and month.
                            - '%Y' to group by year.
            type_file (str): The output file format (default: '.parquet').

        Returns:
            None
        """
        if date_col not in df.columns:
            raise ValueError(f"Column '{date_col}' was not found in the DataFrame.")
        
        if not os.path.exists(path_saida):
            os.makedirs(path_saida)

        # Create temporary column for grouping
        df["temp"] = pd.to_datetime(df[date_col], errors="coerce")
        if df["temp"].isna().any():
            raise ValueError(f"Some values in column '{date_col}' could not be converted to dates.")
        
        df["group_key"] = df["temp"].dt.strftime(agrupamento)

        # Generate grouped files
        for group, df_group in df.groupby("group_key"):
            del df_group["temp"]
            del df_group["group_key"]
            file_name = f"{group}{type_file}"
            file_path = os.path.join(path_saida, file_name)
            if type_file == ".parquet":
                df_group.to_parquet(file_path, index=False)
            elif type_file == ".csv":
                df_group.to_csv(file_path, index=False)
            else:
                raise ValueError("Unsupported file format. Use '.parquet' or '.csv'.")

        # Remove temporary columns from the original DataFrame
        df.drop(columns=["temp", "group_key"], inplace=True)

    def range_datas(self, base_date: date = None, meses_atras: int = 5, meses_frente: int = 1) -> Tuple[date, date]:
        """
        Calculates the first day of the month in the past and the last day of the month in the future based on a reference date.

        Parameters:
            meses_atras (int): Number of months to go back from the base date. Default: 5.
            meses_frente (int): Number of months to go forward from the base date. Default: 1.
            base_date (date): Base date for calculation. If not provided, uses the current date. Default: None.

        Returns:
            Tuple[date, date]: A tuple containing:
                            - The first day of the month in the past.
                            - The last day of the month in the future.
        """
        # Base date for calculations
        data_base = base_date or date.today()

        # Go back to the correct month
        primeiro_dia_passado = data_base.replace(day=1)
        for _ in range(meses_atras):
            primeiro_dia_passado = (primeiro_dia_passado - timedelta(days=1)).replace(day=1)

        # Advance to the correct month
        ultimo_dia_futuro = data_base.replace(day=1)
        for _ in range(meses_frente):
            dias_no_mes = monthrange(ultimo_dia_futuro.year, ultimo_dia_futuro.month)[1]
            ultimo_dia_futuro = (ultimo_dia_futuro + timedelta(days=dias_no_mes)).replace(day=1)
        ultimo_dia_futuro = ultimo_dia_futuro.replace(day=monthrange(ultimo_dia_futuro.year, ultimo_dia_futuro.month)[1])

        return primeiro_dia_passado, ultimo_dia_futuro

    def get_most_recent_file(self, folder_path: str) -> str:
        # Lists all files in the given directory
        files = [os.path.join(folder_path, f) for f in os.listdir(folder_path) if os.path.isfile(os.path.join(folder_path, f))]
        
        # Returns the most recent file based on modification date
        if files:
            most_recent_file = max(files, key=os.path.getmtime)
            return most_recent_file
        else:
            return "No files found in the directory."

    def transformar_data_fiscal(self, data):
        """
        Transforms a date into a fiscal format in the pattern "Year_FiscalMonth".
        
        Parameters:
        - data: The input date, in 'YYYY-MM-DD' format or as a datetime object.
        
        Returns:
        - A string in the format "Year_FiscalMonth" or NaN if the date is invalid.
        """
        # Check if the value is NaN or invalid
        if not data or pd.isna(data):
            return np.nan

        try:
            # Convert to datetime, if necessary
            data = pd.to_datetime(data, format="%Y-%m-%d", errors='coerce')
        except Exception:
            # Return NaN in case of error during conversion
            return np.nan

        # Check if conversion was successful
        if pd.isna(data):
            return np.nan

        # Define month and year of the date
        mes = data.month
        ano = data.year

        # Fiscal month mapping
        meses_fiscais = {
            10: "01", 11: "02", 12: "03",  # Last months of the previous fiscal year
            1: "04", 2: "05", 3: "06",     # First quarter of the fiscal year
            4: "07", 5: "08", 6: "09",     # Second quarter of the fiscal year
            7: "10", 8: "11", 9: "12"      # Third quarter of the fiscal year
        }

        # Calculate fiscal year
        ano_fiscal = ano + 1 if mes >= 10 else ano

        # Return format "Year_FiscalMonth"
        mes_fiscal = meses_fiscais.get(mes)
        return f"{ano_fiscal}_{mes_fiscal}"