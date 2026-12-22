import os
import subprocess
import sys

def fecha_excel():
    """
    Terminates any running Excel processes to avoid file locks.
    """
    print("Closing active Excel instances...")
    if sys.platform.startswith("win"):
        try:
            subprocess.run(["taskkill", "/f", "/im", "excel.exe"], 
                           stdout=subprocess.DEVNULL, 
                           stderr=subprocess.DEVNULL)
        except Exception:
            pass
    else:
        # macOS or Linux
        try:
            subprocess.run(["pkill", "-f", "Excel"], 
                           stdout=subprocess.DEVNULL, 
                           stderr=subprocess.DEVNULL)
        except Exception:
            pass

def fecha_processo(nome_processo):
    """
    Terminates a process by name.
    """
    print(f"Closing process {nome_processo}...")
    if sys.platform.startswith("win"):
        try:
            subprocess.run(["taskkill", "/f", "/im", nome_processo], 
                           stdout=subprocess.DEVNULL, 
                           stderr=subprocess.DEVNULL)
        except Exception:
            pass
    else:
        try:
            # Extract name without extension for Unix/macOS
            name = nome_processo.replace(".exe", "")
            subprocess.run(["pkill", "-f", name], 
                           stdout=subprocess.DEVNULL, 
                           stderr=subprocess.DEVNULL)
        except Exception:
            pass
