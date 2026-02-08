# app_utils.py
import os
import sys
import subprocess
from tkinter import messagebox

# Importation nécessaire pour lire le registre Windows
if sys.platform == "win32":
    import winreg

def get_outlook_path():
    """
    Récupère le chemin complet de OUTLOOK.EXE depuis le registre Windows.
    Retourne None si non trouvé.
    """
    if sys.platform != "win32":
        return None
    try:
        # La clé de registre contient le chemin d'accès à l'application
        key_path = r"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\OUTLOOK.EXE"
        with winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE, key_path) as key:
            # La valeur par défaut de cette clé est le chemin de l'exécutable
            return winreg.QueryValue(key, None)
    except FileNotFoundError:
        # Tente de trouver dans HKEY_CURRENT_USER si non trouvé dans HKEY_LOCAL_MACHINE
        try:
            key_path = r"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\OUTLOOK.EXE"
            with winreg.OpenKey(winreg.HKEY_CURRENT_USER, key_path) as key:
                return winreg.QueryValue(key, None)
        except FileNotFoundError:
            return None
    except Exception:
        return None

def ensure_dir(d):
    os.makedirs(d, exist_ok=True)

def arrondi_5_centimes(val):
    return round(val * 20) / 20.0

def format_periode_lisible(periode_yyyymm):
    if not isinstance(periode_yyyymm, str) or len(periode_yyyymm) != 7:
        return periode_yyyymm
    try:
        year, month_num = periode_yyyymm.split('-')
        mois = {
            "01": "janvier", "02": "février", "03": "mars", "04": "avril", 
            "05": "mai", "06": "juin", "07": "juillet", "08": "août", 
            "09": "septembre", "10": "octobre", "11": "novembre", "12": "décembre"
        }.get(month_num, "")
        return f"{mois} {year}"
    except Exception:
        return periode_yyyymm

def open_path(path):
    """Ouvre un fichier ou un dossier avec l'application par défaut du système."""
    try:
        if not os.path.exists(path):
            messagebox.showwarning("Chemin inexistant", f"Le chemin '{path}' n'a pas été trouvé.")
            return
        if sys.platform == "win32":
            os.startfile(os.path.realpath(path))
        elif sys.platform == "darwin":
            subprocess.call(["open", path])
        else:
            subprocess.call(["xdg-open", path])
    except Exception as e:
        messagebox.showerror("Erreur d'ouverture", f"Impossible d'ouvrir le chemin '{path}':\n{e}")