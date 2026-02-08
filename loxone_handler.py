# loxone_handler.py
import os
import requests
from ftplib import FTP
from tkinter import messagebox
from config_manager import CONFIG

def vider_log_miniserver():
    ftp_host = CONFIG["LOXONE"]["FTP_HOST"]
    ftp_user = CONFIG["LOXONE"]["FTP_USER"]
    ftp_pass = CONFIG["LOXONE"]["FTP_PASS"]
    fichiers_logs = CONFIG["LOXONE"]["LOG_FILES_TO_CLEAR"]
    fichier_temp = "empty.log"

    with open(fichier_temp, "w") as f:
        pass

    try:
        with FTP(ftp_host) as ftp:
            ftp.login(ftp_user, ftp_pass)
            for log_file in fichiers_logs:
                with open(fichier_temp, "rb") as f:
                    ftp.storbinary(f"STOR {log_file}", f)
    except Exception as e:
        print(f"Erreur FTP lors du vidage du log : {e}")
        # On peut aussi montrer une erreur à l'utilisateur
        messagebox.showerror("Erreur FTP", f"La communication FTP avec le Miniserver a échoué :\n{e}")
    finally:
        if os.path.exists(fichier_temp):
            os.remove(fichier_temp)

def download_compteur_log(url, parent):
    try:
        r = requests.get(url, timeout=10)
        if r.status_code == 401:
            user = CONFIG["LOXONE"]["HTTP_USER"]
            pwd = CONFIG["LOXONE"]["HTTP_PASS"]
            parent.log("Authentification requise, utilisation des identifiants enregistrés...")
            r = requests.get(url, auth=(user, pwd), timeout=10)
        r.raise_for_status()
        return r.content.decode("utf-8", errors="replace")
    except requests.exceptions.HTTPError as e:
        if e.response.status_code == 401:
            messagebox.showerror("Erreur d'Authentification", "Les identifiants HTTP sont incorrects. Accès refusé.", parent=parent)
        else:
            messagebox.showerror("Erreur HTTP", f"Erreur d'accès au compteur :\n{e}", parent=parent)
        return ""
    except Exception as e:
        messagebox.showerror("Erreur Réseau", f"Erreur d'accès au compteur :\n{e}", parent=parent)
        return ""

def get_log_content(source, parent):
    if source.startswith("http"):
        return download_compteur_log(source, parent)
    elif os.path.exists(source):
        try:
            with open(source, 'r', encoding='utf-8') as f:
                return f.read()
        except Exception as e:
            messagebox.showerror("Erreur Fichier", f"Impossible de lire le fichier log local :\n{e}", parent=parent)
            return ""
    else:
        messagebox.showwarning("Source Invalide", f"La source '{source}' n'est ni une URL valide, ni un fichier existant.", parent=parent)
        return ""

def trigger_generate_counters(url, parent=None, timeout=5):
    try:
        if not url:
            messagebox.showerror("Loxone", "URL de génération des compteurs non configurée.", parent=parent); return False
        import requests
        r = requests.get(url, timeout=timeout)
        if 200 <= r.status_code < 300:
            messagebox.showinfo("Loxone", "Génération des compteurs: OK", parent=parent); return True
        else:
            messagebox.showerror("Loxone", f"Echec (HTTP {r.status_code})", parent=parent); return False
    except Exception as e:
        messagebox.showerror("Loxone", f"Erreur: {e}", parent=parent); return False
