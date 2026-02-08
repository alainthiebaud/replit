# data_processing.py
import re
import pandas as pd
from PyPDF2 import PdfReader
from tkinter import messagebox
from config_manager import CONFIG
from app_utils import arrondi_5_centimes

def _extract_val_ct(line):
    val = re.findall(r"([0-9]+[.,][0-9]{2}) ct\.", line)
    return float(val[-1].replace(",", ".")) if val else 0.0

def _extract_val_chf(line):
    val = re.findall(r"([0-9]+[.,][0-9]{2})", line)
    return float(val[-1].replace(",", ".")) if val else 0.0

def extract_tarifs_from_pdf(pdf_path, app):
    tarifs = {'HP_energie': 0, 'HC_energie': 0, 'HP_acheminement': 0, 'HC_acheminement': 0, 'Swissgrid': 0, 'Abonnement mensuel': 0, 'periode': '', 'eau_finance_fixe': 0, 'eau_consommation': 0, 'eau_taxe_epuration': 0, 'eau_m3': 0, 'total_electricite': 0, 'total_eau': 0}
    for key in CONFIG["TAXES_ET_FRAIS"]: tarifs[key] = 0
    mode = ""
    try:
        reader = PdfReader(pdf_path)
        lines = [l for page in reader.pages if page.extract_text() for l in page.extract_text().splitlines()]
        for l in lines:
            l = l.strip()
            m = re.search(r"Période *: *Du .* au (.*)", l)
            if not tarifs.get('periode') and m:
                date_str = m.group(1).strip()
                try:
                    day, month_str, year = date_str.replace("1er", "1").split(" ")
                    mois_num = {"janvier": "01", "février": "02", "mars": "03", "avril": "04", "mai": "05", "juin": "06", "juillet": "07", "août": "08", "septembre": "09", "octobre": "10", "novembre": "11", "décembre": "12"}.get(month_str.lower(), "00")
                    tarifs['periode'] = f"{year}-{mois_num}"
                except ValueError: continue
            if l.startswith("Total Electricité"): tarifs['total_electricite'] = _extract_val_chf(l)
            if l.startswith("Total Eau"): tarifs['total_eau'] = _extract_val_chf(l)
            if l.startswith("Energie"): mode = "energie"
            if l.startswith("Acheminement"): mode = "acheminement"
            if l.startswith("Prest. collectivités publiques"): mode = "taxes"
            if l == 'Eau' and mode != 'eau': mode = "eau"
            if mode in ["energie", "acheminement", "taxes"]:
                if mode == "energie":
                    if "Heures pleines" in l: tarifs['HP_energie'] = _extract_val_ct(l) / 100
                    if "Heures creuses" in l: tarifs['HC_energie'] = _extract_val_ct(l) / 100
                elif mode == "acheminement":
                    if "Heures pleines" in l: tarifs['HP_acheminement'] = _extract_val_ct(l) / 100
                    if "Heures creuses" in l: tarifs['HC_acheminement'] = _extract_val_ct(l) / 100
                elif mode == "taxes":
                    for key in CONFIG["TAXES_ET_FRAIS"]:
                        if l.startswith(key): tarifs[key] = _extract_val_ct(l) / 100
                if "Services système Swissgrid" in l: tarifs['Swissgrid'] = _extract_val_ct(l) / 100
                if l.startswith("Abonnement"):
                    val = re.findall(r"([0-9]+[.,][0-9]{2}) CHF", l)
                    if val: tarifs['Abonnement mensuel'] = float(val[-1].replace(",", "."))
            if mode == "eau":
                if "Finance mensuelle fixe" in l: tarifs['eau_finance_fixe'] = _extract_val_chf(l)
                if l.startswith("Consommation"):
                    tarifs['eau_consommation'] = _extract_val_chf(l)
                    m3_match = re.search(r"m3\s*([\d']+)$", l)
                    if m3_match: tarifs['eau_m3'] = int(m3_match.group(1).replace("'", ""))
                if "Taxe épuration eaux usées" in l: tarifs['eau_taxe_epuration'] = _extract_val_chf(l)
        if tarifs['HP_energie'] == 0: messagebox.showwarning("Extraction PDF", "Le tarif 'HP Energie' n'a pas pu être extrait.", parent=app)
    except Exception as e: messagebox.showerror("Erreur PDF", f"Impossible de lire le fichier PDF :\n{e}", parent=app)
    return tarifs

def parse_compteur_log(content):
    rows = []
    for l in content.splitlines():
        l = l.replace('\ufeff', '').replace('ï»¿', '').strip()
        if not l: continue
        c = l.split(";")
        if len(c) >= 7:
            try: rows.append({"Date": c[0].strip(), "Appartement": c[2].strip(), "HP": float(c[3].replace(",", ".")), "HC": float(c[4].replace(",", ".")), "Solaire": float(c[5].replace(",", ".")), "Total": float(c[6].replace(",", "."))})
            except (ValueError, IndexError) as e: print(f"Ligne de log ignorée (format incorrect) : {l} | Erreur: {e}")
    return rows

def parse_eau_chauffage_log(content):
    rows = []
    for l in content.splitlines():
        l = l.replace('\ufeff', '').replace('ï»¿', '').strip()
        if not l:
            continue
        c = l.split(";")
        try:
            rows.append({
                "Appartement": c[2].strip(),
                "Eau Froide (m3)": float(c[3].replace(",", ".")),
                "Eau Chaude (m3)": float(c[4].replace(",", ".")),
                "Chauffage (kWh)": float(c[5].replace(",", ".")),
                "Climatisation (kWh)": float(c[6].replace(",", ".")) if len(c) >= 7 else 0.0
            })
        except (ValueError, IndexError):
            pass
    return rows

def load_locataires_xlsx(path):
    try:
        df = pd.read_excel(path)
        adresse_immeuble = f"{CONFIG['EXPEDITEUR_ADRESSE']}, {CONFIG['EXPEDITEUR_CODE_POSTAL']} {CONFIG['EXPEDITEUR_VILLE']}"
        return [{"Appartement": row.get("Appartement", ""), "Nom": row.get("Nom", ""), "Prénom": row.get("Prénom", ""), "Adresse": adresse_immeuble, "Email": row.get("email", "N/A")} for _, row in df.iterrows()]
    except Exception as e: messagebox.showerror("Erreur Excel", f"Impossible de lire le fichier des locataires :\n{e}"); return []

def calcule_prix_total_kwh(tarifs):
    total_hp = tarifs['HP_energie'] + tarifs['HP_acheminement'] + tarifs['Swissgrid']
    total_hc = tarifs['HC_energie'] + tarifs['HC_acheminement'] + tarifs['Swissgrid']
    for k in CONFIG["TAXES_ET_FRAIS"]:
        total_hp += tarifs.get(k, 0); total_hc += tarifs.get(k, 0)
    return {'Prix total HP': total_hp, 'Prix total HC': total_hc, 'Prix solaire': round(total_hp * CONFIG["PRIX_SOLAIRE_FACTEUR"], 4)}

def calculate_all_invoices(tarifs, compteurs, locataires, log_callback, clim_map=None, prix_clim_kwh=None):
    resultats = []
    prix = calcule_prix_total_kwh(tarifs)
    locataires_map = {loc.get('Appartement'): loc for loc in locataires if loc.get('Appartement')}

    appartements_facturables = [l for l in locataires if l.get('Appartement') and "PAC" not in l.get('Appartement','') and "Comm" not in l.get('Appartement','')]
    nb_appartements = len(appartements_facturables) or 1
    abonnement_total = tarifs.get("Abonnement mensuel", 0.0)
    abonnement_par_appart = arrondi_5_centimes(abonnement_total / nb_appartements) if nb_appartements else 0.0
    try: log_callback(f"Abonnement total: {abonnement_total:.2f} CHF / {nb_appartements} appartements = {abonnement_par_appart:.2f} CHF par appartement.")
    except Exception: pass

    prix_clim = float(prix_clim_kwh or 0.0)

    for l in compteurs:
        app = l.get('Appartement')
        hp = float(l.get('HP', 0.0) or 0.0)
        hc = float(l.get('HC', 0.0) or 0.0)
        sol = float(l.get('Solaire', 0.0) or 0.0)

        montant_hp = arrondi_5_centimes(hp * prix['Prix total HP'])
        montant_hc = arrondi_5_centimes(hc * prix['Prix total HC'])
        montant_sol = arrondi_5_centimes(sol * prix['Prix solaire'])

        ab = abonnement_par_appart if app in [a['Appartement'] for a in appartements_facturables] else 0.0

        ckwh = float((clim_map or {}).get(app, 0.0) or 0.0)
        montant_clim = arrondi_5_centimes(ckwh * prix_clim)

        total_calcule = montant_hp + montant_hc + montant_sol + ab  # SANS clim

        loc_info = locataires_map.get(app, {})
        resultats.append({
            "Appartement": app,
            "Nom": loc_info.get('Nom'), "Prénom": loc_info.get('Prénom'),
            "Adresse": loc_info.get('Adresse'),
            "HP_kwh": hp, "HC_kwh": hc, "Solaire_kwh": sol,
            "Prix_HP": prix['Prix total HP'], "Prix_HC": prix['Prix total HC'], "Prix_Solaire": prix['Prix solaire'],
            "Montant_HP": montant_hp, "Montant_HC": montant_hc, "Montant_Solaire": montant_sol,
            "Clim_kWh": ckwh, "Prix_Clim": prix_clim, "Montant_Clim": montant_clim,
            "Abonnement": ab, "Total": total_calcule
        })
    return resultats
def aggregate_clim_by_appart(eau_chauffage_rows):
    clim = {}
    for row in eau_chauffage_rows or []:
        app = row.get("Appartement")
        if not app: continue
        try: ckwh = float(row.get("Climatisation (kWh)", 0.0))
        except Exception: ckwh = 0.0
        clim[app] = ckwh
    return clim
