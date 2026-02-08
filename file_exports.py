# file_exports.py
# Ce module contient toutes les fonctions pour créer des fichiers (PDF, Excel, EML).

import os
import re
import json
import sys
import time
from datetime import datetime
import pandas as pd
import segno
from reportlab.lib.pagesizes import A4
from reportlab.pdfgen import canvas
from reportlab.lib.utils import ImageReader
from openpyxl import load_workbook, Workbook
from openpyxl.chart import LineChart, BarChart, Reference
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.base import MIMEBase
from email import encoders
from PIL import Image
from io import BytesIO

# Imports des modules internes de l'application
from config_manager import CONFIG, ASSETS_DIR
from app_utils import ensure_dir, format_periode_lisible

try:
    import win32com.client as win32
    import pythoncom
    PYWIN32_AVAILABLE = True
except ImportError:
    win32 = None
    pythoncom = None
    PYWIN32_AVAILABLE = False

def get_compressed_image(image_path):
    """Ouvre une image, la convertit en JPEG compressé en mémoire et la retourne."""
    try:
        img = Image.open(image_path)
        if img.mode == 'RGBA': img = img.convert('RGB')
        buffer = BytesIO()
        img.save(buffer, format='JPEG', quality=85)
        buffer.seek(0)
        return ImageReader(buffer)
    except Exception as e:
        print(f"Avertissement: Impossible de compresser l'image {image_path}: {e}")
        return image_path

def create_outlook_draft(drafts_folder, target_account, recipient, subject, body, attachments, app):
    """
    Crée un e-mail et le sauvegarde directement dans le dossier Brouillons spécifié.
    """
    if not drafts_folder or not target_account:
        raise ValueError("Le dossier Brouillons ou le compte Outlook n'a pas été fourni.")

    try:
        # Crée l'e-mail directement dans le bon dossier
        mail = drafts_folder.Items.Add('IPM.Note')
        
        # Assigne explicitement le compte pour l'envoi
        mail.SendUsingAccount = target_account

        mail.To = recipient
        mail.Subject = subject
        mail.Body = body
        
        for file_path in attachments:
            if os.path.exists(file_path):
                mail.Attachments.Add(os.path.abspath(file_path))
            else:
                app.log(f"Avertissement: Pièce jointe non trouvée : {file_path}")
        
        # Sauvegarde silencieuse dans le dossier Brouillons
        mail.Save()
        
    except Exception as e:
        app.log(f"ERREUR: Impossible de sauvegarder le brouillon pour {recipient}. {e}")

def create_eml_file(recipient, subject, body, attachments, out_path):
    msg = MIMEMultipart(); msg['To'] = recipient; msg['Subject'] = subject; msg.attach(MIMEText(body, 'plain'))
    for file_path in attachments:
        if not os.path.exists(file_path): print(f"Avertissement: Pièce jointe non trouvée: {file_path}"); continue
        with open(file_path, 'rb') as attachment: part = MIMEBase('application', 'octet-stream'); part.set_payload(attachment.read())
        encoders.encode_base64(part); part.add_header('Content-Disposition', f"attachment; filename= {os.path.basename(file_path)}"); msg.attach(part)
    with open(out_path, 'w', encoding='utf-8') as f: f.write(msg.as_string())


def export_facture_pdf(outdir, periode, locataire, detail, tarifs):
    ensure_dir(outdir)
    nom_pdf = os.path.join(outdir, f"Facture_{locataire['Appartement']}_{periode}.pdf")
    c = canvas.Canvas(nom_pdf, pagesize=A4)
    w, h = A4
    
    logo_path = os.path.join(ASSETS_DIR, CONFIG["LOGO_PATH"])
    if os.path.exists(logo_path):
        c.drawImage(get_compressed_image(logo_path), 40, h - 80, width=60, height=40)
    
    c.setFont("Helvetica", 10)
    c.drawString(120, h - 60, CONFIG["EXPEDITEUR_NOM"])
    c.drawString(120, h - 75, f"{CONFIG['EXPEDITEUR_ADRESSE']}, {CONFIG['EXPEDITEUR_CODE_POSTAL']} {CONFIG['EXPEDITEUR_VILLE']}")
    
    c.setFont("Helvetica-Bold", 13)
    c.drawString(w / 2 - 90, h - 90, "Facture électricité mensuelle")
    c.setFont("Helvetica", 10)
    c.drawString(40, h - 120, f"Facturé à : {locataire.get('Nom', '')} {locataire.get('Prénom', '')}")
    c.drawString(40, h - 135, f"Adresse : {locataire.get('Adresse', '')}")
    c.drawString(40, h - 150, f"Appartement : {locataire.get('Appartement', '')}")
    c.drawString(350, h - 120, f"Période de facturation : {format_periode_lisible(periode)}")
    
    y = h - 180
    c.setFont("Helvetica-Bold", 11)
    c.drawString(40, y, "Détail de la facturation")
    y -= 20
    data = [
        ["Type", "Consommation (kWh)", "Prix/kWh (CHF)", "Montant (CHF)"],
        ["Heures Pleines (HP)", f"{detail['HP_kwh']:.2f}", f"{detail['Prix_HP']:.4f}", f"{detail['Montant_HP']:.2f}"],
        ["Heures Creuses (HC)", f"{detail['HC_kwh']:.2f}", f"{detail['Prix_HC']:.4f}", f"{detail['Montant_HC']:.2f}"],
        ["Énergie Solaire", f"{detail['Solaire_kwh']:.2f}", f"{detail['Prix_Solaire']:.4f}", f"{detail['Montant_Solaire']:.2f}"],
        ["Abonnement", "", "", f"{detail['Abonnement']:.2f}"]
    ]
    col_widths = [100, 100, 85, 95]
    x_positions = [40, 140, 240, 325]
    c.setFont("Helvetica-Bold", 10)
    c.line(40, y + 14, x_positions[-1] + col_widths[-1] - 15, y + 14)
    c.line(40, y - 1, x_positions[-1] + col_widths[-1] - 15, y - 1)
    for i, header in enumerate(data[0]):
        if i == 0: c.drawString(x_positions[i] + 2, y, header)
        else: c.drawRightString(x_positions[i] + col_widths[i] - (25 if i == 3 else 10), y, header)
    c.setFont("Helvetica", 10)
    y -= 16
    for row in data[1:]:
        for i, cell in enumerate(row):
            if i == 0: c.drawString(x_positions[i] + 2, y, cell)
            else: c.drawRightString(x_positions[i] + col_widths[i] - (25 if i == 3 else 10), y, cell)
        y -= 16
    y -= 2
    c.setFont("Helvetica-Bold", 11)
    c.line(40, y + 14, x_positions[-1] + col_widths[-1] - 15, y + 14)
    c.line(40, y - 2, x_positions[-1] + col_widths[-1] - 15, y - 2)
    c.drawString(42, y, "TOTAL À PAYER (CHF)")
    c.drawRightString(x_positions[3] + col_widths[3] - 25, y, f"{detail['Total']:.2f}")
    y -= 35
    c.setFont("Helvetica-Bold", 10)
    c.drawString(40, y, "Détail des tarifs (CHF/kWh):")
    c.setFont("Helvetica", 9)
    y -= 15
    items = [
        ("HP énergie", tarifs.get("HP_energie", 0)), ("HC énergie", tarifs.get("HC_energie", 0)),
        ("HP acheminement", tarifs.get("HP_acheminement", 0)), ("HC acheminement", tarifs.get("HC_acheminement", 0)),
        ("Swissgrid", tarifs.get("Swissgrid", 0))
    ]
    items.extend([(key, tarifs.get(key, 0)) for key in CONFIG["TAXES_ET_FRAIS"]])
    col1_x, col2_x = 42, 280
    for i, (label, value) in enumerate(items):
        current_x = col1_x if i % 2 == 0 else col2_x
        c.drawString(current_x, y, f"{label}: {value:.4f}")
        if i % 2 != 0: y -= 13
    y -= 15
    c.setFont("Helvetica-Bold", 9)
    c.drawString(42, y, f"Abonnement mensuel total : {tarifs.get('Abonnement mensuel',0):.2f} CHF")
    c.setFont("Helvetica-Oblique", 8)
    c.drawString(40, 40, f"Merci de votre paiement. Contact: {CONFIG['EXPEDITEUR_NOM']} - {CONFIG['EXPEDITEUR_ADRESSE']}, {CONFIG['EXPEDITEUR_CODE_POSTAL']} {CONFIG['EXPEDITEUR_VILLE']}")
    
    c.save()
    return nom_pdf

def export_quarterly_invoice_pdf(outdir, locataire, details, total, periode_str_machine, periode_str_lisible, app):
    ensure_dir(outdir)
    nom_pdf = os.path.join(outdir, f"Facture_{locataire['Appartement']}_{periode_str_machine}.pdf")
    c = canvas.Canvas(nom_pdf, pagesize=A4)
    w, h = A4

    logo_path = os.path.join(ASSETS_DIR, CONFIG["LOGO_PATH"])
    if os.path.exists(logo_path):
        c.drawImage(get_compressed_image(logo_path), 40, h - 80, width=60, height=40)
        
    c.setFont("Helvetica", 10)
    c.drawString(120, h - 60, CONFIG["EXPEDITEUR_NOM"])
    c.drawString(120, h - 75, f"{CONFIG['EXPEDITEUR_ADRESSE']}, {CONFIG['EXPEDITEUR_CODE_POSTAL']} {CONFIG['EXPEDITEUR_VILLE']}")
    
    c.setFont("Helvetica-Bold", 13)
    c.drawString(w / 2 - 120, h - 90, "Facture d'électricité - Décompte groupé")
    c.setFont("Helvetica", 10)
    c.drawString(40, h - 120, f"Facturé à : {locataire['Nom']} {locataire['Prénom']}")
    c.drawString(40, h - 135, f"Adresse : {locataire['Adresse']}")
    c.drawString(40, h - 150, f"Appartement : {locataire['Appartement']}")
    c.drawString(350, h - 120, f"Période : {periode_str_lisible}")
    
    y = h - 180
    c.setFont("Helvetica-Bold", 11)
    c.drawString(40, y, "Récapitulatif des décomptes mensuels")
    y -= 20
    c.setFont("Helvetica-Bold", 10)
    c.drawString(42, y, "Mois")
    c.drawRightString(390, y, "Montant (CHF)")
    c.line(40, y - 2, 410, y - 2)
    y -= 15
    c.setFont("Helvetica", 10)
    for detail in details:
        c.drawString(42, y, f"Décompte pour {format_periode_lisible(detail['periode'])}")
        c.drawRightString(390, y, f"{detail['total']:.2f}")
        y -= 15
    y -= 5
    c.setFont("Helvetica-Bold", 11)
    c.line(40, y + 12, 410, y + 12)
    c.line(40, y - 2, 410, y - 2)
    c.drawString(42, y, "TOTAL À PAYER")
    c.drawRightString(390, y, f"{total:.2f}")
    
    try:
        qr_path = os.path.join(outdir, 'temp_qr.png')
        creditor = {'name': CONFIG['EXPEDITEUR_NOM'], 'street': CONFIG['EXPEDITEUR_ADRESSE'], 'postal_code': CONFIG['EXPEDITEUR_CODE_POSTAL'], 'city': CONFIG['EXPEDITEUR_VILLE']}
        debtor = None
        adresse_locataire = locataire.get('Adresse', '')
        match = re.match(r"^(.*?),?\s*(\d{4,5})\s+(.*)$", adresse_locataire.strip())
        if match:
            street, pcode, city = match.groups()
            debtor = {'name': f"{locataire.get('Nom','')} {locataire.get('Prénom','')}", 'street': street.strip(), 'postal_code': pcode.strip(), 'city': city.strip()}
        
        if debtor:
            payload_items = ['SPC', '0200', '1', CONFIG['IBAN'], 'K', creditor['name'], creditor['street'], '', creditor['postal_code'], creditor['city'], 'CH', '', '', '', '', '', '', '', f"{total:.2f}", 'CHF', 'K', debtor['name'], debtor['street'], '', debtor['postal_code'], debtor['city'], 'CH', 'NON', '', f"Facture électricité {periode_str_lisible}", 'EPD']
            payload = '\r\n'.join(payload_items)
            qr_code = segno.make(payload, error='h', micro=False)
            qr_code.save(qr_path, scale=5)
            c.drawImage(get_compressed_image(qr_path), 40, y - 200, width=180, height=180)
            c.setFont("Helvetica", 9)
            payment_info = ["Informations de paiement :", "IBAN : CH71 8080 8004 0187 6741 4", "Nom du destinataire : Edi et Alain Thiébaud", "Adresse : Rue d'Orbe 68, 1400 Yverdon-les-Bains", "IID (n° BC) : 80808", "SWIFT-BIC : RAIFCH22"]
            y_info = y - 100 
            for line in payment_info:
                c.drawString(250, y_info, line)
                y_info -= 12
            if os.path.exists(qr_path): os.remove(qr_path)
        else:
            error_msg = f"Erreur QR Code: Format d'adresse invalide pour '{adresse_locataire}'"
            app.log(f"ERREUR QR Code pour {locataire['Appartement']}: {error_msg}")
            c.drawString(40, y - 50, error_msg)
    except Exception as e:
        app.log(f"ERREUR QR Code pour {locataire['Appartement']}: {e}")
        c.drawString(40, y - 50, f"Erreur QR Code: {e}")

    c.save()
    return nom_pdf

def export_historique_excel(dir_annuel, periode, resultats):
    ensure_dir(dir_annuel)
    file = os.path.join(dir_annuel, f"Historique_factures_{periode.split('-')[0]}.xlsx")
    try:
        if os.path.exists(file) and not os.access(file, os.W_OK): raise PermissionError(f"Pas d'autorisation d'écriture pour {file}")
        all_data = [{'Période': periode, 'Appartement': loc['Appartement'], 'Nom': loc['Nom'], 'Prénom': loc['Prénom'], 'HP_kwh': loc['HP_kwh'], 'HC_kwh': loc['HC_kwh'], 'Solaire_kwh': loc['Solaire_kwh'], 'Prix_HP': loc['Prix_HP'], 'Prix_HC': loc['Prix_HC'], 'Prix_Solaire': loc['Prix_Solaire'], 'Montant_HP': loc['Montant_HP'], 'Montant_HC': loc['Montant_HC'], 'Montant_Solaire': loc['Montant_Solaire'], 'Abonnement': loc['Abonnement'], 'Total': loc['Total']} for loc in resultats if "PAC" not in loc.get('Appartement','') and "Comm" not in loc.get('Appartement','')]
        df_new = pd.DataFrame(all_data)
        if os.path.exists(file):
            with pd.ExcelWriter(file, engine='openpyxl', mode='a', if_sheet_exists='overlay') as writer:
                for _, row in df_new.iterrows():
                    sheet_name = f"{row['Nom']}_{row['Prénom']}".replace(" ","_")
                    try:
                        df_existing = pd.read_excel(file, sheet_name=sheet_name)
                        if periode not in df_existing['Période'].values: pd.concat([df_existing, row.to_frame().T], ignore_index=True).to_excel(writer, sheet_name=sheet_name, index=False)
                    except: row.to_frame().T.to_excel(writer, sheet_name=sheet_name, index=False)
        else:
            with pd.ExcelWriter(file, engine='openpyxl') as writer:
                for data in all_data: pd.DataFrame([data]).to_excel(writer, sheet_name=f"{data['Nom']}_{data['Prénom']}".replace(" ","_"), index=False)
    except PermissionError as e: raise e
    except Exception as e: raise Exception(f"Erreur lors de l'export historique: {e}")

def export_charges_annuelles_excel(app, dir_annuel, periode, resultats, eau_chauffage_data):
    ensure_dir(dir_annuel)
    file = os.path.join(dir_annuel, f"Charges_annuelles_{periode.split('-')[0]}.xlsx")
    try:
        if os.path.exists(file) and not os.access(file, os.W_OK):
            raise PermissionError(f"Pas d'autorisation d'écriture pour {file}")

        if os.path.exists(file):
            wb = load_workbook(file)
        else:
            wb = Workbook()
            if 'Sheet' in wb.sheetnames:
                del wb['Sheet']

        data_pac = next((r for r in resultats if "PAC" in r.get('Appartement','')), None)
        if data_pac:
            if 'PAC' not in wb.sheetnames:
                ws_pac = wb.create_sheet('PAC')
                ws_pac.append(['Période', 'HP_kwh', 'HC_kwh', 'Solaire_kwh', 'Montant_HP', 'Montant_HC', 'Montant_Solaire', 'Total'])
            else:
                ws_pac = wb['PAC']
            ws_pac.append([periode, data_pac['HP_kwh'], data_pac['HC_kwh'], data_pac['Solaire_kwh'], data_pac['Montant_HP'], data_pac['Montant_HC'], data_pac['Montant_Solaire'], data_pac['Total']])

        data_communs = next((r for r in resultats if "Comm" in r.get('Appartement','')), None)
        if data_communs:
            if 'Communs' not in wb.sheetnames:
                ws_comm = wb.create_sheet('Communs')
                ws_comm.append(['Période', 'HP_kwh', 'HC_kwh', 'Solaire_kwh', 'Montant_HP', 'Montant_HC', 'Montant_Solaire', 'Total'])
            else:
                ws_comm = wb['Communs']
            ws_comm.append([periode, data_communs['HP_kwh'], data_communs['HC_kwh'], data_communs['Solaire_kwh'], data_communs['Montant_HP'], data_communs['Montant_HC'], data_communs['Montant_Solaire'], data_communs['Total']])

        if eau_chauffage_data:
            df_eau_chauffage = pd.DataFrame(eau_chauffage_data)
            unique_apparts = sorted(df_eau_chauffage['Appartement'].unique())
            for key, sheet_name in [('Eau Froide (m3)', 'Eau Froide'), ('Eau Chaude (m3)', 'Eau Chaude'), ('Chauffage (kWh)', 'Chauffage'), ('Climatisation (kWh)', 'Refroidissement')]:
                if sheet_name not in wb.sheetnames:
                    ws = wb.create_sheet(sheet_name)
                    ws.append(['Période'] + unique_apparts)
                else:
                    ws = wb[sheet_name]
                new_row = [periode] + [df_eau_chauffage[df_eau_chauffage['Appartement'] == apt][key].values[0] for apt in unique_apparts]
                ws.append(new_row)

        if 'Frais Eau' not in wb.sheetnames:
            ws_eau = wb.create_sheet('Frais Eau')
            ws_eau.append(['Période', 'Finance mensuelle fixe (CHF)', 'Consommation (CHF)', 'Taxe épuration (CHF)', 'Total Eau (CHF)', 'Consommation (m3)'])
        else:
            ws_eau = wb['Frais Eau']
        ws_eau.append([periode, app.tarifs.get('eau_finance_fixe', 0), app.tarifs.get('eau_consommation', 0), app.tarifs.get('eau_taxe_epuration', 0), app.tarifs.get('total_eau', 0), app.tarifs.get('eau_m3', 0)])

        # Réordonner les feuilles (Refroidissement après Chauffage, Frais Eau en dernier)

        try:

            desired_order = ['PAC', 'Communs', 'Eau Froide', 'Eau Chaude', 'Chauffage', 'Refroidissement', 'Frais Eau']

            existing = {ws.title: ws for ws in wb.worksheets}

            wb._sheets = [existing[n] for n in desired_order if n in existing] + [ws for ws in wb.worksheets if ws.title not in desired_order]

        except Exception:

            pass


        wb.save(file)
        app.log(f"Fichier des charges annuelles mis à jour: {file}")
    except PermissionError as e:
        app.log(f"ERREUR de permission: {e}")
        raise e
    except Exception as e:
        app.log(f"ERREUR lors de l'export des charges annuelles: {e}")
        raise Exception(f"Erreur: {e}")

def export_si_data_excel(app, dir_annuel, periode, tarifs):
    ensure_dir(dir_annuel); file = os.path.join(dir_annuel, f"Donnees_SI_{periode.split('-')[0]}.xlsx")
    try:
        if os.path.exists(file) and not os.access(file, os.W_OK): raise PermissionError(f"Pas d'autorisation d'écriture pour {file}")
        data = {'Période': [periode], 'Total Electricité': [tarifs.get('total_electricite', 0)], 'Total Eau': [tarifs.get('total_eau', 0)], 'Abonnement mensuel': [tarifs.get('Abonnement mensuel', 0)], 'HP énergie': [tarifs.get('HP_energie', 0)], 'HC énergie': [tarifs.get('HC_energie', 0)], 'HP acheminement': [tarifs.get('HP_acheminement', 0)], 'HC acheminement': [tarifs.get('HC_acheminement', 0)], 'Swissgrid': [tarifs.get('Swissgrid', 0)], 'Finance fixe Eau': [tarifs.get('eau_finance_fixe', 0)], 'Consommation Eau': [tarifs.get('eau_consommation', 0)], 'Taxe épuration Eau': [tarifs.get('eau_taxe_epuration', 0)]}
        for taxe in CONFIG["TAXES_ET_FRAIS"]: data[taxe] = [tarifs.get(taxe, 0)]
        new_row_df = pd.DataFrame(data)
        if not os.path.exists(file):
            with pd.ExcelWriter(file, engine='openpyxl') as writer:
                new_row_df.to_excel(writer, sheet_name='Données', index=False); _create_si_charts(writer.book, new_row_df, file)
        else:
            wb = load_workbook(file); ws_data = wb['Données']
            if periode in [cell.value for cell in ws_data['A']][1:]: app.log(f"Données SI pour {periode} déjà existantes."); return
            ws_data.append(list(new_row_df.iloc[0])); _create_si_charts(wb, pd.read_excel(file, sheet_name='Données'), file); wb.save(file)
        app.log(f"Export des données SI et graphique mis à jour dans {file}")
    except PermissionError as e: app.log(f"ERREUR de permission: {e}"); raise e
    except Exception as e: app.log(f"ERREUR lors de l'export des données SI: {e}"); raise Exception(f"Erreur: {e}")

def _create_si_charts(wb, df, file_path):
    if 'Graphiques' in wb.sheetnames: del wb['Graphiques']
    ws_chart = wb.create_sheet(title='Graphiques')
    chart1 = LineChart(); chart1.title = "Évolution des charges principales"; chart1.y_axis.title = "Montant (CHF)"; chart1.x_axis.title = "Période"
    data = Reference(wb['Données'], min_col=2, min_row=1, max_col=4, max_row=df.shape[0]+1)
    categories = Reference(wb['Données'], min_col=1, min_row=2, max_row=df.shape[0]+1)
    chart1.add_data(data, titles_from_data=True); chart1.set_categories(categories); ws_chart.add_chart(chart1, "A1")
    if len(df) >= 1:
        chart2 = BarChart(); chart2.title = "Répartition des taxes et frais"; chart2.y_axis.title = "Montant (CHF)"
        last_row = df.iloc[-1]; taxes_data = [(taxe, last_row[taxe]) for taxe in CONFIG["TAXES_ET_FRAIS"] if taxe in last_row]
        if 'TempTaxes' in wb.sheetnames: del wb['TempTaxes']
        ws_temp = wb.create_sheet(title='TempTaxes')
        ws_temp.cell(row=1, column=1, value="Taxe"); ws_temp.cell(row=1, column=2, value="Montant")
        for i, (taxe, montant) in enumerate(taxes_data, start=2): ws_temp.cell(row=i, column=1, value=taxe); ws_temp.cell(row=i, column=2, value=montant)
        data = Reference(ws_temp, min_col=2, min_row=1, max_row=len(taxes_data)+1); categories = Reference(ws_temp, min_col=1, min_row=2, max_row=len(taxes_data)+1)
        chart2.add_data(data, titles_from_data=True); chart2.set_categories(categories); ws_chart.add_chart(chart2, "A20"); del wb['TempTaxes']
    wb.save(file_path)