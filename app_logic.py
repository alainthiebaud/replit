# app_logic.py
import os
import sys
import json
import time
import subprocess
from datetime import datetime
from tkinter import filedialog, messagebox, simpledialog

import app_utils as utils
import data_processing as dp
import file_exports as fe
import loxone_handler as lh
import invoice_downloader as id
from config_manager import CONFIG, ASSETS_DIR
from app_dialogs import QuarterlySelectionDialog

try:
    import win32com.client as win32
    PYWIN32_AVAILABLE = True
except ImportError:
    PYWIN32_AVAILABLE = False


class AppLogic:
    def __init__(self, app):
        self.app = app
        self.tarifs, self.compteurs, self.locataires, self.resultats, self.eau_chauffage_data = {}, [], [], [], []
        self.outlook_app = None
        self.all_archives_data = []
        self.all_invoices_data = []

    def save_settings(self):
        settings = {
            "path_pdf": self.app.path_pdf.get(),
            "path_xlsx": self.app.path_xlsx.get(),
            "path_log": self.app.path_log.get(),
            "path_eau_chauffage": self.app.path_eau_chauffage.get(),
            "dir_out": self.app.dir_out.get()
        }
        try:
            utils.ensure_dir(ASSETS_DIR)
            settings_path = os.path.join(ASSETS_DIR, "user_settings.json")
            with open(settings_path, "w", encoding='utf-8') as f:
                json.dump(settings, f, indent=4)
            self.app.log("Paramètres des chemins sauvegardés.")
        except Exception as e:
            self.app.log(f"Erreur lors de la sauvegarde des paramètres : {e}")

    def load_settings(self):
        settings_path = os.path.join(ASSETS_DIR, "user_settings.json")
        try:
            with open(settings_path, "r", encoding='utf-8') as f:
                settings = json.load(f)
            self.app.path_pdf.set(settings.get("path_pdf", "seyverdon_Décompte.pdf"))
            self.app.path_xlsx.set(settings.get("path_xlsx", "Nom des locataires.xlsx"))
            self.app.path_log.set(settings.get("path_log", "http://192.168.24.220/dev/fsget/log/compteurselectriques.log"))
            self.app.path_eau_chauffage.set(settings.get("path_eau_chauffage", "http://192.168.24.220/dev/fsget/log/eauchauffage.log"))
            self.app.dir_out.set(settings.get("dir_out", "factures_out"))
            self.app.log("Paramètres des chemins chargés.")
        except FileNotFoundError:
            self.app.path_pdf.set("seyverdon_Décompte.pdf")
            self.app.path_xlsx.set("Nom des locataires.xlsx")
            self.app.path_log.set("http://192.168.24.220/dev/fsget/log/compteurselectriques.log")
            self.app.path_eau_chauffage.set("http://192.168.24.220/dev/fsget/log/eauchauffage.log")
            self.app.dir_out.set("factures_out")
            self.app.log("Aucun fichier de paramètres trouvé. Utilisation des valeurs par défaut.")
        except Exception as e:
            self.app.log(f"Erreur lors du chargement des paramètres : {e}")

    def browse_file(self, var, label, file_types=None):
        current_path = var.get()
        if "Dossier" in label:
             d = filedialog.askdirectory(initialdir=os.path.dirname(current_path) if os.path.isdir(current_path) else os.getcwd())
             if d: var.set(d)
        else:
            f = filedialog.askopenfilename(initialdir=os.path.dirname(current_path) if os.path.isfile(current_path) else os.getcwd(), filetypes=file_types)
            if f: var.set(f)
            
    def load_all(self):
        self.app._reset_vus()
        self.app.log("--- DÉBUT CHARGEMENT & CALCUL ---")
        
        self.tarifs = dp.extract_tarifs_from_pdf(self.app.path_pdf.get(), self.app)
        if not self.tarifs.get('periode'):
            messagebox.showerror("Erreur de Fichier", "Le fichier de facturation du SI n'a pas pu être chargé.")
            return

        raw_elec = lh.get_log_content(self.app.path_log.get(), self.app)
        if not raw_elec:
            messagebox.showerror("Erreur de Fichier", "Les logs des compteurs électriques n'ont pas pu être importés.")
            return
        
        raw_eau = lh.get_log_content(self.app.path_eau_chauffage.get(), self.app)
            
        self.locataires = dp.load_locataires_xlsx(self.app.path_xlsx.get())
        if not self.locataires:
            return

        self.compteurs = dp.parse_compteur_log(raw_elec)
        self.eau_chauffage_data = [] if not raw_eau else dp.parse_eau_chauffage_log(raw_eau)
        self.clim_map = dp.aggregate_clim_by_appart(self.eau_chauffage_data)
        
        self.resultats = dp.calculate_all_invoices(self.tarifs, self.compteurs, self.locataires, self.app.log, getattr(self, 'clim_map', None), CONFIG.get('PRIX_CLIM_KWH', 0.0))
        self.display_all_data()
        self.app.log("--- CHARGEMENT & CALCUL TERMINÉ ---")

    def display_all_data(self):
        tree_compteurs = self.app.tree_compteurs_frame.winfo_children()[0]
        tree_compteurs.delete(*tree_compteurs.get_children())
        for l in self.compteurs:
            tree_compteurs.insert('', 'end', values=list(l.values()))
        self.app.log(f"{len(self.compteurs)} lignes de consommation elec. chargées.")

        tree_eau = self.app.tree_eau_chauffage_frame.winfo_children()[0]
        tree_eau.delete(*tree_eau.get_children())
        for l in self.eau_chauffage_data:
            tree_eau.insert('', 'end', values=list(l.values()))
        self.app.log(f"{len(self.eau_chauffage_data)} lignes de relevés eau/chauffage chargées.")

        tree_loc = self.app.tree_locataires_frame.winfo_children()[0]
        tree_loc.delete(*tree_loc.get_children())
        for l in self.locataires:
            tree_loc.insert('', 'end', values=(l.get("Appartement"), l.get("Nom"), l.get("Prénom"), l.get("Email"), l.get("Adresse")))
        self.app.log(f"{len(self.locataires)} locataires chargés.")

        self.display_calculs()

    def display_calculs(self):
        self.app.tree_calc.delete(*self.app.tree_calc.get_children())
        for l in self.resultats: 
            self.app.tree_calc.insert('', 'end', values=(l['Appartement'], l['Nom'], f"{l['HP_kwh']:.2f}", f"{l['HC_kwh']:.2f}", f"{l['Solaire_kwh']:.2f}", f"{l['Montant_HP']:.2f}", f"{l['Montant_HC']:.2f}", f"{l['Montant_Solaire']:.2f}", f"{l['Abonnement']:.2f}", f"{l['Total']:.2f}"))
        
        self.app.tree_tarif.delete(*self.app.tree_tarif.get_children())
        if self.tarifs and self.tarifs.get('periode'):
            prix_total = dp.calcule_prix_total_kwh(self.tarifs)
            tarif_display_data = {
                "Prix total HP": f"{prix_total['Prix total HP']:.4f}", "Prix total HC": f"{prix_total['Prix total HC']:.4f}", 
                "Prix solaire": f"{prix_total['Prix solaire']:.4f}", "--- Composants Elec. ---": "---", 
                "Énergie HP": f"{self.tarifs['HP_energie']:.4f}", "Énergie HC": f"{self.tarifs['HC_energie']:.4f}",
                "Acheminement HP": f"{self.tarifs['HP_acheminement']:.4f}", "Acheminement HC": f"{self.tarifs['HC_acheminement']:.4f}",
                "Swissgrid": f"{self.tarifs['Swissgrid']:.4f}"
            }
            for k in CONFIG["TAXES_ET_FRAIS"]: 
                tarif_display_data[k] = f"{self.tarifs.get(k, 0):.4f}"
            
            tarif_display_data.update({
                "--- Frais Fixes Elec. ---": "---", "Abonnement mensuel Elec.": f"{self.tarifs.get('Abonnement mensuel',0):.2f} CHF",
                "--- Frais Eau ---": "---", "Finance fixe Eau": f"{self.tarifs.get('eau_finance_fixe', 0):.2f} CHF",
                "Consommation Eau (CHF)": f"{self.tarifs.get('eau_consommation', 0):.2f} CHF",
                "Consommation Eau (m3)": f"{self.tarifs.get('eau_m3', 0)} m³",
                "Taxe épuration Eau": f"{self.tarifs.get('eau_taxe_epuration', 0):.2f} CHF"
            })
            
            for key, val in tarif_display_data.items():
                tags = ('heading',) if key.startswith('---') else ()
                self.app.tree_tarif.insert('', 'end', values=(key, val), tags=tags)
                
            periode_lisible = f"Période de facturation : {utils.format_periode_lisible(self.tarifs.get('periode',''))}"
            self.app.lbl_periode_globale.config(text=periode_lisible)
            
    def gen_factures(self):
        if not self.resultats: messagebox.showerror("Erreur", "Aucun résultat à exporter.", parent=self.app); return
        self.app.log("--- DÉBUT GÉNÉRATION PDF MENSUELS ---")
        periode = self.tarifs.get('periode','inconnu')
        outdir = os.path.join(self.app.dir_out.get(), periode)
        facturables = [l for l in self.resultats if "PAC" not in l.get('Appartement','') and "Comm" not in l.get('Appartement','')]
        total = len(facturables)
        self.app.progress_bar.config(maximum=total)
        self.app.progress_bar['value'] = 0
        monthly_data = []
        for i, l in enumerate(facturables):
            self.app.progress_label.config(text=f"Génération facture {i+1}/{total}...")
            self.app.progress_bar['value'] = i + 1
            self.app.update_idletasks()
            loc = {"Nom": l["Nom"], "Prénom": l["Prénom"], "Adresse": l.get("Adresse"), "Appartement": l["Appartement"]}
            fe.export_facture_pdf(outdir, periode, loc, l, self.tarifs)
            monthly_data.append({'appartement': l['Appartement'], 'nom': l['Nom'], 'prenom': l['Prénom'], 'total': l['Total'], 'periode': periode})
        
        with open(os.path.join(outdir, 'monthly_data.json'), 'w', encoding='utf-8') as f:
            json.dump(monthly_data, f, indent=2, ensure_ascii=False)
        
        self.app.progress_label.config(text="Terminé !")
        self.app.progress_bar['value'] = 0
        self.app.update_idletasks()
        self.app.log(f"Factures PDF mensuelles générées dans : {outdir}")
        utils.open_path(outdir)

    def gen_quarterly_invoices(self, prepare_email=False):
        self.app.log("--- DÉBUT FACTURATION MULTI-MOIS ---")
        if not self.locataires: messagebox.showerror("Erreur", "Veuillez charger les données des locataires.", parent=self.app); return
        
        dialog = QuarterlySelectionDialog(self.app, self.app.dir_out.get())
        selected_dirs = dialog.result
        if not selected_dirs: self.app.log("Opération annulée par l'utilisateur."); return

        self.app.log(f"Dossiers sélectionnés: {', '.join(os.path.basename(d) for d in sorted(selected_dirs))}")
        quarterly_data = {}
        for d in sorted(selected_dirs):
            json_path = os.path.join(d, 'monthly_data.json')
            if os.path.exists(json_path):
                with open(json_path, 'r', encoding='utf-8') as f:
                    for record in json.load(f):
                        apt = record['appartement']
                        if apt not in quarterly_data: quarterly_data[apt] = {'details': [], 'total': 0, 'locataire_info': next((l for l in self.locataires if l['Appartement'] == apt), None)}
                        quarterly_data[apt]['details'].append(record)
                        quarterly_data[apt]['total'] += record['total']
            else: self.app.log(f"Avertissement: Fichier monthly_data.json non trouvé dans {d}")
        
        if not quarterly_data: self.app.log("Aucune donnée mensuelle trouvée."); return
        
        periods = sorted([os.path.basename(d) for d in selected_dirs])
        periode_str_machine = f"{periods[0]}" if len(periods) == 1 else f"{periods[0]}_a_{periods[-1]}"
        start_period = utils.format_periode_lisible(periods[0])
        if len(periods) == 1: 
            periode_str_lisible = start_period
        else:
            end_period = utils.format_periode_lisible(periods[-1])
            start_month, start_year = start_period.split()
            end_month, end_year = end_period.split()
            periode_str_lisible = f"{start_month} à {end_month} {start_year}" if start_year == end_year else f"{start_period} à {end_period}"
        
        outdir_name = f"Facture_{periode_str_machine}"
        outdir = os.path.join(self.app.dir_out.get(), outdir_name)
        utils.ensure_dir(outdir)
        
        drafts_folder = None
        if prepare_email:
            if sys.platform != "win32" or not PYWIN32_AVAILABLE:
                messagebox.showwarning("Fonctionnalité limitée", "La création de brouillons Outlook n'est disponible que sur Windows avec pywin32 installé.", parent=self.app)
            elif self.outlook_app is None:
                try:
                    self.app.log("Fermeture des processus Outlook existants...")
                    os.system('taskkill /F /IM OUTLOOK.EXE > nul 2>&1')
                    time.sleep(2)
                    self.app.log("Ouverture d'une nouvelle instance d'Outlook...")
                    self.outlook_app = win32.Dispatch('outlook.application')
                    self.app.log("Instance d'Outlook prête.")
                except Exception as e:
                    messagebox.showerror("Erreur Outlook", f"Impossible de démarrer Outlook.\nErreur: {e}", parent=self.app)
                    self.outlook_app = None
                    return
        
        total = len(quarterly_data)
        self.app.progress_bar.config(maximum=total)
        self.app.progress_bar['value'] = 0
        for i, (apt, data) in enumerate(quarterly_data.items()):
            self.app.progress_label.config(text=f"Traitement de {apt} ({i+1}/{total})...")
            self.app.progress_bar['value'] = i + 1
            self.app.update_idletasks()
            locataire = data.get('locataire_info')
            if not locataire: self.app.log(f"Avertissement: Infos locataire pour {apt} non trouvées."); continue
            
            recap_pdf_path = fe.export_quarterly_invoice_pdf(outdir, locataire, data['details'], utils.arrondi_5_centimes(data['total']), periode_str_machine, periode_str_lisible, self.app)
            
            if prepare_email and locataire.get("Email") and locataire.get("Email") != "N/A":
                attachments = [recap_pdf_path] + [os.path.join(self.app.dir_out.get(), d['periode'], f"Facture_{apt}_{d['periode']}.pdf") for d in data['details'] if os.path.exists(os.path.join(self.app.dir_out.get(), d['periode'], f"Facture_{apt}_{d['periode']}.pdf"))]
                subject = f"Facture d'électricité - Période {periode_str_lisible}"
                body = f"Bonjour {locataire['Prénom']},\n\nVeuillez trouver ci-joint votre facture d'électricité pour la période de {periode_str_lisible}, ainsi que les décomptes mensuels correspondants.\n\nMeilleures salutations,\n{CONFIG['EXPEDITEUR_NOM']}"
                
                if self.outlook_app:
                    fe.create_outlook_draft(self.outlook_app, locataire["Email"], subject, body, attachments, self.app)
                    self.app.log(f"  -> Brouillon Outlook préparé pour {apt}")
                else:
                    eml_dir = os.path.join(outdir, "Emails"); utils.ensure_dir(eml_dir)
                    eml_path = os.path.join(eml_dir, f"Email_{apt}_{periode_str_machine}.eml")
                    fe.create_eml_file(locataire["Email"], subject, body, attachments, eml_path)
                    self.app.log(f"  -> Fichier .eml préparé pour {apt}")

        self.app.progress_label.config(text="Terminé !")
        self.app.progress_bar['value'] = 0
        if prepare_email:
            self.app.log("Brouillons Outlook générés.")
        else:
            self.app.log(f"Factures PDF générées dans: {outdir}")
            utils.open_path(outdir)
        self.app.log("--- OPÉRATION TERMINÉE ---")

    def prepare_emails(self):
        self.gen_quarterly_invoices(prepare_email=True)

    def export_historique(self):
        if not self.resultats: messagebox.showerror("Erreur", "Aucun résultat à exporter.", parent=self.app); return
        periode = self.tarifs.get('periode','inconnu')
        annee = periode.split("-")[0]
        dir_annuel = os.path.join(self.app.dir_out.get(), annee)
        try:
            fe.export_historique_excel(dir_annuel, periode, self.resultats)
            self.app.log(f"Export historique mis à jour dans: {dir_annuel}")
            utils.open_path(dir_annuel)
        except Exception as e:
            messagebox.showerror("Erreur", f"Impossible d'exporter l'historique:\n{e}", parent=self.app)

    def export_charges_annuelles(self):
        if not self.resultats or not self.tarifs: messagebox.showerror("Erreur", "Veuillez charger et calculer les données.", parent=self.app); return
        periode = self.tarifs.get('periode','inconnu')
        annee = periode.split("-")[0]
        dir_annuel = os.path.join(self.app.dir_out.get(), annee)
        try:
            fe.export_charges_annuelles_excel(self.app, dir_annuel, periode, self.resultats, self.eau_chauffage_data)
            self.app.log(f"Export des charges annuelles dans: {dir_annuel}")
            utils.open_path(dir_annuel)
        except Exception as e:
            messagebox.showerror("Erreur", f"Impossible d'exporter les charges annuelles:\n{e}", parent=self.app)

    def export_si_data(self):
        if not self.tarifs: messagebox.showerror("Erreur", "Veuillez charger un fichier PDF SI.", parent=self.app); return
        periode = self.tarifs.get('periode','inconnu')
        annee = periode.split("-")[0]
        dir_annuel = os.path.join(self.app.dir_out.get(), annee)
        try:
            fe.export_si_data_excel(self.app, dir_annuel, periode, self.tarifs)
            self.app.log(f"Export des données SI dans: {dir_annuel}")
            utils.open_path(dir_annuel)
        except Exception as e:
            messagebox.showerror("Erreur", f"Impossible d'exporter les données SI:\n{e}", parent=self.app)

    def nettoyer_logs_miniserver(self):
        if not messagebox.askyesno("Confirmation", "Ceci va SAUVEGARDER puis VIDER les logs sur le Miniserver.\nÊtes-vous sûr de vouloir continuer ?", parent=self.app):
            self.app.log("Opération de nettoyage des logs annulée.")
            return
        self.app.log("--- DÉBUT NETTOYAGE DES LOGS ---")
        backup_dir = os.path.join(self.app.dir_out.get(), "archives")
        utils.ensure_dir(backup_dir)
        timestamp = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
        base_url = CONFIG["LOXONE"]["BASE_URL"]
        for log_path_remote in CONFIG["LOXONE"]["LOG_FILES_TO_CLEAR"]:
            log_filename = os.path.basename(log_path_remote)
            log_url = f"{base_url}/dev/fsget{log_path_remote}"
            content = lh.get_log_content(log_url, self.app)
            if content:
                backup_filename = f"{log_filename.split('.')[0]}_{timestamp}.log"
                backup_filepath = os.path.join(backup_dir, backup_filename)
                with open(backup_filepath, 'w', encoding='utf-8') as f: f.write(content)
                self.app.log(f" -> Sauvegarde réussie : {backup_filepath}")
        
        self.app.log("Vidage des logs sur le Miniserver...")
        lh.vider_log_miniserver()
        self.app.log("✅ Fichiers log vidés sur le Miniserver !")

    def open_si_portal(self):
        self.app.log("--- Ouverture du portail Yverdon Énergies ---")
        try:
            id.open_portal_to_invoices_page()
        except Exception as e:
            messagebox.showerror("Erreur de Connexion", f"Impossible de se connecter au portail.\nErreur: {e}", parent=self.app)

    def reset_all(self):
        if not messagebox.askyesno("Confirmation", "Êtes-vous sûr de vouloir réinitialiser toutes les données ?", parent=self.app): return
        self.tarifs, self.compteurs, self.locataires, self.resultats, self.eau_chauffage_data = {}, [], [], [], []
        self.app.tree_compteurs_frame.winfo_children()[0].delete(*self.app.tree_compteurs_frame.winfo_children()[0].get_children())
        self.app.tree_eau_chauffage_frame.winfo_children()[0].delete(*self.app.tree_eau_chauffage_frame.winfo_children()[0].get_children())
        self.app.tree_locataires_frame.winfo_children()[0].delete(*self.app.tree_locataires_frame.winfo_children()[0].get_children())
        self.app.tree_tarif.delete(*self.app.tree_tarif.get_children())
        self.app.tree_calc.delete(*self.app.tree_calc.get_children())
        self.app.lbl_periode_globale.config(text="")
        self.app._reset_vus()
        self.app.log("--- APPLICATION RÉINITIALISÉE ---")

    def open_archives_directory(self):
        archives_dir = os.path.join(self.app.dir_out.get(), "archives")
        utils.ensure_dir(archives_dir)
        utils.open_path(archives_dir)

    def on_tariff_double_click(self, event):
        # ... (à implémenter si nécessaire)
        pass

    def filter_archives(self, *args):
        search_term = self.app.search_archives_var.get().lower()
        self.app.tree_archives.delete(*self.app.tree_archives.get_children())
        for item in self.all_archives_data:
            if search_term in item[0].lower() or search_term in item[1].lower():
                self.app.tree_archives.insert('', 'end', values=item)

    def filter_invoices(self, *args):
        search_term = self.app.search_invoices_var.get().lower()
        self.app.tree_invoices.delete(*self.app.tree_invoices.get_children())
        for item in self.all_invoices_data:
            if any(search_term in str(col).lower() for col in item):
                self.app.tree_invoices.insert('', 'end', values=item)

    def populate_archives_list(self):
        tree = self.app.tree_archives
        tree.delete(*tree.get_children())
        self.all_archives_data = []
        archives_dir = os.path.join(self.app.dir_out.get(), "archives")
        if not os.path.exists(archives_dir): 
            tree.insert('', 'end', values=("Dossier 'archives' non trouvé.", ""))
            return
        files = [f for f in os.listdir(archives_dir) if f.endswith(".log")]
        if not files: 
            tree.insert('', 'end', values=("Aucun fichier d'archive trouvé.", ""))
            return
        
        for filename in sorted(files, reverse=True):
            filepath = os.path.join(archives_dir, filename)
            try:
                creation_time = os.path.getctime(filepath)
                creation_date = datetime.fromtimestamp(creation_time).strftime('%Y-%m-%d %H:%M:%S')
                self.all_archives_data.append((filename, creation_date))
            except Exception as e: 
                print(f"Erreur de lecture du fichier {filename}: {e}")
        
        self.filter_archives()

    def on_archive_select(self, event):
        selection = self.app.tree_archives.selection()
        if not selection: return
        item_values = self.app.tree_archives.item(selection[0])['values']
        if len(item_values) < 2 or not item_values[1]: 
            self.app.archives_content_text.delete('1.0', tk.END)
            return
        filename = item_values[0]
        archives_dir = os.path.join(self.app.dir_out.get(), "archives")
        filepath = os.path.join(archives_dir, filename)
        self.app.archives_content_text.delete('1.0', tk.END)
        try:
            with open(filepath, 'r', encoding='utf-8') as f: content = f.read()
            self.app.archives_content_text.insert('1.0', content)
        except Exception as e: 
            self.app.archives_content_text.insert('1.0', f"ERREUR DE LECTURE DU FICHIER:\n\n{e}")
        
    def populate_invoices_list(self):
        tree = self.app.tree_invoices
        tree.delete(*tree.get_children())
        self.all_invoices_data = []
        output_dir = self.app.dir_out.get()
        if not os.path.exists(output_dir): return
        
        all_pdfs = []
        for root, _, files in os.walk(output_dir):
            if "archives" in root: continue
            for file in files:
                if file.lower().endswith(".pdf"): all_pdfs.append(os.path.join(root, file))
        
        for pdf_path in sorted(all_pdfs, reverse=True):
            filename = os.path.basename(pdf_path)
            parts = filename.replace('.pdf', '').split('_')
            if len(parts) >= 3 and parts[0] == 'Facture':
                appartement = parts[1]
                periode = "_".join(parts[2:])
                type_facture = "Groupée" if "_a_" in periode else "Mensuelle"
                self.all_invoices_data.append((appartement, periode, type_facture, filename, pdf_path))
        
        self.filter_invoices()
        
    def on_invoice_double_click(self, event):
        selection = self.app.tree_invoices.selection()
        if not selection: return
        item_values = self.app.tree_invoices.item(selection[0])['values']
        if item_values:
            filepath = item_values[4]
            self.app.log(f"Ouverture de la facture : {filepath}")
            utils.open_path(filepath)