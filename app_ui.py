# app_ui.py
import tkinter as tk
import ttkbootstrap as ttk
from ttkbootstrap.constants import *
from tkinter import filedialog, messagebox, simpledialog
import os
import re
import sys
import time
import subprocess
from datetime import datetime
import json

# Imports des modules internes de l'application
from config_manager import CONFIG, ASSETS_DIR
import app_utils as utils
import data_processing as dp
import file_exports as fe
import loxone_handler as lh
import invoice_downloader as id

# Importer la bibliothèque pour Outlook si disponible
try:
    import win32com.client as win32
    PYWIN32_AVAILABLE = True
except ImportError:
    PYWIN32_AVAILABLE = False


class QuarterlySelectionDialog(tk.Toplevel):
    def __init__(self, parent, base_dir):
        super().__init__(parent)
        self.title("Sélection des mois pour la facture")
        self.geometry("450x400")
        self.parent = parent
        self.base_dir = base_dir
        self.result = None
        self.check_vars = {} 

        self.transient(parent)
        self.grab_set()
        self.create_widgets()
        self.populate_months()
        self.wait_window(self)

    def create_widgets(self):
        main_frame = ttk.Frame(self, padding=15)
        main_frame.pack(fill=tk.BOTH, expand=True)
        ttk.Label(main_frame, text="Veuillez cocher les mois à inclure dans la facture :", bootstyle=PRIMARY).pack(side=tk.TOP, pady=(0, 10))
        btn_frame = ttk.Frame(main_frame)
        btn_frame.pack(side=tk.BOTTOM, fill=tk.X, pady=(15, 0))
        ttk.Button(btn_frame, text="Annuler", command=self.on_cancel, bootstyle="secondary").pack(side=tk.RIGHT, padx=(5,0))
        ttk.Button(btn_frame, text="Confirmer", command=self.on_confirm, bootstyle="success").pack(side=tk.RIGHT)
        scroll_frame = ttk.Frame(main_frame)
        scroll_frame.pack(side=tk.TOP, fill=tk.BOTH, expand=True)
        canvas = tk.Canvas(scroll_frame, borderwidth=0)
        scrollbar = ttk.Scrollbar(scroll_frame, orient="vertical", command=canvas.yview)
        self.months_frame = ttk.Frame(canvas, padding=(0, 0, 15, 0))
        self.months_frame.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0, 0), window=self.months_frame, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)
        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")

    def populate_months(self):
        if not os.path.isdir(self.base_dir):
            messagebox.showerror("Erreur", f"Le dossier de sortie '{self.base_dir}' n'existe pas.", parent=self)
            self.destroy()
            return
        pattern = re.compile(r"^\d{4}-\d{2}$")
        valid_months = [os.path.join(self.base_dir, d) for d in sorted(os.listdir(self.base_dir), reverse=True) if os.path.isdir(os.path.join(self.base_dir, d)) and pattern.match(d) and os.path.exists(os.path.join(self.base_dir, d, 'monthly_data.json'))]
        if not valid_months:
            ttk.Label(self.months_frame, text="Aucun mois facturé trouvé.").pack()
        else:
            for path in valid_months:
                var = tk.BooleanVar()
                chk = ttk.Checkbutton(self.months_frame, text=os.path.basename(path), variable=var)
                chk.pack(anchor='w', padx=10, pady=2)
                self.check_vars[path] = var

    def on_confirm(self):
        self.result = [path for path, var in self.check_vars.items() if var.get()]
        if not self.result:
            messagebox.showwarning("Aucune sélection", "Veuillez sélectionner au moins un mois.", parent=self)
            return
        self.destroy()

    def on_cancel(self):
        self.result = None
        self.destroy()


class FacturationApp(ttk.Window):
    def __init__(self):
        super().__init__(themename="litera") 
        self.title("Facturation Électricité - Rue d'Orbe 68 - V13")
        self.geometry("1400x850")
        
        self.outlook_app = None

        try:
            icon_path = os.path.join(ASSETS_DIR, CONFIG["APP_ICON_PATH"])
            self.iconbitmap(icon_path)
        except Exception as e:
            print(f"Avertissement: Impossible de charger l'icône '{icon_path}'. Erreur: {e}")
        
        self.path_pdf = tk.StringVar()
        self.path_xlsx = tk.StringVar()
        self.path_log = tk.StringVar()
        self.path_eau_chauffage = tk.StringVar()
        self.dir_out = tk.StringVar()
        
        self.tarifs, self.compteurs, self.locataires, self.resultats, self.eau_chauffage_data = {}, [], [], [], []
        self.buttons, self.btn_icons = [], []

        self.search_archives_var = tk.StringVar()
        self.search_invoices_var = tk.StringVar()
        self.all_archives_data = []
        self.all_invoices_data = []
        
        self.create_widgets()
        self.load_settings()
        self.protocol("WM_DELETE_WINDOW", self.on_closing)
        
    def save_settings(self):
        settings = { "path_pdf": self.path_pdf.get(), "path_xlsx": self.path_xlsx.get(), "path_log": self.path_log.get(), "path_eau_chauffage": self.path_eau_chauffage.get(), "dir_out": self.dir_out.get() }
        try:
            utils.ensure_dir(ASSETS_DIR)
            settings_path = os.path.join(ASSETS_DIR, "user_settings.json")
            with open(settings_path, "w", encoding='utf-8') as f: json.dump(settings, f, indent=4)
            self.log("Paramètres des chemins sauvegardés.")
        except Exception as e: self.log(f"Erreur lors de la sauvegarde des paramètres : {e}")

    def load_settings(self):
        settings_path = os.path.join(ASSETS_DIR, "user_settings.json")
        try:
            with open(settings_path, "r", encoding='utf-8') as f: settings = json.load(f)
            self.path_pdf.set(settings.get("path_pdf", "seyverdon_Décompte.pdf"))
            self.path_xlsx.set(settings.get("path_xlsx", "Nom des locataires.xlsx"))
            self.path_log.set(settings.get("path_log", "http://192.168.24.220/dev/fsget/log/compteurselectriques.log"))
            self.path_eau_chauffage.set(settings.get("path_eau_chauffage", "http://192.168.24.220/dev/fsget/log/eauchauffage.log"))
            self.dir_out.set(settings.get("dir_out", "factures_out"))
            self.log("Paramètres des chemins chargés.")
        except FileNotFoundError:
            self.path_pdf.set("seyverdon_Décompte.pdf"); self.path_xlsx.set("Nom des locataires.xlsx")
            self.path_log.set("http://192.168.24.220/dev/fsget/log/compteurselectriques.log"); self.path_eau_chauffage.set("http://192.168.24.220/dev/fsget/log/eauchauffage.log")
            self.dir_out.set("factures_out"); self.log("Aucun fichier de paramètres utilisateur trouvé. Utilisation des valeurs par défaut.")
        except Exception as e: self.log(f"Erreur lors du chargement des paramètres : {e}")

    def on_closing(self):
        self.save_settings()
        self.outlook_app = None
        self.destroy()

    def clear_calculations(self):
        self.resultats = []
        self.tree_calc.delete(*self.tree_calc.get_children())
        self._reset_vus()
        self.log("Les tarifs ont été modifiés. Veuillez cliquer sur 'Charger Données'.")

    def on_tariff_double_click(self, event):
        region = self.tree_tarif.identify("region", event.x, event.y)
        if region != "cell": return
        selected_item_id = self.tree_tarif.focus()
        if not selected_item_id: return
        item_values = self.tree_tarif.item(selected_item_id)
        libelle = item_values['values'][0]
        if str(libelle).startswith("---"): return
        current_value_str = str(item_values['values'][1]).split(" ")[0]
        new_value_str = simpledialog.askstring("Modifier le tarif", f"Nouvelle valeur pour '{libelle}':", initialvalue=current_value_str, parent=self)
        if new_value_str is not None:
            try:
                new_value = float(new_value_str.replace(",", "."))
                key_map = {
                    "Énergie HP": "HP_energie", "Énergie HC": "HC_energie", "Acheminement HP": "HP_acheminement", "Acheminement HC": "HC_acheminement",
                    "Swissgrid": "Swissgrid", "Abonnement mensuel Elec.": "Abonnement mensuel", "Finance fixe Eau": "eau_finance_fixe",
                    "Consommation Eau (CHF)": "eau_consommation", "Consommation Eau (m3)": "eau_m3", "Taxe épuration Eau": "eau_taxe_epuration",
                    "Prix total HP": None, "Prix total HC": None, "Prix solaire": None
                }
                key_map.update({taxe: taxe for taxe in CONFIG["TAXES_ET_FRAIS"]})
                tarif_key = next((internal_key for display_name, internal_key in key_map.items() if libelle == display_name), None)
                if tarif_key:
                    self.tarifs[tarif_key] = new_value
                    self.log(f"Tarif '{libelle}' mis à jour avec la valeur : {new_value}")
                    self.display_calculs()
                    self.clear_calculations()
                else: self.log(f"Avertissement: Le tarif '{libelle}' n'est pas modifiable.")
            except (ValueError, TypeError): messagebox.showerror("Erreur de saisie", "Veuillez entrer une valeur numérique valide.", parent=self)

    def _execute_long_operation(self, func, btn_idx_to_validate=-1):
        self.config(cursor="watch"); [btn.config(state="disabled") for btn in self.buttons]; self.update_idletasks()
        try:
            func()
            if btn_idx_to_validate != -1: self._set_vu(btn_idx_to_validate)
        except Exception as e:
            self.log(f"ERREUR INATTENDUE: {e}"); messagebox.showerror("Erreur Critique", f"Une erreur inattendue est survenue:\n{e}")
        finally:
            self.config(cursor=""); [btn.config(state="normal") for btn in self.buttons]
            
    def _set_vu(self, idx):
        if 0 <= idx < len(self.btn_icons): self.btn_icons[idx].config(text="✓")

    def _reset_vus(self):
        for icon in self.btn_icons: icon.config(text="")

    def create_widgets(self):
        main_frame = ttk.Frame(self, padding=15); main_frame.pack(fill=BOTH, expand=YES)
        status_frame = ttk.Frame(main_frame); status_frame.pack(side=BOTTOM, fill=X, padx=0, pady=(5,0))
        self.progress_label = ttk.Label(status_frame, text=""); self.progress_label.pack(side=LEFT, padx=5)
        self.progress_bar = ttk.Progressbar(status_frame, mode='determinate'); self.progress_bar.pack(side=LEFT, fill=X, expand=YES, padx=5)
        header_frame = ttk.Frame(main_frame); header_frame.pack(fill=X, pady=(0, 10))
        ttk.Label(header_frame, text="Facturation automatisée de l'électricité Rue d'Orbe 68", font=("Helvetica", 22, "bold"), bootstyle=PRIMARY).pack(side=LEFT)
        
        control_pane = ttk.Frame(main_frame); control_pane.pack(fill=X, expand=NO, pady=(0, 10))
        actions_frame = ttk.Labelframe(control_pane, text=" ▶️ Actions ", padding=15); actions_frame.pack(side=LEFT, fill=Y, padx=(0, 10))
        self.settings_frame = ttk.Labelframe(control_pane, text=" ⚙️ Réglages des Fichiers ", padding=15); self.settings_frame.pack(side=LEFT, fill=X, expand=YES, padx=(10, 0))
        
        def create_file_input(parent, label_text, var, file_types=None):
            row_frame = ttk.Frame(parent); row_frame.pack(fill=X, expand=YES, pady=3)
            ttk.Label(row_frame, text=label_text, width=15).pack(side=LEFT)
            ttk.Entry(row_frame, textvariable=var).pack(side=LEFT, fill=X, expand=YES, padx=5)
            ttk.Button(row_frame, text="...", command=lambda v=var, label=label_text, ft=file_types: self.browse_file(v, label, ft), width=3).pack(side=LEFT)

        pdf_frame = ttk.Frame(self.settings_frame)
        pdf_frame.pack(fill=X, expand=YES, pady=3)
        ttk.Label(pdf_frame, text="Fichier PDF SI", width=15).pack(side=LEFT)
        ttk.Entry(pdf_frame, textvariable=self.path_pdf).pack(side=LEFT, fill=X, expand=YES, padx=5)
        ttk.Button(pdf_frame, text="...", command=lambda: self.browse_file(self.path_pdf, "Fichier PDF SI", [("Fichiers PDF", "*.pdf")]), width=3).pack(side=LEFT, padx=(0, 2))
        ttk.Button(pdf_frame, text="📥", command=self.open_si_portal, bootstyle="info", width=3).pack(side=LEFT)
        
        create_file_input(self.settings_frame, "Fichier Locataires", self.path_xlsx, [("Fichiers Excel", "*.xlsx")])
        create_file_input(self.settings_frame, "Log Elec.", self.path_log, [("Fichiers Log", "*.log"), ("Tous les fichiers", "*.*")])
        create_file_input(self.settings_frame, "Log Eau/Chauff.", self.path_eau_chauffage, [("Fichiers Log", "*.log"), ("Tous les fichiers", "*.*")])
        create_file_input(self.settings_frame, "Dossier de Sortie", self.dir_out)

        btn_defs = [
            ("Charger & Calculer", self.load_all, "success-outline", 0),
            ("Générer Facture Mens.", self.gen_factures, "primary-outline", 1),
            ("Générer Facture Groupée", self.gen_quarterly_invoices, "primary-outline", 2),
            ("Préparer Emails (Outlook)", self.prepare_emails, "primary-outline", 3),
            ("Export Données SI", self.export_si_data, "warning-outline", 4),
            ("Export Historique", self.export_historique, "warning-outline", 5),
            ("Export Charges Annuelles", self.export_charges_annuelles, "warning-outline", 6),
            ("🧹 Nettoyer Logs (avec backup)", self.nettoyer_logs_miniserver, "danger-outline", 7),
            ("Régénérer Compteurs Loxone", self.regenerer_compteurs, "secondary-outline", 8),
        ]
        
        self.btn_icons = []
        for text, cmd, style, index in btn_defs:
            action_row = ttk.Frame(actions_frame); action_row.pack(fill=X, pady=4)
            btn = ttk.Button(action_row, text=text, bootstyle=style, command=lambda c=cmd, i=index: self._execute_long_operation(c, i)); btn.pack(side=LEFT, fill=X, expand=YES)
            icon = ttk.Label(action_row, text="", bootstyle=SUCCESS, font=("Helvetica", 12, "bold"), width=2); icon.pack(side=LEFT, padx=(5,0))
            self.buttons.append(btn); self.btn_icons.append(icon)
        
        ttk.Separator(actions_frame, orient=HORIZONTAL).pack(fill=X, pady=10)
        bottom_actions_frame = ttk.Frame(actions_frame); bottom_actions_frame.pack(fill=X, expand=YES)
        reset_btn = ttk.Button(bottom_actions_frame, text="Remise à Zéro", bootstyle="danger-outline", command=self.reset_all); reset_btn.pack(side=LEFT, fill=X, expand=YES, padx=(0, 2)); self.buttons.append(reset_btn)
        archives_btn = ttk.Button(bottom_actions_frame, text="📂 Ouvrir Archives", bootstyle="info-outline", command=self.open_archives_directory); archives_btn.pack(side=LEFT, fill=X, expand=YES, padx=(2, 0)); self.buttons.append(archives_btn)
        
        self.lbl_periode_globale = ttk.Label(main_frame, text="", font=("Helvetica", 12, "bold"), bootstyle=SECONDARY)
        self.lbl_periode_globale.pack(pady=(5, 5), fill=X)

        notebook = ttk.Notebook(main_frame, bootstyle="primary"); notebook.pack(fill=BOTH, expand=YES)
        self.tree_compteurs_frame = self.create_tree_tab(notebook, "Données compteurs", ("Date","App","HP","HC","Solaire","Total"))
        self.tree_eau_chauffage_frame = self.create_tree_tab(notebook, "Eau & Chauffage", ("Appartement", "Eau Froide (m3)", "Eau Chaude (m3)", "Chauffage (kWh)", "Climatisation (kWh)"))
        self.tree_locataires_frame = self.create_tree_tab(notebook, "Données locataires", ("Appartement","Nom","Prénom","Email", "Adresse"))
        self.tree_tarif_frame = self.create_tarifs_tab(notebook)
        self.tree_calc_frame = self.create_results_tab(notebook)
        self.archives_frame = self.create_archives_tab(notebook)
        self.invoices_frame = self.create_invoices_tab(notebook)
        self.log_tab = self.create_log_tab(notebook)
        
        notebook.add(self.tree_compteurs_frame, text=" ⚡ Données Compteurs "); notebook.add(self.tree_eau_chauffage_frame, text=" 💧 Eau & Chauffage "); notebook.add(self.tree_locataires_frame, text=" 👥 Données Locataires "); notebook.add(self.tree_tarif_frame, text=" 💰 Prix & Frais "); notebook.add(self.tree_calc_frame, text=" 📊 Calcul par Locataire "); notebook.add(self.archives_frame, text=" 🗃️ Archives "); notebook.add(self.invoices_frame, text=" 🧾 Factures Générées "); notebook.add(self.log_tab, text=" 📜 Logs ")

    def create_log_tab(self, parent):
        frame = ttk.Frame(parent, padding=10); self.logtxt = tk.Text(frame, height=10, relief=FLAT, wrap=WORD, font=("Consolas", 9)); self.logtxt.pack(fill=BOTH, expand=YES, side=LEFT)
        scrollbar = ttk.Scrollbar(frame, orient=VERTICAL, command=self.logtxt.yview, bootstyle="round-primary"); scrollbar.pack(fill=Y, side=RIGHT); self.logtxt.config(yscrollcommand=scrollbar.set); return frame

    def create_tree_tab(self, parent, title, columns):
        frame = ttk.Frame(parent, padding=10); tree = ttk.Treeview(frame, columns=columns, show='headings', bootstyle=PRIMARY)
        if "locataires" in title: widths = {"Appartement": 100, "Nom": 150, "Prénom": 150, "Email": 200, "Adresse": 300}
        else: widths = {col: 150 for col in columns}
        for col in columns: tree.heading(col, text=col); tree.column(col, width=widths.get(col, 150), anchor=W)
        tree.pack(fill=BOTH, expand=YES); return frame

    def create_results_tab(self, parent):
        frame = ttk.Frame(parent, padding=10)
        cols = ("App","Nom","HP kWh","HC kWh","Sol kWh","Montant HP","Montant HC","Montant Sol","Ab","Total"); widths = (80, 120, 80, 80, 80, 100, 100, 100, 60, 100)
        self.tree_calc = ttk.Treeview(frame, columns=cols, show='headings', bootstyle=PRIMARY)
        for col, width in zip(cols, widths): self.tree_calc.heading(col, text=col); self.tree_calc.column(col, width=width, anchor='e')
        self.tree_calc.column("Nom", anchor='w'); self.tree_calc.pack(fill=BOTH, expand=YES); return frame

    def create_tarifs_tab(self, parent):
        frame = ttk.Frame(parent, padding=10)
        self.tree_tarif = ttk.Treeview(frame, columns=("Libellé","Valeur"), show='headings', bootstyle=PRIMARY)
        self.tree_tarif.tag_configure('heading', font=('Helvetica', 10, 'bold'))
        self.tree_tarif.heading("Libellé", text="Composant Tarifaire"); self.tree_tarif.column("Libellé", width=400, anchor=W, stretch=YES) 
        self.tree_tarif.heading("Valeur", text="Valeur (CHF/kWh ou CHF)"); self.tree_tarif.column("Valeur", width=200, anchor=E, stretch=NO)
        self.tree_tarif.bind("<Double-1>", self.on_tariff_double_click)
        self.tree_tarif.pack(fill=BOTH, expand=YES); return frame
    
    def create_archives_tab(self, parent):
        frame = ttk.Frame(parent, padding=10)
        search_frame = ttk.Frame(frame); search_frame.pack(fill=X, pady=(0, 5))
        ttk.Label(search_frame, text="Rechercher:").pack(side=LEFT, padx=(0, 5))
        search_entry = ttk.Entry(search_frame, textvariable=self.search_archives_var)
        search_entry.pack(fill=X, expand=YES)
        self.search_archives_var.trace_add("write", self.filter_archives)

        pane = ttk.PanedWindow(frame, orient=HORIZONTAL); pane.pack(fill=BOTH, expand=YES)
        left_pane = ttk.Frame(pane, padding=(0,0,10,0)); pane.add(left_pane, weight=1)
        btn_frame = ttk.Frame(left_pane); btn_frame.pack(fill=X, pady=(0,5))
        ttk.Button(btn_frame, text="🔄 Rafraîchir la liste", command=self.populate_archives_list, bootstyle="secondary-outline").pack(fill=X)
        cols = ("Nom du fichier", "Date de création"); self.tree_archives = ttk.Treeview(left_pane, columns=cols, show='headings', bootstyle=PRIMARY)
        self.tree_archives.heading("Nom du fichier", text="Nom du fichier"); self.tree_archives.column("Nom du fichier", width=250)
        self.tree_archives.heading("Date de création", text="Date de création"); self.tree_archives.column("Date de création", width=150)
        self.tree_archives.pack(fill=BOTH, expand=YES); self.tree_archives.bind("<<TreeviewSelect>>", self.on_archive_select)
        right_pane = ttk.Frame(pane); pane.add(right_pane, weight=3)
        self.archives_content_text = tk.Text(right_pane, height=10, relief=FLAT, wrap=WORD, font=("Consolas", 9))
        scrollbar = ttk.Scrollbar(right_pane, orient=VERTICAL, command=self.archives_content_text.yview, bootstyle="round-primary")
        self.archives_content_text.config(yscrollcommand=scrollbar.set); scrollbar.pack(side=RIGHT, fill=Y); self.archives_content_text.pack(fill=BOTH, expand=YES)
        self.populate_archives_list()
        return frame
        
    def create_invoices_tab(self, parent):
        frame = ttk.Frame(parent, padding=10)
        search_frame = ttk.Frame(frame); search_frame.pack(fill=X, pady=(0, 5))
        ttk.Label(search_frame, text="Rechercher:").pack(side=LEFT, padx=(0, 5))
        search_entry = ttk.Entry(search_frame, textvariable=self.search_invoices_var)
        search_entry.pack(fill=X, expand=YES)
        self.search_invoices_var.trace_add("write", self.filter_invoices)

        btn_frame = ttk.Frame(frame); btn_frame.pack(fill=X, pady=(0,5))
        ttk.Button(btn_frame, text="🔄 Rafraîchir la liste des factures", command=self.populate_invoices_list, bootstyle="secondary-outline").pack(fill=X)
        cols = ("Appartement", "Période", "Type", "Nom du Fichier", "Chemin")
        self.tree_invoices = ttk.Treeview(frame, columns=cols, show='headings', bootstyle=PRIMARY)
        for col in cols: self.tree_invoices.heading(col, text=col)
        self.tree_invoices.column("Appartement", width=100); self.tree_invoices.column("Période", width=180); self.tree_invoices.column("Type", width=100); self.tree_invoices.column("Nom du Fichier", width=300)
        self.tree_invoices.column("Chemin", width=0, stretch=NO)
        self.tree_invoices.pack(fill=BOTH, expand=YES)
        self.tree_invoices.bind("<Double-1>", self.on_invoice_double_click)
        self.populate_invoices_list()
        return frame

    def filter_archives(self, *args):
        search_term = self.search_archives_var.get().lower()
        self.tree_archives.delete(*self.tree_archives.get_children())
        for item in self.all_archives_data:
            if search_term in item[0].lower() or search_term in item[1].lower():
                self.tree_archives.insert('', 'end', values=item)

    def filter_invoices(self, *args):
        search_term = self.search_invoices_var.get().lower()
        self.tree_invoices.delete(*self.tree_invoices.get_children())
        for item in self.all_invoices_data:
            if any(search_term in str(col).lower() for col in item):
                self.tree_invoices.insert('', 'end', values=item)

    def populate_archives_list(self):
        self.tree_archives.delete(*self.tree_archives.get_children())
        self.all_archives_data = []
        archives_dir = os.path.join(self.dir_out.get(), "archives")
        if not os.path.exists(archives_dir): 
            self.tree_archives.insert('', 'end', values=("Dossier 'archives' non trouvé.", ""))
            return
        files = [f for f in os.listdir(archives_dir) if f.endswith(".log")]
        if not files: 
            self.tree_archives.insert('', 'end', values=("Aucun fichier d'archive trouvé.", ""))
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
        selection = self.tree_archives.selection()
        if not selection: return
        item_values = self.tree_archives.item(selection[0])['values']
        if len(item_values) < 2 or not item_values[1]: self.archives_content_text.delete('1.0', tk.END); return
        filename = item_values[0]; archives_dir = os.path.join(self.dir_out.get(), "archives"); filepath = os.path.join(archives_dir, filename)
        self.archives_content_text.delete('1.0', tk.END)
        try:
            with open(filepath, 'r', encoding='utf-8') as f: content = f.read()
            self.archives_content_text.insert('1.0', content)
        except Exception as e: self.archives_content_text.insert('1.0', f"ERREUR DE LECTURE DU FICHIER:\n\n{e}")
        
    def populate_invoices_list(self):
        self.tree_invoices.delete(*self.tree_invoices.get_children())
        self.all_invoices_data = []
        output_dir = self.dir_out.get()
        if not os.path.exists(output_dir): return
        
        all_pdfs = []
        for root, _, files in os.walk(output_dir):
            if "archives" in root: continue
            for file in files:
                if file.lower().endswith(".pdf"): all_pdfs.append(os.path.join(root, file))
        
        for pdf_path in sorted(all_pdfs, reverse=True):
            filename = os.path.basename(pdf_path); parts = filename.replace('.pdf', '').split('_')
            if len(parts) >= 3 and parts[0] == 'Facture':
                appartement = parts[1]
                periode = "_".join(parts[2:])
                type_facture = "Groupée" if "_a_" in periode else "Mensuelle"
                self.all_invoices_data.append((appartement, periode, type_facture, filename, pdf_path))
        
        self.filter_invoices()

    def on_invoice_double_click(self, event):
        selection = self.tree_invoices.selection()
        if not selection: return
        item_values = self.tree_invoices.item(selection[0])['values']
        if item_values:
            filepath = item_values[4]
            self.log(f"Ouverture de la facture : {filepath}")
            utils.open_path(filepath)

    def browse_file(self, var, label, file_types=None):
        current_path = var.get()
        if "Dossier de Sortie" in label:
             d = filedialog.askdirectory(initialdir=os.path.dirname(current_path) if os.path.isdir(current_path) else os.getcwd())
             if d: var.set(d)
        else:
            f = filedialog.askopenfilename(initialdir=os.path.dirname(current_path) if os.path.isfile(current_path) else os.getcwd(), filetypes=file_types)
            if f: var.set(f)

    def log(self, msg):
        now = datetime.now().strftime("%H:%M:%S"); self.logtxt.insert(tk.END, f"[{now}] {msg}\n"); self.logtxt.see(tk.END); self.update_idletasks()

    def load_all(self):
        self._reset_vus(); self.log("--- DÉBUT CHARGEMENT & CALCUL ---")
        self.tarifs = dp.extract_tarifs_from_pdf(self.path_pdf.get(), self)
        if not self.tarifs.get('periode'):
            messagebox.showerror("Erreur de Fichier", "Le fichier de facturation du SI n'a pas pu être chargé ou la période de facturation est introuvable. Veuillez vérifier le chemin et le contenu du fichier PDF.")
            self.log("ERREUR: Impossible d'extraire la période du PDF. Arrêt."); return
        self.log(f"Tarifs extraits pour la période: {self.tarifs['periode']}")
        raw_elec = lh.get_log_content(self.path_log.get(), self)
        if not raw_elec:
            messagebox.showerror("Erreur de Fichier", "Les logs des compteurs électriques n'ont pas pu être importés. Vérifiez l'URL ou le chemin du fichier et la connexion au Miniserver.")
            self.log("ERREUR: Le log des compteurs elec. est vide. Arrêt."); return
        self.compteurs = dp.parse_compteur_log(raw_elec)
        tree_compteurs = self.tree_compteurs_frame.winfo_children()[0]; tree_compteurs.delete(*tree_compteurs.get_children())
        for l in self.compteurs: tree_compteurs.insert('', 'end', values=list(l.values()))
        self.log(f"{len(self.compteurs)} lignes de consommation elec. chargées.")
        raw_eau = lh.get_log_content(self.path_eau_chauffage.get(), self)
        self.eau_chauffage_data = [] if not raw_eau else dp.parse_eau_chauffage_log(raw_eau)
        tree_eau = self.tree_eau_chauffage_frame.winfo_children()[0]; tree_eau.delete(*tree_eau.get_children())
        for l in self.eau_chauffage_data: tree_eau.insert('', 'end', values=list(l.values()))
        self.log(f"{len(self.eau_chauffage_data)} lignes de relevés eau/chauffage chargées.")
        self.locataires = dp.load_locataires_xlsx(self.path_xlsx.get())
        if not self.locataires:
            self.log("ERREUR: Fichier des locataires vide ou non chargé. Arrêt."); return
        tree_loc = self.tree_locataires_frame.winfo_children()[0]; tree_loc.delete(*tree_loc.get_children())
        for l in self.locataires: tree_loc.insert('', 'end', values=(l.get("Appartement"), l.get("Nom"), l.get("Prénom"), l.get("Email"), l.get("Adresse")))
        self.log(f"{len(self.locataires)} locataires chargés.");
        self.log("Calcul des factures en cours...")
        self.resultats = dp.calculate_all_invoices(self.tarifs, self.compteurs, self.locataires, self.log)
        self.log(f"Calculs terminés pour {len(self.resultats)} compteurs.")
        self.display_calculs()
        self.log("--- CHARGEMENT & CALCUL TERMINÉ ---"); self._set_vu(0)

    def display_calculs(self):
        self.tree_calc.delete(*self.tree_calc.get_children())
        for l in self.resultats: self.tree_calc.insert('', 'end', values=(l["Appartement"], l["Nom"], f"{l['HP_kwh']:.2f}", f"{l['HC_kwh']:.2f}", f"{l['Solaire_kwh']:.2f}",f"{l['Montant_HP']:.2f}", f"{l['Montant_HC']:.2f}", f"{l['Montant_Solaire']:.2f}",f"{l['Abonnement']:.2f}", f"{l['Total']:.2f}"))
        self.tree_tarif.delete(*self.tree_tarif.get_children())
        if self.tarifs and self.tarifs.get('periode'):
            prix_total = dp.calcule_prix_total_kwh(self.tarifs)
            tarif_display_data = {"Prix total HP": f"{prix_total['Prix total HP']:.4f}","Prix total HC": f"{prix_total['Prix total HC']:.4f}", "Prix solaire": f"{prix_total['Prix solaire']:.4f}", "--- Composants Elec. ---": "---", "Énergie HP": f"{self.tarifs['HP_energie']:.4f}","Énergie HC": f"{self.tarifs['HC_energie']:.4f}","Acheminement HP": f"{self.tarifs['HP_acheminement']:.4f}","Acheminement HC": f"{self.tarifs['HC_acheminement']:.4f}","Swissgrid": f"{self.tarifs['Swissgrid']:.4f}"}
            for k in CONFIG["TAXES_ET_FRAIS"]: tarif_display_data[k] = f"{self.tarifs.get(k, 0):.4f}"
            tarif_display_data.update({"--- Frais Fixes Elec. ---": "---","Abonnement mensuel Elec.": f"{self.tarifs.get('Abonnement mensuel',0):.2f} CHF","--- Frais Eau ---": "---","Finance fixe Eau": f"{self.tarifs.get('eau_finance_fixe', 0):.2f} CHF","Consommation Eau (CHF)": f"{self.tarifs.get('eau_consommation', 0):.2f} CHF","Consommation Eau (m3)": f"{self.tarifs.get('eau_m3', 0)} m³","Taxe épuration Eau": f"{self.tarifs.get('eau_taxe_epuration', 0):.2f} CHF"})
            for key, val in tarif_display_data.items():
                tags = ('heading',) if key.startswith('---') else ()
                self.tree_tarif.insert('', 'end', values=(key, val), tags=tags)
            periode_lisible = f"Période de facturation : {utils.format_periode_lisible(self.tarifs.get('periode',''))}"
            self.lbl_periode_globale.config(text=periode_lisible)

    def gen_factures(self):
        if not self.resultats: messagebox.showerror("Erreur", "Aucun résultat à exporter."); return
        self.log("--- DÉBUT GÉNÉRATION PDF MENSUELS ---"); periode = self.tarifs.get('periode','inconnu'); outdir = os.path.join(self.dir_out.get(), periode)
        facturables = [l for l in self.resultats if "PAC" not in l.get('Appartement','') and "Comm" not in l.get('Appartement','')]
        total = len(facturables); self.progress_bar.config(maximum=total); self.progress_bar['value'] = 0
        monthly_data = []
        for i, l in enumerate(facturables):
            self.progress_label.config(text=f"Génération facture {i+1}/{total}..."); self.progress_bar['value'] = i + 1; self.update_idletasks()
            loc = {"Nom": l["Nom"], "Prénom": l["Prénom"], "Adresse": l.get("Adresse"), "Appartement": l["Appartement"]}
            fe.export_facture_pdf(outdir, periode, loc, l, self.tarifs); monthly_data.append({'appartement': l['Appartement'], 'nom': l['Nom'], 'prenom': l['Prénom'], 'total': l['Total'], 'periode': periode})
        with open(os.path.join(outdir, 'monthly_data.json'), 'w', encoding='utf-8') as f: json.dump(monthly_data, f, indent=2, ensure_ascii=False)
        self.progress_label.config(text="Terminé !"); self.progress_bar['value'] = 0; self.update_idletasks()
        self.log(f"Factures PDF mensuelles générées dans : {outdir}"); self.log("--- GÉNÉRATION PDF TERMINÉE ---"); self.open_directory(outdir)

    def gen_quarterly_invoices(self, prepare_email=False):
        self.log("--- DÉBUT FACTURATION MULTI-MOIS ---")
        if not self.locataires: messagebox.showerror("Erreur", "Veuillez charger les données des locataires."); return
        
        dialog = QuarterlySelectionDialog(self, self.dir_out.get()); selected_dirs = dialog.result
        if not selected_dirs: self.log("Opération annulée par l'utilisateur."); return

        self.log(f"Dossiers sélectionnés: {', '.join(os.path.basename(d) for d in sorted(selected_dirs))}"); quarterly_data = {}
        for d in sorted(selected_dirs):
            json_path = os.path.join(d, 'monthly_data.json')
            if os.path.exists(json_path):
                with open(json_path, 'r', encoding='utf-8') as f:
                    for record in json.load(f):
                        apt = record['appartement']
                        if apt not in quarterly_data: quarterly_data[apt] = {'details': [], 'total': 0, 'locataire_info': next((l for l in self.locataires if l['Appartement'] == apt), None)}
                        quarterly_data[apt]['details'].append(record); quarterly_data[apt]['total'] += record['total']
            else: self.log(f"Avertissement: Fichier monthly_data.json non trouvé dans {d}")
        
        if not quarterly_data: self.log("Aucune donnée mensuelle trouvée."); return
        
        periods = sorted([os.path.basename(d) for d in selected_dirs]); periode_str_machine = f"{periods[0]}" if len(periods) == 1 else f"{periods[0]}_a_{periods[-1]}"
        start_period = utils.format_periode_lisible(periods[0])
        if len(periods) == 1: periode_str_lisible = start_period
        else:
            end_period = utils.format_periode_lisible(periods[-1]); start_month, start_year = start_period.split(); end_month, end_year = end_period.split()
            periode_str_lisible = f"{start_month} à {end_month} {start_year}" if start_year == end_year else f"{start_period} à {end_period}"
        
        outdir_name = f"Facture_{periode_str_machine}"; outdir = os.path.join(self.dir_out.get(), outdir_name); utils.ensure_dir(outdir)
        
        drafts_folder = None
        target_account = None
        if prepare_email:
            if sys.platform != "win32" or not PYWIN32_AVAILABLE:
                messagebox.showwarning("Fonctionnalité limitée", "La création de brouillons Outlook n'est disponible que sur Windows avec pywin32 installé.")
            else:
                try:
                    self.log("Connexion à l'application Outlook...")
                    try:
                        outlook_app = win32.GetActiveObject('outlook.application')
                        self.log("Connecté à une instance d'Outlook existante.")
                    except:
                        self.log("Aucune instance d'Outlook active trouvée. Démarrage d'une nouvelle instance...")
                        outlook_app = win32.Dispatch('outlook.application')
                        # Ajout d'une attente pour l'initialisation
                        time.sleep(5)
                        
                    namespace = outlook_app.GetNamespace("MAPI")
                    
                    sender_email = "alain@thieb.ch"
                    for account in namespace.Accounts:
                        if account.SmtpAddress.lower() == sender_email.lower():
                            target_account = account
                            break
                    
                    if target_account:
                        drafts_folder = target_account.DeliveryStore.GetDefaultFolder(16) # 16 = olFolderDrafts
                        self.log(f"Dossier 'Brouillons' du compte {sender_email} trouvé.")
                    else:
                        messagebox.showerror("Erreur Outlook", f"Le compte expéditeur '{sender_email}' est introuvable dans Outlook. L'opération est annulée.")
                        return
                except Exception as e:
                    messagebox.showerror("Erreur Outlook", f"Impossible de démarrer ou de contrôler Outlook.\nErreur: {e}")
                    return

        total = len(quarterly_data); self.progress_bar.config(maximum=total); self.progress_bar['value'] = 0
        for i, (apt, data) in enumerate(quarterly_data.items()):
            self.progress_label.config(text=f"Traitement de {apt} ({i+1}/{total})..."); self.progress_bar['value'] = i + 1; self.update_idletasks()
            locataire = data.get('locataire_info')
            if not locataire: self.log(f"Avertissement: Infos locataire pour {apt} non trouvées."); continue
            
            recap_pdf_path = fe.export_quarterly_invoice_pdf(outdir, locataire, data['details'], utils.arrondi_5_centimes(data['total']), periode_str_machine, periode_str_lisible, self)
            
            if prepare_email and drafts_folder and locataire.get("Email") and locataire.get("Email") != "N/A":
                attachments = [recap_pdf_path] + [os.path.join(self.dir_out.get(), d['periode'], f"Facture_{apt}_{d['periode']}.pdf") for d in data['details'] if os.path.exists(os.path.join(self.dir_out.get(), d['periode'], f"Facture_{apt}_{d['periode']}.pdf"))]
                subject = f"Facture d'électricité - Période {periode_str_lisible}"
                body = f"Bonjour {locataire['Prénom']},\n\nVeuillez trouver ci-joint votre facture d'électricité pour la période de {periode_str_lisible}, ainsi que les décomptes mensuels correspondants.\n\nMeilleures salutations,\n{CONFIG['EXPEDITEUR_NOM']}"
                
                fe.create_outlook_draft(drafts_folder, target_account, locataire["Email"], subject, body, attachments, self)
                self.log(f"  -> Brouillon Outlook sauvegardé pour {apt}")

        self.progress_label.config(text="Terminé !"); self.progress_bar['value'] = 0
        if prepare_email:
            self.log("Brouillons sauvegardés dans Outlook. Vous pouvez les ouvrir et les envoyer.")
        else:
            self.log(f"Factures PDF générées dans: {outdir}")
            self.open_directory(outdir)
        self.log("--- OPÉRATION TERMINÉE ---")

    def prepare_emails(self): 
        self.gen_quarterly_invoices(prepare_email=True)

    def export_historique(self):
        if not self.resultats: messagebox.showerror("Erreur", "Aucun résultat à exporter."); return
        self.log("--- DÉBUT EXPORT HISTORIQUE ---"); periode = self.tarifs.get('periode','inconnu'); annee = periode.split("-")[0]; dir_annuel = os.path.join(self.dir_out.get(), annee)
        try:
            fe.export_historique_excel(dir_annuel, periode, self.resultats); self.log(f"Export historique mis à jour dans: {dir_annuel}")
            self.open_directory(dir_annuel); self._set_vu(5)
        except Exception as e: self.log(f"ERREUR lors de l'export historique: {e}"); messagebox.showerror("Erreur", f"Impossible d'exporter l'historique:\n{e}")
        self.log("--- EXPORT HISTORIQUE TERMINÉ ---")

    def export_charges_annuelles(self):
        if not self.resultats or not self.tarifs: messagebox.showerror("Erreur", "Veuillez d'abord charger et calculer les données."); return
        self.log("--- DÉBUT EXPORT CHARGES ANNUELLES ---"); periode = self.tarifs.get('periode','inconnu'); annee = periode.split("-")[0]; dir_annuel = os.path.join(self.dir_out.get(), annee)
        try:
            fe.export_charges_annuelles_excel(self, dir_annuel, periode, self.resultats, self.eau_chauffage_data)
            self.log(f"Export des charges annuelles dans: {dir_annuel}"); self.open_directory(dir_annuel); self._set_vu(6)
        except Exception as e: self.log(f"ERREUR lors de l'export des charges annuelles: {e}"); messagebox.showerror("Erreur", f"Impossible d'exporter les charges annuelles:\n{e}")
        self.log("--- EXPORT CHARGES ANNUELLES TERMINÉ ---")

    def export_si_data(self):
        if not self.tarifs: messagebox.showerror("Erreur", "Veuillez d'abord charger un fichier PDF SI."); return
        self.log("--- DÉBUT EXPORT DONNÉES SI ---"); periode = self.tarifs.get('periode','inconnu'); annee = periode.split("-")[0]; dir_annuel = os.path.join(self.dir_out.get(), annee)
        try:
            fe.export_si_data_excel(self, dir_annuel, periode, self.tarifs)
            self.log(f"Export des données SI dans: {dir_annuel}"); self.open_directory(dir_annuel); self._set_vu(4)
        except Exception as e: self.log(f"ERREUR lors de l'export des données SI: {e}"); messagebox.showerror("Erreur", f"Impossible d'exporter les données SI:\n{e}")
        self.log("--- EXPORT DONNÉES SI TERMINÉ ---")

    def regenerer_compteurs(self):
        try:
            from config_manager import CONFIG
            import loxone_handler as lh
            url = CONFIG.get("LOXONE", {}).get("GENERATE_COUNTERS_URL")
            __ok = lh.trigger_generate_counters(url, parent=self)
            # place the 'vu' next to this button
            try:
                if __ok:
                    idx = None
                    for i, b in enumerate(getattr(self, 'buttons', [])):
                        try:
                            if b.cget('text') == 'Régénérer Compteurs Loxone':
                                idx = i; break
                        except Exception:
                            pass
                    if idx is None:
                        idx = 8
                    self._set_vu(idx)
            except Exception:
                pass
        except Exception as e:
            from tkinter import messagebox
            messagebox.showerror("Erreur", f"Echec lors de l'appel Loxone: {e}", parent=self)

    def nettoyer_logs_miniserver(self):
        if not messagebox.askyesno("Confirmation", "Ceci va SAUVEGARDER puis VIDER les logs sur le Miniserver.\nÊtes-vous sûr de vouloir continuer ?"):
            self.log("Opération de nettoyage des logs annulée."); return
        self.log("--- DÉBUT NETTOYAGE DES LOGS ---"); self.log("Sauvegarde des logs en cours...")
        backup_dir = os.path.join(self.dir_out.get(), "archives"); utils.ensure_dir(backup_dir)
        timestamp = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
        base_url = CONFIG["LOXONE"]["BASE_URL"]
        for log_path_remote in CONFIG["LOXONE"]["LOG_FILES_TO_CLEAR"]:
            log_filename = os.path.basename(log_path_remote); log_url = f"{base_url}/dev/fsget{log_path_remote}"
            self.log(f"Téléchargement de {log_filename}...")
            content = lh.get_log_content(log_url, self)
            if content:
                backup_filename = f"{log_filename.split('.')[0]}_{timestamp}.log"
                backup_filepath = os.path.join(backup_dir, backup_filename)
                with open(backup_filepath, 'w', encoding='utf-8') as f: f.write(content)
                self.log(f" -> Sauvegarde réussie : {backup_filepath}")
            else: self.log(f" -> Fichier {log_filename} est vide, pas de sauvegarde.")
        self.log("Vidage des logs sur le Miniserver..."); lh.vider_log_miniserver()
        self.log("✅ Fichiers log vidés sur le Miniserver !"); self._set_vu(7)

    def open_directory(self, path):
        utils.open_path(path)
        self.log(f"Ouverture de : {path}")

    def open_archives_directory(self):
        archives_dir = os.path.join(self.dir_out.get(), "archives"); utils.ensure_dir(archives_dir)
        self.open_directory(archives_dir)

    def reset_all(self):
        if not messagebox.askyesno("Confirmation", "Êtes-vous sûr de vouloir réinitialiser toutes les données chargées et calculées ?"): return
        self.tarifs, self.compteurs, self.locataires, self.resultats, self.eau_chauffage_data = {}, [], [], [], []
        self.tree_compteurs_frame.winfo_children()[0].delete(*self.tree_compteurs_frame.winfo_children()[0].get_children())
        self.tree_eau_chauffage_frame.winfo_children()[0].delete(*self.tree_eau_chauffage_frame.winfo_children()[0].get_children())
        self.tree_locataires_frame.winfo_children()[0].delete(*self.tree_locataires_frame.winfo_children()[0].get_children())
        self.tree_tarif.delete(*self.tree_tarif.get_children())
        self.tree_calc.delete(*self.tree_calc.get_children())
        self.tree_archives.delete(*self.tree_archives.get_children())
        self.tree_invoices.delete(*self.tree_invoices.get_children())
        self.logtxt.delete('1.0', tk.END)
        self.lbl_periode_globale.config(text="")
        self._reset_vus(); self.log("--- APPLICATION RÉINITIALISÉE ---")

    def open_si_portal(self):
        """Ouvre le portail SI dans le navigateur pour une interaction manuelle."""
        self.log("--- Ouverture du portail Yverdon Énergies ---")
        self.progress_label.config(text="Connexion au portail...")
        self.update_idletasks()
        
        try:
            id.open_portal_to_invoices_page()
            self.log("Navigateur ouvert. Vous pouvez interagir manuellement.")
        except Exception as e:
            messagebox.showerror("Erreur de Connexion", f"Impossible de se connecter au portail.\nErreur: {e}")
            self.log(f"ERREUR lors de l'ouverture du portail SI: {e}")
        finally:
            self.progress_label.config(text="")
        try:
            self.after(0, lambda: self.focus_set())
        except Exception:
            pass