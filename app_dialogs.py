# app_dialogs.py
import tkinter as tk
import ttkbootstrap as ttk
from ttkbootstrap.constants import *
from tkinter import messagebox
import os
import re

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
        
        try:
            subdirs = os.listdir(self.base_dir)
        except FileNotFoundError:
            messagebox.showerror("Erreur", f"Le dossier de sortie '{self.base_dir}' est introuvable.", parent=self)
            self.destroy()
            return

        valid_months = [os.path.join(self.base_dir, d) for d in sorted(subdirs, reverse=True) 
                        if os.path.isdir(os.path.join(self.base_dir, d)) 
                        and pattern.match(d) 
                        and os.path.exists(os.path.join(self.base_dir, d, 'monthly_data.json'))]
        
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