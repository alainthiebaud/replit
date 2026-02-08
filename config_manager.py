# config_manager.py
import json
import sys
import os

ASSETS_DIR = "assets"
CONFIG_FILE_PATH = os.path.join(ASSETS_DIR, "config.json")

try:
    with open(CONFIG_FILE_PATH, 'r', encoding='utf-8') as f:
        CONFIG = json.load(f)
except FileNotFoundError:
    print(f"ERREUR CRITIQUE: Le fichier '{CONFIG_FILE_PATH}' est introuvable.")
    sys.exit()
except json.JSONDecodeError:
    print(f"ERREUR CRITIQUE: Le fichier '{CONFIG_FILE_PATH}' est mal formaté ou corrompu.")
    sys.exit()

import sys

def _find_config_json():
    candidates = []
    try:
        # 1) CWD/assets/config.json
        candidates.append(os.path.join(os.getcwd(), "assets", "config.json"))
        # 2) à côté de ce fichier (projet root)
        here = os.path.dirname(os.path.abspath(__file__))
        candidates.append(os.path.join(here, "assets", "config.json"))
        # 3) parents (au cas où le code est dans un sous-dossier)
        for up in range(1, 4):
            base = os.path.abspath(os.path.join(here, *([".."] * up)))
            candidates.append(os.path.join(base, "assets", "config.json"))
        # 4) dossier du script lancé (main.py ou exécutable)
        if sys.argv:
            base = os.path.dirname(os.path.abspath(sys.argv[0]))
            candidates.append(os.path.join(base, "assets", "config.json"))
        # 5) mode PyInstaller
        if getattr(sys, "_MEIPASS", None):
            base = sys._MEIPASS
            candidates.append(os.path.join(base, "assets", "config.json"))
    except Exception:
        pass

    for p in candidates:
        if os.path.isfile(p):
            return p
    # Message d'erreur plus clair
    raise FileNotFoundError("assets/config.json introuvable. Chemins testés:\n" + "\n".join(candidates))
