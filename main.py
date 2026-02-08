import os, sys
# Assure que les chemins relatifs pointent sur le dossier du projet
try:
    os.chdir(os.path.dirname(os.path.abspath(__file__)))
except Exception:
    pass

# main.py
from app_ui import FacturationApp

if __name__ == "__main__":
    app = FacturationApp()
    app.mainloop()