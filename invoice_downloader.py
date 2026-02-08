# invoice_downloader.py

import undetected_chromedriver as uc
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import TimeoutException
from config_manager import CONFIG

def open_portal_to_invoices_page():
    """
    Ouvre le navigateur, se connecte au portail et navigue jusqu'à la page des factures.
    Le navigateur reste ouvert pour une interaction manuelle.
    """
    portal_config = CONFIG.get("YVERDON_ENERGIES_PORTAL", {})
    start_page_url = portal_config.get("LOGIN_URL")
    email = portal_config.get("EMAIL")
    password = portal_config.get("PASSWORD")
    invoices_page_url = "https://my.yverdon-energies.ch/ebp/invoice"

    if not all([start_page_url, email, password]):
        raise ValueError("Informations de connexion pour le portail manquantes dans config.json")

    options = uc.ChromeOptions()
    options.add_argument('--disable-gpu')
    options.add_argument('--window-size=1280,1024')
    
    # L'instance du driver est maintenant locale à la fonction
    driver = uc.Chrome(options=options, use_subprocess=True)
    wait = WebDriverWait(driver, 30)
    
    driver.get(start_page_url)
    
    # Séquence de connexion
    try:
        connect_button = wait.until(EC.element_to_be_clickable((By.XPATH, "//button[.//span[normalize-space()='Se connecter ici']]")))
        connect_button.click()

        username_field = wait.until(EC.visibility_of_element_located((By.ID, 'username')))
        username_field.send_keys(email)

        password_field = wait.until(EC.visibility_of_element_located((By.ID, 'password')))
        password_field.send_keys(password)
        
        login_button = wait.until(EC.element_to_be_clickable((By.ID, 'kc-login')))
        login_button.click()

        wait.until(EC.url_contains('/dashboard'))
        
        # Navigation finale vers la page des factures
        driver.get(invoices_page_url)
        
    except TimeoutException as e:
        # En cas d'échec de la connexion, on lève une erreur claire
        raise Exception(f"La connexion automatique a échoué. Vérifiez les identifiants ou le site. Détail : {e}")
    
    # On ne ferme pas le driver pour laisser l'utilisateur interagir avec la page.