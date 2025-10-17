import logging
import os
import time
import requests
import pandas as pd
from datetime import datetime
from selenium import webdriver
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.chrome.service import Service as ChromeService
from webdriver_manager.chrome import ChromeDriverManager
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import TimeoutException
from selenium.webdriver.common.keys import Keys

# ========================================
# CONFIGURAÇÃO DE LOG
# ========================================

log_dir = "Log"
os.makedirs(log_dir, exist_ok=True)

timestamp = datetime.now().strftime("%d%m%Y_%H%M%S")
log_filename = os.path.join(log_dir, f"log_execucao_{timestamp}.log")

logger = logging.getLogger()
logger.setLevel(logging.INFO)

formatter = logging.Formatter("%(asctime)s [%(levelname)s] %(message)s")
file_handler = logging.FileHandler(log_filename, encoding="utf-8")
file_handler.setFormatter(formatter)
console_handler = logging.StreamHandler()
console_handler.setFormatter(formatter)

if not logger.handlers:
    logger.addHandler(file_handler)
    logger.addHandler(console_handler)
else:
    logger.handlers.clear()
    logger.addHandler(file_handler)
    logger.addHandler(console_handler)

logging.info(f"📄 Log iniciado: {log_filename}")

# ========================================
# FUNÇÃO DE LOGIN
# ========================================
def login(driver, username, password, max_attempts=3):
    logging.info("Iniciando processo de login...")
    driver.get("https://desafio-rpa-946177071851.us-central1.run.app")
    wait = WebDriverWait(driver, 15)

    for attempt in range(1, max_attempts + 1):
        try:
            logging.info(f"Tentativa {attempt} de login...")
            user_field = wait.until(EC.presence_of_element_located((By.XPATH, "//*[@id='username']")))
            user_field.clear()
            user_field.send_keys(username)

            pass_field = wait.until(EC.presence_of_element_located((By.XPATH, "//*[@id='password']")))
            pass_field.clear()
            pass_field.send_keys(password)

            login_button = wait.until(EC.element_to_be_clickable((By.XPATH, "//*[@id='loginBtn']")))
            login_button.click()

            try:
                msg_sucesso = wait.until(
                    EC.text_to_be_present_in_element((By.XPATH, "/html/body/div/div/div[1]"), "Login realizado com sucesso!")
                )
                if msg_sucesso:
                    logging.info("Login realizado com sucesso!")
                    return True
            except TimeoutException:
                pass

            try:
                erro_elem = driver.find_element(By.XPATH, "/html/body/div/div/div/div/div/div[2]/div")
                msg_erro = erro_elem.text.strip()
                if msg_erro:
                    logging.error(f"Erro de login detectado: {msg_erro}")
            except Exception:
                driver.get("https://desafio-rpa-946177071851.us-central1.run.app")
                wait = WebDriverWait(driver, 15)
                logging.warning("Nenhuma mensagem de erro detectada nesta tentativa.")
                logging.info("Reiniciando Navegador.")

        except Exception as e:
            logging.error(f"Falha na tentativa de login {attempt}: {e}")
        time.sleep(2)

    logging.critical("Falha após 3 tentativas de login.")
    return False

# ========================================
# DOWNLOAD PARA PASTA DOWNLOADS
# ========================================
def download_spreadsheet(driver, max_attempts=3, wait_time=3):
    logging.info("Iniciando processo de download da planilha...")

    download_url = "https://desafio-rpa-946177071851.us-central1.run.app/challenger/download"

    download_dir = os.path.join(os.getcwd(), "downloads")
    os.makedirs(download_dir, exist_ok=True)
    logging.info(f"Pasta de downloads definida em: {download_dir}")

    file_path = None

    session = requests.Session()
    for cookie in driver.get_cookies():
        session.cookies.set(cookie['name'], cookie['value'])

    for attempt in range(1, max_attempts + 1):
        try:
            logging.info(f"Tentativa {attempt}/{max_attempts} de download...")

            response = session.get(download_url, stream=True, timeout=30)
            content_type = response.headers.get("content-type", "")
            if response.status_code != 200 or "html" in content_type:
                logging.warning(f"Resposta inesperada (status {response.status_code}, tipo {content_type}).")
                continue

            content_disp = response.headers.get("content-disposition", "")
            if "filename=" in content_disp:
                filename = content_disp.split("filename=")[1].strip('"')
            else:
                filename = f"employees_{int(time.time())}.xlsx"

            file_path = os.path.join(download_dir, filename)

            with open(file_path, "wb") as f:
                for chunk in response.iter_content(chunk_size=8192):
                    if chunk:
                        f.write(chunk)

            previous_size = -1
            for _ in range(10):
                if os.path.exists(file_path):
                    size = os.path.getsize(file_path)
                    if size > 0 and size == previous_size:
                        break
                    previous_size = size
                time.sleep(wait_time)

            if os.path.getsize(file_path) > 1000:
                logging.info(f"Download concluído com sucesso: {file_path} ({os.path.getsize(file_path)} bytes)")
                return file_path
            else:
                logging.warning(f"Arquivo muito pequeno ({os.path.getsize(file_path)} bytes), pode estar incompleto: {file_path}")

        except Exception as e:
            logging.warning(f"Erro na tentativa {attempt}: {e}")
        time.sleep(wait_time)

    logging.critical("Falha ao baixar planilha após múltiplas tentativas.")
    return None

# ========================================
# LEITURA SEGURA DO EXCEL
# ========================================
def safe_read_excel(file_path):
    if not os.path.exists(file_path):
        logging.error(f"Arquivo não encontrado: {file_path}")
        return None
    size = os.path.getsize(file_path)
    if size == 0:
        logging.error(f"Arquivo vazio: {file_path}")
        return None
    try:
        with open(file_path, "rb") as f:
            header = f.read(1024)
    except Exception as e:
        logging.error(f"Erro ao abrir arquivo: {e}")
        return None
    if b"<html" in header.lower():
        logging.error("Arquivo baixado é HTML, não uma planilha válida.")
        return None
    try:
        df = pd.read_excel(file_path, engine="openpyxl")
        logging.info("Planilha lida com sucesso.")
        return df
    except Exception as e:
        logging.error(f"Erro ao ler planilha: {e}")
        return None

# ========================================
# REGISTRO DINÂMICO
# ========================================
def register_employees_dynamic(driver, file_path):
    logging.info(f"Lendo planilha: {file_path}")
    df = safe_read_excel(file_path)
    if df is None:
        logging.critical("Falha ao carregar a planilha. Abortando.")
        return

    wait = WebDriverWait(driver, 10)
    register_page_button = wait.until(
        EC.element_to_be_clickable((By.XPATH, "/html/body/div/div/div[4]/div[2]/div/div/a"))
    )
    register_page_button.click()
    time.sleep(1)

    iframes = driver.find_elements(By.TAG_NAME, "iframe")
    if iframes:
        driver.switch_to.frame(iframes[0])

    container = wait.until(EC.presence_of_element_located((By.XPATH, "/html/body/div")))
    form = container.find_element(By.TAG_NAME, "form")

    for index, row in df.iterrows():
        try:
            logging.info(f"Cadastrando funcionário(a): {row['Nome']} {row['Sobrenome']}")
            labels = form.find_elements(By.TAG_NAME, "label")
            for label in labels:
                label_text = (label.text or "").strip().lower()
                label_for = label.get_attribute("for")
                if not label_for:
                    continue
                try:
                    input_elem = form.find_element(By.ID, label_for)
                except:
                    continue
                if "nome" in label_text and "sobrenome" not in label_text:
                    driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", label)
                    input_elem.send_keys(row['Nome'])
                elif "sobrenome" in label_text:
                    driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", label)
                    input_elem.send_keys(row['Sobrenome'])
                elif "email" in label_text:
                    driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", label)
                    input_elem.send_keys(row['Email'])
                elif "telefone" in label_text:
                    driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", label)
                    input_elem.send_keys(row['Telefone'])
                elif "empresa" in label_text:
                    driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", label)
                    input_elem.send_keys(row['Empresa'])
                elif "cargo" in label_text:
                    driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", label)
                    input_elem.send_keys(row['Cargo'])
                elif "endereço" in label_text or "endereco" in label_text:
                    driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", label)
                    input_elem.send_keys(row['Endereço'])

            buttons = form.find_elements(By.TAG_NAME, "button")
            for btn in buttons:
                btn_text = (btn.text or "").strip().lower()
                if "cadastrar funcionário" in btn_text or "cadastrar funcionario" in btn_text:
                    driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", btn)
                    time.sleep(0.5)
                    driver.execute_script("arguments[0].click();", btn)
                    break

            try:
                msg_sucesso = wait.until(
                    EC.text_to_be_present_in_element((By.XPATH, "/html/body/div/div"), "cadastrado com sucesso")
                )
                if msg_sucesso:
                    driver.execute_script("window.scrollTo(0, 0);")
                    driver.refresh()
                    time.sleep(1)
                    iframes = driver.find_elements(By.TAG_NAME, "iframe")
                    if iframes:
                        driver.switch_to.frame(iframes[0])
                    form = wait.until(EC.presence_of_element_located((By.TAG_NAME, "form")))
                    logging.info("Funcionário(a) cadastrado(a) com sucesso!")
            except TimeoutException:
                logging.error(f"Erro ao cadastrar {row['Nome']} {row['Sobrenome']}")

        except Exception as e:
            driver.execute_script("window.scrollTo(0, 0);")
            driver.refresh()
            iframes = driver.find_elements(By.TAG_NAME, "iframe")
            if iframes:
                driver.switch_to.frame(iframes[0])
            form = wait.until(EC.presence_of_element_located((By.TAG_NAME, "form")))
            continue

    driver.switch_to.default_content()
    try:
        driver.get("https://desafio-rpa-946177071851.us-central1.run.app/auth/logout")
        logging.info("Logout realizado com sucesso.")
    except Exception as e:
        logging.error(f"Erro ao efetuar logoff: {e}")
        logging.warning("Não foi possível realizar logout.")

# ========================================
# FUNÇÃO PRINCIPAL
# ========================================
def main():
    logging.info("Iniciando processo RPA...")
    username = "nelson.diniz"
    password = "avbi7ffrazXAvw10Rlai"

    options = Options()
    options.add_argument("--start-maximized")
    options.add_argument("--no-sandbox")
    options.add_argument("--disable-dev-shm-usage")
    options.add_argument("--disable-gpu")
    options.add_argument("--disable-extensions")

    driver = webdriver.Chrome(service=ChromeService(ChromeDriverManager().install()), options=options)

    try:
        if not login(driver, username, password):
            raise Exception("Falha no login após 3 tentativas.")

        file_path = download_spreadsheet(driver)
        if not file_path:
            raise Exception("Download da planilha falhou.")

        register_employees_dynamic(driver, file_path)
    except Exception as e:
        logging.error(f"Erro inesperado: {e}")
    finally:
        logging.info("Encerrando processo RPA e fechando navegador.")
        driver.quit()

# ========================================
# EXECUÇÃO
# ========================================
if __name__ == "__main__":
    main()
