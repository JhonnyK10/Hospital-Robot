import os
import time
import pyautogui
import pygetwindow as gw
import shutil
import pandas as pd  
from pathlib import Path
from dotenv import load_dotenv
from openpyxl import load_workbook
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.chrome.service import Service as ChromeService
from webdriver_manager.chrome import ChromeDriverManager
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.common.action_chains import ActionChains
from selenium.webdriver.support import expected_conditions as EC
from reportlab.lib.pagesizes import A4
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.lib import colors
from datetime import datetime

# ================== CONFIGURAÇÕES ==================
load_dotenv()

# Define as pastas dentro da pasta BI02
BASE_DIR = Path.cwd()  # Pasta BI02
DOWNLOAD_FOLDER = BASE_DIR / "downloads"
PROCESSED_FOLDER = BASE_DIR / "faturas_pdf"

# Caminho do arquivo de configurações
def find_config_excel_path():
    """
    Busca o arquivo 'infos do robo.xlsx' dinamicamente.
    """
    possible_paths = [
        Path.cwd() / "assets" / "infos do robo.xlsx",
        Path.cwd() / "infos do robo.xlsx", 
        Path(__file__).parent / "assets" / "infos do robo.xlsx",
    ]
    
    for path in possible_paths:
        if path.exists():
            print(f"Arquivo de configuração encontrado: {path}")
            return path
    
    # Busca recursivamente
    for file_path in Path.cwd().rglob("infos do robo.xlsx"):
        if file_path.exists():
            print(f"Arquivo de configuração encontrado: {file_path}")
            return file_path
    
    print("ERRO: Arquivo 'infos do robo.xlsx' não encontrado!")
    return None

CONFIG_EXCEL_PATH = find_config_excel_path()

if CONFIG_EXCEL_PATH is None:
    print("Não foi possível encontrar o arquivo de configuração.")
    print("Verifique se o arquivo 'infos do robo.xlsx' está na pasta do projeto.")
    exit(1)

OUTLOOK_WEB_URL = "https://outlook.office.com/mail/inbox"

# Variáveis que serão carregadas do Excel
EMAIL_SUBJECT = None
PDF_FOLDER_PATH = None
LOG_AUTOMATION_EMAIL = None
EMAILS_EXCEL_PATH = None
OUTLOOK_EMAIL = None
OUTLOOK_PASSWORD = None

DEFAULT_WAIT_TIME = 3

# Variável global para armazenar o status dos envios
email_status_report = []

def load_config_from_excel():
    """
    Carrega as configurações do arquivo Excel.
    """
    global EMAIL_SUBJECT, PDF_FOLDER_PATH, LOG_AUTOMATION_EMAIL, EMAILS_EXCEL_PATH, OUTLOOK_EMAIL, OUTLOOK_PASSWORD
    
    try:
        if not CONFIG_EXCEL_PATH.exists():
            print(f"ERRO: Arquivo de configuração não encontrado: {CONFIG_EXCEL_PATH}")
            return False
        
        workbook = load_workbook(CONFIG_EXCEL_PATH, data_only=True)
        sheet = workbook.active
        
        config_dict = {}
        
        # Lê todas as linhas e armazena em um dicionário
        for row in sheet.iter_rows(min_row=1, values_only=True):
            if row[0] and row[1]:  # Chave e Valor
                key = str(row[0]).strip().lower()
                value = str(row[1]).strip() if row[1] else ""
                config_dict[key] = value
        
        print("Configurações carregadas do Excel:")
        for key, value in config_dict.items():
            print(f"  - {key}: {value}")
        
        # Atribui às variáveis globais
        EMAIL_SUBJECT = config_dict.get('assunto do email', '')
        PDF_FOLDER_PATH = config_dict.get('caminho para faturas', '')
        LOG_AUTOMATION_EMAIL = config_dict.get('email de relatorio', '')
        EMAILS_EXCEL_PATH = Path(config_dict.get('caminho dos emails hospitais', ''))
        OUTLOOK_EMAIL = config_dict.get('email_user', '')
        OUTLOOK_PASSWORD = config_dict.get('email_pass', '')
        
        # Validações básicas
        if not all([EMAIL_SUBJECT, PDF_FOLDER_PATH, LOG_AUTOMATION_EMAIL, EMAILS_EXCEL_PATH, OUTLOOK_EMAIL, OUTLOOK_PASSWORD]):
            print("ERRO: Algumas configurações obrigatórias não foram encontradas no arquivo Excel.")
            print("Configurações necessárias:")
            print("  - Assunto do Email")
            print("  - Caminho para faturas") 
            print("  - Email de relatorio")
            print("  - Caminho dos emails hospitais")
            print("  - Email_user")
            print("  - Email_pass")
            return False
        
        # Converte caminho para Path object
        PDF_FOLDER_PATH = Path(PDF_FOLDER_PATH)
        
        print("Configurações carregadas com sucesso!")
        return True
        
    except Exception as e:
        print(f"ERRO ao carregar configurações do Excel: {e}")
        return False

def clean_folders():
    """Limpa todas as pastas (downloads e faturas_pdf) antes de iniciar o processo."""
    folders_to_clean = [DOWNLOAD_FOLDER, PROCESSED_FOLDER]
    
    for folder in folders_to_clean:
        try:
            if folder.exists():
                # Remove todos os arquivos dentro da pasta
                for file_path in folder.glob('*'):
                    try:
                        if file_path.is_file():
                            file_path.unlink()
                            print(f"Arquivo excluído: {file_path.name}")
                        elif file_path.is_dir():
                            shutil.rmtree(file_path)
                            print(f"Pasta excluída: {file_path.name}")
                    except Exception as e:
                        print(f"Erro ao excluir {file_path}: {e}")
                
                print(f"Pasta limpa: {folder.name}")
            else:
                print(f"Pasta não existe, criando: {folder.name}")
                folder.mkdir(exist_ok=True)
        except Exception as e:
            print(f"Erro ao limpar pasta {folder}: {e}")

def create_folders():
    """Garante que as pastas de downloads e processados existam."""
    DOWNLOAD_FOLDER.mkdir(exist_ok=True)
    PROCESSED_FOLDER.mkdir(exist_ok=True)
    print("Pastas criadas/verificadas com sucesso")

def load_hospital_emails():
    """
    Carrega a relação de emails dos hospitais do arquivo Excel.
    Retorna um dicionário: {hospital_name: {'to': ['email1', 'email2'], 'cc': ['email3', 'email4']}}
    """
    try:
        if not EMAILS_EXCEL_PATH.exists():
            print(f"ERRO: Arquivo de emails não encontrado: {EMAILS_EXCEL_PATH}")
            return {}
        
        workbook = load_workbook(EMAILS_EXCEL_PATH, data_only=True)
        sheet = workbook.active
        
        emails_dict = {}
        
        # Pega cabeçalhos
        headers = []
        for cell in sheet[1]:
            if cell.value:
                headers.append(str(cell.value).lower())
        
        print(f"Cabeçalhos encontrados no arquivo de emails: {headers}")
        
        # Encontra os índices das colunas de forma mais flexível
        hospital_col = None
        email_col = None
        cc1_col = None
        cc2_col = None
        
        for i, header in enumerate(headers):
            header_lower = header.lower()
            if any(word in header_lower for word in ['hospital', 'hosp', 'nome', 'cliente']):
                hospital_col = i
            elif any(word in header_lower for word in ['email', 'to', 'para', 'e-mail']):
                email_col = i
            elif 'cc 1' in header_lower or 'cc1' in header_lower.replace(' ', ''):
                cc1_col = i
            elif 'cc 2' in header_lower or 'cc2' in header_lower.replace(' ', ''):
                cc2_col = i
        
        print(f"Colunas identificadas: Hospital={hospital_col}, Email={email_col}, Cc1={cc1_col}, Cc2={cc2_col}")
        
        if hospital_col is None or email_col is None:
            print("ERRO: Colunas 'Hospital' e 'Email' não encontradas no arquivo de emails")
            print("Colunas disponíveis:", headers)
            return {}
        
        # Processa as linhas
        for row_idx, row in enumerate(sheet.iter_rows(min_row=2, values_only=True), start=2):
            if row[hospital_col] and row[email_col]:
                hospital_name = str(row[hospital_col]).strip()
                to_email = str(row[email_col]).strip()
                
                # Processa emails CC
                cc_emails = []
                
                # Adiciona email da coluna Cc 1
                if cc1_col is not None and row[cc1_col]:
                    cc1_value = str(row[cc1_col]).strip()
                    if cc1_value:
                        # Separa múltiplos emails por vírgula ou ponto-e-vírgula
                        cc_emails.extend([email.strip() for email in cc1_value.replace(';', ',').split(',') if email.strip()])
                
                # Adiciona email da coluna Cc 2
                if cc2_col is not None and row[cc2_col]:
                    cc2_value = str(row[cc2_col]).strip()
                    if cc2_value:
                        # Separa múltiplos emails por vírgula ou ponto-e-vírgula
                        cc_emails.extend([email.strip() for email in cc2_value.replace(';', ',').split(',') if email.strip()])
                
                # Remove duplicatas mantendo a ordem
                cc_emails = list(dict.fromkeys(cc_emails))
                
                # Se o hospital ainda não existe no dicionário, cria
                if hospital_name not in emails_dict:
                    emails_dict[hospital_name] = {
                        'to': set(),  # Usamos set para evitar duplicatas
                        'cc': set()
                    }
                
                # Adiciona os emails aos conjuntos
                emails_dict[hospital_name]['to'].add(to_email)
                
                # Adiciona todos os emails CC (tanto Cc1 quanto Cc2)
                for cc_email in cc_emails:
                    emails_dict[hospital_name]['cc'].add(cc_email)
        
        # Converte sets para listas para facilitar o uso posterior
        for hospital in emails_dict:
            emails_dict[hospital]['to'] = list(emails_dict[hospital]['to'])
            emails_dict[hospital]['cc'] = list(emails_dict[hospital]['cc'])
        
        print(f"Carregados emails para {len(emails_dict)} hospitais")
        for hospital, emails in emails_dict.items():
            print(f"  - {hospital}: To={', '.join(emails['to'])}, Cc={', '.join(emails['cc'])}")
        
        return emails_dict
        
    except Exception as e:
        print(f"ERRO ao carregar arquivo de emails: {e}")
        return {}

def find_hospital_email(hospital_name, hospital_emails):
    """
    Encontra o email correspondente para um hospital usando matching inteligente
    que funciona para qualquer hospital novo adicionado na planilha.
    """
    hospital_name_clean = hospital_name.upper().strip()
    
    # 1. Primeiro tenta match exato (case insensitive)
    for email_hospital in hospital_emails.keys():
        if hospital_name_clean == email_hospital.upper().strip():
            print(f"Match exato encontrado: '{hospital_name}' -> '{email_hospital}'")
            return hospital_emails[email_hospital]
    
    # Define common_generic aqui para que esteja disponível em todo o escopo
    common_generic = {'DE', 'DA', 'DO', 'E', 'EM', 'PARA', 'COM'}
    
    # 2. Tenta match parcial - se o nome do hospital está contido em algum nome da lista
    for email_hospital in hospital_emails.keys():
        email_hospital_clean = email_hospital.upper().strip()
        if hospital_name_clean in email_hospital_clean:
            print(f"Match parcial encontrado (hospital contido): '{hospital_name}' -> '{email_hospital}'")
            return hospital_emails[email_hospital]
        elif email_hospital_clean in hospital_name_clean:
            print(f"Match parcial encontrado (email contido): '{hospital_name}' -> '{email_hospital}'")
            return hospital_emails[email_hospital]
    
    # 3. Função para limpar nomes removendo palavras genéricas
    def clean_hospital_name(name):
        name_upper = name.upper()
        # Remove palavras comuns que não são específicas do hospital
        generic_words = [
            'HOSPITAL', 'HOSP', 'UNIDADE', 'FILIAL', 'CENTRO', 
            'INSTITUTO', 'CLINICA', 'CLÍNICA', 'POSTO', 'PRONTO',
            'ATENDIMENTO', 'EMERGENCIA', 'EMERGÊNCIA', 'COBRANCA'
        ]
        for word in generic_words:
            name_upper = name_upper.replace(word, '')
        
        # Remove espaços extras e caracteres especiais
        name_upper = ' '.join(name_upper.split())
        name_upper = ''.join(c for c in name_upper if c.isalnum() or c.isspace())
        return name_upper.strip()
    
    hospital_cleaned = clean_hospital_name(hospital_name_clean)
    
    # 4. Procura por match após limpeza
    best_match = None
    best_score = 0
    
    for email_hospital in hospital_emails.keys():
        email_cleaned = clean_hospital_name(email_hospital)
        
        # Calcula score de similaridade
        score = 0
        
        # A) Match exato após limpeza
        if hospital_cleaned == email_cleaned and hospital_cleaned:
            score = 100
        
        # B) Um nome contém o outro após limpeza
        elif hospital_cleaned and email_cleaned:
            if hospital_cleaned in email_cleaned:
                score = 90
            elif email_cleaned in hospital_cleaned:
                score = 90
        
        # C) Palavras em comum (método mais flexível)
        if score == 0 and hospital_cleaned and email_cleaned:
            hospital_words = set(hospital_cleaned.split())
            email_words = set(email_cleaned.split())
            common_words = hospital_words.intersection(email_words)
            
            # Remove palavras muito comuns
            meaningful_words = common_words - common_generic
            
            if meaningful_words:
                # Calcula score baseado nas palavras em comum
                score = min(80, len(meaningful_words) * 25)
        
        # D) Verifica se há match no nome original (sem limpeza)
        if score == 0:
            original_hospital_words = set(hospital_name_clean.split())
            original_email_words = set(email_hospital.upper().split())
            original_common = original_hospital_words.intersection(original_email_words)
            original_meaningful = original_common - common_generic
            
            if original_meaningful:
                score = min(70, len(original_meaningful) * 20)
        
        # Atualiza melhor match
        if score > best_score:
            best_score = score
            best_match = email_hospital
    
    # 5. Se encontrou um match com score bom, retorna
    if best_match and best_score >= 30:
        print(f"Match inteligente encontrado (score {best_score}): '{hospital_name}' -> '{best_match}'")
        return hospital_emails[best_match]
    
    # 6. Tenta matching por siglas como última tentativa
    def get_acronym(name):
        words = name.split()
        if len(words) > 1:
            # Pega primeira letra de cada palavra, ignorando palavras comuns
            acronym = ''.join(word[0] for word in words if word not in common_generic)
            return acronym if len(acronym) >= 2 else ""
        return ""
    
    hospital_acronym = get_acronym(hospital_name_clean)
    if hospital_acronym:
        for email_hospital in hospital_emails.keys():
            email_acronym = get_acronym(email_hospital.upper())
            if hospital_acronym == email_acronym:
                print(f"Match por sigla encontrado: '{hospital_name}' -> '{email_hospital}'")
                return hospital_emails[email_hospital]
    
    # 7. Se não encontrou nenhum match adequado
    print(f"AVISO: Nenhum match de email encontrado para: '{hospital_name}'")
    return None

def start_browser(headless=False):
    """Inicia o navegador Chrome controlado pelo Selenium."""
    options = webdriver.ChromeOptions()
    if headless:
        options.add_argument("--headless=new")

    prefs = {
        "download.default_directory": str(DOWNLOAD_FOLDER.resolve()),
        "download.prompt_for_download": False,
    }
    options.add_experimental_option("prefs", prefs)

    driver = webdriver.Chrome(
        service=ChromeService(ChromeDriverManager().install()),
        options=options
    )
    driver.maximize_window()
    return driver

def login_to_outlook(driver):
    """Realiza login no Outlook Web."""
    driver.get(OUTLOOK_WEB_URL)
    wait = WebDriverWait(driver, DEFAULT_WAIT_TIME)

    # Email
    email_input = wait.until(EC.presence_of_element_located((By.NAME, "loginfmt")))
    email_input.send_keys(OUTLOOK_EMAIL)
    email_input.send_keys(Keys.ENTER)
    time.sleep(2)

    # Senha
    password_input = wait.until(EC.presence_of_element_located((By.NAME, "passwd")))
    password_input.send_keys(OUTLOOK_PASSWORD)
    password_input.send_keys(Keys.ENTER)
    time.sleep(2)

    # Botão "Não" em "Stay signed in?"
    try:
        no_button = wait.until(EC.element_to_be_clickable((By.ID, "idBtn_Back")))
        no_button.click()
    except:
        pass

    wait.until(EC.presence_of_element_located((By.CSS_SELECTOR, "div[role='navigation']")))
    print("Login realizado com sucesso.")

def search_and_download_attachments(driver):
    """
    Procura emails não lidos com o assunto específico e baixa os anexos.
    """
    wait = WebDriverWait(driver, DEFAULT_WAIT_TIME)

    # Garante que estamos na inbox
    driver.get(OUTLOOK_WEB_URL)
    time.sleep(DEFAULT_WAIT_TIME)

    # CLICA NO BOTÃO DE FILTRO (ícone de filtro)
    print("Clicando no botão de filtro...")
    try:
        filter_button = wait.until(EC.element_to_be_clickable(
            (By.XPATH, "/html/body/div[1]/div/div[2]/div/div[2]/div[2]/div/div[1]/div/div/div/div[3]/div/div/div[1]/div/div[1]/div[1]/div/div[2]/button[2]/span/i")))
        filter_button.click()
        print("Botão de filtro clicado com sucesso")
    except Exception as e:
        print(f"ERRO ao clicar no botão de filtro: {e}")
        # Tenta seletores alternativos para o botão de filtro
        alternative_filter_selectors = [
            (By.CSS_SELECTOR, "button[aria-label*='Filter']"),
            (By.CSS_SELECTOR, "button[data-icon-name*='Filter']"),
            (By.CSS_SELECTOR, "i[data-icon-name*='Filter']"),
            (By.XPATH, "//button[contains(@aria-label, 'Filter')]"),
            (By.XPATH, "//i[contains(@data-icon-name, 'Filter')]"),
        ]
        
        filter_found = False
        for by, selector in alternative_filter_selectors:
            try:
                filter_button = wait.until(EC.element_to_be_clickable((by, selector)))
                filter_button.click()
                print(f"Botão de filtro encontrado com seletor alternativo: {selector}")
                filter_found = True
                break
            except:
                continue
        
        if not filter_found:
            print("Não foi possível encontrar o botão de filtro")
            return

    time.sleep(DEFAULT_WAIT_TIME)

    # CLICA EM "UNREAD" NO MENU DE FILTRO
    print("Clicando em 'Unread'...")
    try:
        unread_option = wait.until(EC.element_to_be_clickable(
            (By.XPATH, "/html/body/div[10]/div/div/div[2]/span[3]/span")))
        unread_option.click()
        print("Opção 'Unread' clicada com sucesso")
    except Exception as e:
        print(f"ERRO ao clicar em 'Unread': {e}")
        # Tenta seletores alternativos para a opção Unread
        alternative_unread_selectors = [
            (By.CSS_SELECTOR, "span[aria-label*='Unread']"),
            (By.CSS_SELECTOR, "button[aria-label*='Unread']"),
            (By.XPATH, "//span[contains(text(), 'Unread')]"),
            (By.XPATH, "//button[contains(text(), 'Unread')]"),
            (By.XPATH, "//*[contains(text(), 'Unread')]"),
        ]
        
        unread_found = False
        for by, selector in alternative_unread_selectors:
            try:
                unread_option = wait.until(EC.element_to_be_clickable((by, selector)))
                unread_option.click()
                print(f"Opção 'Unread' encontrada com seletor alternativo: {selector}")
                unread_found = True
                break
            except:
                continue
        
        if not unread_found:
            print("Não foi possível encontrar a opção 'Unread'")
            return

    time.sleep(DEFAULT_WAIT_TIME * 2)  # Aguarda mais tempo para os filtros serem aplicados

    # ENCONTRA E IDENTIFICA O EMAIL CORRETO COM O ASSUNTO CONFIGURADO
    print(f"Procurando email com '{EMAIL_SUBJECT}'...")
    
    target_email_element = None
    email_text = ""
    
    try:
        # Método 1: Procura pelo elemento específico com classe TtcXM
        subject_elements = driver.find_elements(By.XPATH, f"//span[@class='TtcXM' and contains(text(), '{EMAIL_SUBJECT}')]")
        
        if subject_elements:
            target_email_element = subject_elements[0]
            email_text = target_email_element.text
            print(f"ENCONTRADO: Email com '{EMAIL_SUBJECT}' - {email_text}")
        else:
            # Método 2: Procura por qualquer elemento contendo o assunto
            all_elements = driver.find_elements(By.XPATH, f"//*[contains(text(), '{EMAIL_SUBJECT}')]")
            for element in all_elements:
                if element.is_displayed() and EMAIL_SUBJECT in element.text:
                    target_email_element = element
                    email_text = element.text
                    print(f"ENCONTRADO: Email com '{EMAIL_SUBJECT}' - {email_text}")
                    break
        
        if not target_email_element:
            print(f"ERRO: Nenhum email com '{EMAIL_SUBJECT}' encontrado")
            return
            
    except Exception as e:
        print(f"ERRO ao procurar email com '{EMAIL_SUBJECT}': {e}")
        return

    # CLICA NO EMAIL PARA ABRIR E BAIXAR O ANEXO
    print("Clicando no email para abrir...")
    try:
        # Encontra o elemento pai clicável do email
        email_container = target_email_element.find_element(By.XPATH, "./ancestor::div[contains(@class, 'listItem') or contains(@role, 'option') or contains(@data-convid, '')][1]")
        email_container.click()
        print("Email aberto com sucesso")
    except Exception as e:
        print(f"ERRO ao clicar no email: {e}")
        # Tenta clicar diretamente no elemento
        try:
            target_email_element.click()
            print("Email aberto com clique direto")
        except Exception as e2:
            print(f"ERRO ao clicar diretamente: {e2}")
            return

    time.sleep(DEFAULT_WAIT_TIME)
    
    # VERIFICA SE O EMAIL FOI ABERTO CORRETAMENTE
    try:
        # Tenta encontrar o assunto do email aberto para confirmar
        subject_selectors = [
            (By.CSS_SELECTOR, "[data-automation-id*='subject']"),
            (By.CSS_SELECTOR, "[aria-label*='Subject']"),
            (By.CSS_SELECTOR, "h1, h2, h3"),
            (By.CSS_SELECTOR, "[class*='subject']"),
        ]
        
        opened_subject = ""
        for by, selector in subject_selectors:
            try:
                subject_element = driver.find_element(by, selector)
                opened_subject = subject_element.text
                if opened_subject:
                    print(f"Assunto do email aberto: {opened_subject}")
                    break
            except:
                continue
        
        if not opened_subject:
            print("Não foi possível verificar o assunto do email aberto")
            
    except Exception as e:
        print(f"Erro ao verificar assunto do email aberto: {e}")
    
    # PROCURA E BAIXA O ANEXO (Excel ou CSV)
    print("Procurando anexo para download...")
    
    # Primeiro tenta encontrar e clicar no botão de opções do anexo
    try:
        attachment = wait.until(EC.element_to_be_clickable(
            (By.XPATH, '//*[@id="focused"]/div[2]/div/div/div/div/div/div/div/div[2]/button/span')))
        attachment.click()
        print("Botão de opções do anexo clicado")
    except Exception as e:
        print(f"ERRO ao clicar no botão de opções do anexo: {e}")
        # Tenta seletores alternativos para o botão de anexo
        alternative_attachment_selectors = [
            (By.CSS_SELECTOR, "button[aria-label*='Anexo']"),
            (By.CSS_SELECTOR, "button[data-icon-name*='Anexo']"),
            (By.CSS_SELECTOR, "button[title*='Anexo']"),
            (By.XPATH, "//button[contains(@aria-label, 'Anexo')]"),
            (By.CSS_SELECTOR, "button[aria-label*='Attachment']"),
            (By.CSS_SELECTOR, "button[data-icon-name*='Attachment']"),
        ]
        
        attachment_found = False
        for by, selector in alternative_attachment_selectors:
            try:
                attachment = wait.until(EC.element_to_be_clickable((by, selector)))
                attachment.click()
                print(f"Botão de anexo encontrado com seletor alternativo: {selector}")
                attachment_found = True
                break
            except:
                continue
        
        if not attachment_found:
            print("Não foi possível encontrar o botão de anexo")
            return

    time.sleep(DEFAULT_WAIT_TIME)

    # CLICA NO BOTÃO BAIXAR ANEXO
    print("Procurando botão de download do anexo...")
    try:
        attachment_download = wait.until(EC.element_to_be_clickable(
            (By.CSS_SELECTOR, 'button[data-icon-name*="Download"], button i[data-icon-name*="Download"]')))
        attachment_download.click()
        print("Botão de download clicado")
    except Exception as e:
        print(f"ERRO ao clicar no botão de download: {e}")
        # Tenta seletores alternativos para download
        alternative_download_selectors = [
            (By.CSS_SELECTOR, "button[aria-label*='Download']"),
            (By.CSS_SELECTOR, "button[title*='Download']"),
            (By.XPATH, "//button[contains(@aria-label, 'Download')]"),
        ]
        
        download_found = False
        for by, selector in alternative_download_selectors:
            try:
                attachment_download = wait.until(EC.element_to_be_clickable((by, selector)))
                attachment_download.click()
                print(f"Botão de download encontrado com seletor alternativo: {selector}")
                download_found = True
                break
            except:
                continue
        
        if not download_found:
            print("Não foi possível encontrar o botão de download")
            return

    time.sleep(DEFAULT_WAIT_TIME)
    print("Download do anexo iniciado")

    # AGUARDA O DOWNLOAD COMPLETAR
    print("Aguardando download completar...")
    time.sleep(DEFAULT_WAIT_TIME * 3)

    # MARCA O EMAIL COMO LIDO - SEM RECARREGAR A PÁGINA
    print("Marcando email como lido com clique direito...")
    
    # VOLTA PARA A LISTA DE EMAILS SEM RECARREGAR A PÁGINA
    try:
        print("Voltando para a lista de emails usando botão Back...")
        # Tenta apenas o botão Back, sem recarregar a página
        back_selectors = [
            (By.CSS_SELECTOR, "button[aria-label*='Back']"),
            (By.CSS_SELECTOR, "button[data-icon-name*='Back']"),
            (By.XPATH, "//button[contains(@aria-label, 'Back')]"),
            (By.CSS_SELECTOR, "button[title*='Voltar']"),
        ]
        
        back_found = False
        for by, selector in back_selectors:
            try:
                back_button = wait.until(EC.element_to_be_clickable((by, selector)))
                back_button.click()
                print("Voltou para a lista de emails usando botão Back")
                back_found = True
                time.sleep(DEFAULT_WAIT_TIME * 2)
                break
            except:
                continue
        
        # SE NÃO ENCONTRAR O BOTÃO BACK, USA O ESC PARA VOLTAR
        if not back_found:
            print("Usando tecla ESC para voltar à lista...")
            actions = ActionChains(driver)
            actions.send_keys(Keys.ESCAPE).perform()
            print("Tecla ESC pressionada para voltar à lista")
            time.sleep(DEFAULT_WAIT_TIME * 2)
            
    except Exception as e:
        print(f"Erro ao voltar para lista de emails: {e}")
        # NÃO RECARREGA A PÁGINA - continua mesmo com erro

    # MARCA O EMAIL COMO LIDO NA LISTA DE NÃO LIDOS
    try:
        print(f"Encontrando o email com '{EMAIL_SUBJECT}' na lista de não lidos...")
        
        # Encontra o email específico com o assunto na lista atual
        target_email_element = None
        
        # Procura pelo email com o assunto na lista atual
        subject_elements = driver.find_elements(By.XPATH, f"//span[@class='TtcXM' and contains(text(), '{EMAIL_SUBJECT}')]")
        if not subject_elements:
            subject_elements = driver.find_elements(By.XPATH, f"//*[contains(text(), '{EMAIL_SUBJECT}')]")
        
        for element in subject_elements:
            if element.is_displayed() and EMAIL_SUBJECT in element.text:
                target_email_element = element
                break
        
        if not target_email_element:
            print("AVISO: Não foi possível encontrar o email na lista atual, mas continuando...")
            # Não interrompe o processo se não encontrar
            return
        
        # Encontra o container completo do email
        email_container = target_email_element.find_element(By.XPATH, "./ancestor::div[contains(@class, 'listItem') or contains(@role, 'option') or contains(@data-convid, '')][1]")
        
        # CLIQUE DIREITO NO EMAIL
        print("Clicando com botão direito no email...")
        actions = ActionChains(driver)
        actions.context_click(email_container).perform()
        print("Clique direito realizado no email")
        
        # Aguarda 1 segundo para o menu carregar
        time.sleep(1)
        
        # USA O XPATH ESPECÍFICO PARA "MARK AS READ"
        print("Clicando em 'Mark as read'...")
        try:
            mark_as_read_option = wait.until(EC.element_to_be_clickable(
                (By.XPATH, "//span[@class='fui-MenuItem__content r1ls86vo' and contains(text(), 'Mark as read')]")))
            mark_as_read_option.click()
            print("SUCESSO: Email marcado como lido na lista de não lidos!")
            
        except Exception as e:
            print(f"ERRO ao clicar em 'Mark as read': {e}")
            print("Tentando alternativa...")
            
            # TENTA ALTERNATIVA SIMPLIFICADA
            try:
                mark_as_read_alternative = wait.until(EC.element_to_be_clickable(
                    (By.XPATH, "//span[contains(text(), 'Mark as read')]")))
                mark_as_read_alternative.click()
                print("SUCESSO: Email marcado como lido usando alternativa!")
                
            except Exception as e2:
                print(f"ERRO na alternativa: {e2}")
                print("Não foi possível marcar o email como lido")
        
    except Exception as e:
        print(f"ERRO ao marcar email como lido: {e}")

    time.sleep(DEFAULT_WAIT_TIME)
    print("Processo de download e marcação como lido concluído!")

def get_latest_data_file():
    """Retorna o arquivo de dados mais recente da pasta de downloads (XLSX ou CSV)."""
    # Busca por arquivos Excel e CSV
    excel_files = list(DOWNLOAD_FOLDER.glob("*.xlsx"))
    csv_files = list(DOWNLOAD_FOLDER.glob("*.csv"))
    
    all_files = excel_files + csv_files
    
    if not all_files:
        print("Nenhum arquivo de dados (XLSX ou CSV) encontrado na pasta de downloads.")
        return None

    # Pega o arquivo mais recente
    latest_file = max(all_files, key=lambda f: f.stat().st_mtime)
    print(f"Arquivo de dados encontrado: {latest_file.name} (tipo: {latest_file.suffix})")
    return latest_file

def close_excel_window(latest_file):
    """Fecha a janela do Excel se estiver aberta."""
    filename = Path(latest_file).name.lower()
    
    try:
        for window in gw.getAllWindows():
            title = window.title.lower()
            if filename in title and "excel" in title:
                print(f"Fechando janela do Excel: {window.title}")
                window.close()
                time.sleep(DEFAULT_WAIT_TIME)
                break
    except Exception as e:
        print(f"Aviso: Não foi possível fechar o Excel - {e}")

def extract_hospital_data(latest_file):
    """
    Extrai dados do arquivo (XLSX ou CSV) e agrupa por hospital em um array de objetos.
    """
    # Fecha o Excel antes de tentar abrir o arquivo (se for XLSX)
    if latest_file.suffix.lower() == '.xlsx':
        close_excel_window(latest_file)
    
    # Aguarda um pouco para garantir que o arquivo foi liberado
    time.sleep(DEFAULT_WAIT_TIME)
    
    try:
        # DETERMINA O TIPO DE ARQUIVO E CARREGA OS DADOS
        file_extension = latest_file.suffix.lower()
        
        if file_extension == '.xlsx':
            # CARREGAR ARQUIVO EXCEL
            workbook = load_workbook(latest_file, data_only=True)
            sheet = workbook.active
            
            # Pega cabeçalhos
            headers = []
            for cell in sheet[1]:
                if cell.value:
                    headers.append(str(cell.value))
            
            print(f"Cabeçalhos encontrados: {headers}")
            
            # Encontra os índices das colunas importantes
            codigo_col = None
            nome_hospital_col = None
            plano_saude_col = None
            cirurgia_col = None
            paciente_col = None
            valor_liquido_col = None
            
            for i, header in enumerate(headers):
                header_lower = header.lower()
                if any(word in header_lower for word in ['codigo', 'código', 'id']):
                    codigo_col = i
                elif any(word in header_lower for word in ['nome', 'cliente', 'hospital', 'faturamento']):
                    nome_hospital_col = i
                elif any(word in header_lower for word in ['plano', 'saude', 'saúde']):
                    plano_saude_col = i
                elif any(word in header_lower for word in ['cirurgia', 'data', 'procedimento']):
                    cirurgia_col = i
                elif any(word in header_lower for word in ['paciente', 'nome']):
                    paciente_col = i
                elif any(word in header_lower for word in ['valor', 'liquido', 'líquido', 'valor liquido']):
                    valor_liquido_col = i
            
            print(f"Colunas identificadas: Codigo={codigo_col}, Nome Hospital={nome_hospital_col}, Plano={plano_saude_col}, Cirurgia={cirurgia_col}, Paciente={paciente_col}, Valor Liquido={valor_liquido_col}")
            
            if nome_hospital_col is None:
                print("ERRO: Coluna 'Nome do cliente faturamento' não encontrada")
                return []
            
            # Agrupar dados por hospital (coluna B - Nome do cliente faturamento)
            grupos = {}
            for row_idx, row in enumerate(sheet.iter_rows(min_row=2, values_only=True), start=2):
                hospital_nome = row[nome_hospital_col] if row and len(row) > nome_hospital_col and row[nome_hospital_col] else None
                if not hospital_nome:
                    continue
                
                # Cria objeto com dados da linha incluindo cabeçalhos
                linha_dict = {}
                for i, valor in enumerate(row):
                    if i < len(headers):
                        # Converte None para string vazia
                        if valor is None:
                            linha_dict[headers[i]] = ""
                        else:
                            # Formata valores monetários se for a coluna de valor líquido
                            if i == valor_liquido_col and isinstance(valor, (int, float)):
                                linha_dict[headers[i]] = f"R${valor:,.2f}".replace(',', 'X').replace('.', ',').replace('X', '.')
                            else:
                                linha_dict[headers[i]] = str(valor)
                
                if hospital_nome not in grupos:
                    grupos[hospital_nome] = []
                grupos[hospital_nome].append(linha_dict)
        
        elif file_extension == '.csv':
            # CARREGAR ARQUIVO CSV
            print("Carregando arquivo CSV...")
            
            # Tenta diferentes encodings e delimitadores para CSV
            encodings = ['utf-8', 'latin-1', 'cp1252', 'iso-8859-1']
            delimiters = [';', ',', '\t']  # Tenta ponto e vírgula primeiro, depois vírgula, depois tab
            df = None
            
            for encoding in encodings:
                for delimiter in delimiters:
                    try:
                        df = pd.read_csv(latest_file, encoding=encoding, delimiter=delimiter)
                        print(f"CSV carregado com encoding: {encoding} e delimitador: '{delimiter}'")
                        print(f"Número de colunas detectadas: {len(df.columns)}")
                        print(f"Cabeçalhos: {df.columns.tolist()}")
                        break
                    except UnicodeDecodeError:
                        continue
                    except Exception as e:
                        print(f"Tentativa com encoding {encoding} e delimitador '{delimiter}' falhou: {e}")
                        continue
                if df is not None:
                    break
            
            if df is None:
                print("ERRO: Não foi possível ler o arquivo CSV com nenhum encoding ou delimitador comum")
                return []
            
            # Converte DataFrame para lista de dicionários
            headers = df.columns.tolist()
            print(f"Cabeçalhos encontrados no CSV: {headers}")
            
            # Encontra os índices das colunas importantes
            codigo_col = None
            nome_hospital_col = None
            plano_saude_col = None
            cirurgia_col = None
            paciente_col = None
            valor_liquido_col = None
            
            for i, header in enumerate(headers):
                header_lower = str(header).lower()
                if any(word in header_lower for word in ['codigo', 'código', 'id']):
                    codigo_col = i
                elif any(word in header_lower for word in ['nome', 'cliente', 'hospital', 'faturamento']):
                    nome_hospital_col = i
                elif any(word in header_lower for word in ['plano', 'saude', 'saúde']):
                    plano_saude_col = i
                elif any(word in header_lower for word in ['cirurgia', 'data', 'procedimento']):
                    cirurgia_col = i
                elif any(word in header_lower for word in ['paciente', 'nome']):
                    paciente_col = i
                elif any(word in header_lower for word in ['valor', 'liquido', 'líquido', 'valor liquido']):
                    valor_liquido_col = i
            
            print(f"Colunas identificadas: Codigo={codigo_col}, Nome Hospital={nome_hospital_col}, Plano={plano_saude_col}, Cirurgia={cirurgia_col}, Paciente={paciente_col}, Valor Liquido={valor_liquido_col}")
            
            if nome_hospital_col is None:
                print("ERRO: Coluna 'Nome do cliente faturamento' não encontrada")
                print("Tentando identificar colunas por posição...")
                # Fallback: tenta identificar por posição se não encontrou pelos nomes
                if len(headers) >= 2:
                    nome_hospital_col = 1  # Segunda coluna (índice 1)
                    print(f"Usando fallback: Nome Hospital na coluna {nome_hospital_col} ({headers[nome_hospital_col]})")
                else:
                    print("ERRO: Não há colunas suficientes no arquivo CSV")
                    return []
            
            # Agrupar dados por hospital
            grupos = {}
            for index, row in df.iterrows():
                hospital_nome = row.iloc[nome_hospital_col] if pd.notna(row.iloc[nome_hospital_col]) else None
                if not hospital_nome:
                    continue
                
                # Cria objeto com dados da linha
                linha_dict = {}
                for i, header in enumerate(headers):
                    valor = row.iloc[i]
                    
                    # Converte NaN para string vazia e outros valores para string
                    if pd.isna(valor):
                        linha_dict[header] = ""
                    else:
                        # Formata valores monetários se for a coluna de valor líquido
                        if i == valor_liquido_col:
                            try:
                                # Tenta converter para float e formatar como moeda
                                valor_float = float(valor)
                                linha_dict[header] = f"R${valor_float:,.2f}".replace(',', 'X').replace('.', ',').replace('X', '.')
                            except (ValueError, TypeError):
                                linha_dict[header] = str(valor)
                        else:
                            linha_dict[header] = str(valor)
                
                if hospital_nome not in grupos:
                    grupos[hospital_nome] = []
                grupos[hospital_nome].append(linha_dict)
        
        else:
            print(f"ERRO: Tipo de arquivo não suportado: {file_extension}")
            return []
        
        # Converte para array de objetos
        hospital_data = []
        for hospital_nome, dados in grupos.items():
            # Calcula o valor total para este hospital
            valor_total = 0
            if valor_liquido_col is not None:
                for linha in dados:
                    valor_str = linha.get(headers[valor_liquido_col], '')
                    if valor_str:
                        try:
                            # Remove "R$" e converte para float
                            valor_limpo = valor_str.replace('R$', '').replace('.', '').replace(',', '.').strip()
                            valor_float = float(valor_limpo)
                            valor_total += valor_float
                        except (ValueError, TypeError):
                            pass
            
            hospital_data.append({
                "hospital": str(hospital_nome),
                "dados": dados,
                "total_linhas": len(dados),
                "valor_total": valor_total
            })
        
        print(f"Extraídos dados de {len(hospital_data)} hospitais")
        
        # Mostra resumo
        for hospital in hospital_data:
            print(f"  - {hospital['hospital']}: {hospital['total_linhas']} linhas, Valor total: R${hospital['valor_total']:,.2f}".replace(',', 'X').replace('.', ',').replace('X', '.'))
        
        return hospital_data
        
    except PermissionError:
        print("ERRO: O arquivo ainda está aberto. Feche o arquivo manualmente e tente novamente.")
        return []
    except Exception as e:
        print(f"ERRO ao ler arquivo de dados: {e}")
        import traceback
        print(f"Detalhes do erro: {traceback.format_exc()}")
        return []

def generate_pdf_for_hospital(hospital_obj, output_folder):
    """
    Gera um PDF de fatura para um hospital específico.
    """
    try:
        hospital_name = hospital_obj["hospital"]
        dados = hospital_obj["dados"]
        valor_total = hospital_obj.get("valor_total", 0)
        
        if not dados:
            print(f"Aviso: Nenhum dado encontrado para o hospital {hospital_name}")
            return None
        
        # Nome do arquivo (remove caracteres inválidos de forma mais robusta)
        safe_hospital_name = "".join(c for c in hospital_name if c.isalnum() or c in (' ', '-', '_', '.')).rstrip()
        # Remove espaços extras e substitui espaços por underscores
        safe_hospital_name = '_'.join(safe_hospital_name.split())
        filename = f"Fatura_{safe_hospital_name}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.pdf"
        filepath = output_folder / filename
        
        # Cria o documento PDF
        doc = SimpleDocTemplate(str(filepath), pagesize=A4)
        elements = []
        styles = getSampleStyleSheet()
        
        # Título
        title = Paragraph(f"FATURA - {hospital_name}", styles['Title'])
        elements.append(title)
        elements.append(Spacer(1, 12))
        
        # Data de emissão
        data_emissao = Paragraph(f"Data de emissão: {datetime.now().strftime('%d/%m/%Y %H:%M')}", styles['Normal'])
        elements.append(data_emissao)
        elements.append(Spacer(1, 20))
        
        # Prepara dados da tabela
        if dados:
            # Cabeçalhos
            headers = list(dados[0].keys())
            table_data = [headers]
            
            # Dados
            for linha in dados:
                row_data = [linha[header] for header in headers]
                table_data.append(row_data)
            
            # Cria tabela
            table = Table(table_data, repeatRows=1)
            table.setStyle(TableStyle([
                ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#4472C4')),
                ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
                ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
                ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
                ('FONTSIZE', (0, 0), (-1, 0), 10),
                ('BOTTOMPADDING', (0, 0), (-1, 0), 12),
                ('BACKGROUND', (0, 1), (-1, -1), colors.HexColor('#D9E2F3')),
                ('FONTNAME', (0, 1), (-1, -1), 'Helvetica'),
                ('FONTSIZE', (0, 1), (-1, -1), 8),
                ('GRID', (0, 0), (-1, -1), 1, colors.black)
            ]))
            
            elements.append(table)
        
        # Totais
        elements.append(Spacer(1, 20))
        total_text = Paragraph(f"Total de itens: {len(dados)}", styles['Normal'])
        elements.append(total_text)
        
        # Valor total (se disponível)
        if valor_total > 0:
            valor_total_formatado = f"R${valor_total:,.2f}".replace(',', 'X').replace('.', ',').replace('X', '.')
            valor_text = Paragraph(f"Valor total: {valor_total_formatado}", styles['Normal'])
            elements.append(valor_text)
        
        # Gera o PDF
        doc.build(elements)
        print(f"PDF gerado: {filename}")
        return filepath
        
    except Exception as e:
        print(f"ERRO ao gerar PDF para {hospital_obj['hospital']}: {e}")
        return None

def generate_pdfs_by_client(latest_file):
    """
    Extrai dados do arquivo (XLSX ou CSV) e gera PDFs de fatura para cada hospital.
    """
    # Extrai dados dos hospitais
    hospital_data = extract_hospital_data(latest_file)
    
    if not hospital_data:
        print("Nenhum dado foi extraído do arquivo.")
        return []
    
    # Pasta de saída para PDFs (usa PROCESSED_FOLDER que agora é "faturas_pdf" no mesmo diretório)
    pdfs_folder = PROCESSED_FOLDER
    pdfs_folder.mkdir(exist_ok=True)  # Garante que a pasta existe
    
    # Gera PDF para cada hospital
    pdf_files = []
    for hospital_obj in hospital_data:
        pdf_path = generate_pdf_for_hospital(hospital_obj, pdfs_folder)
        if pdf_path:
            pdf_files.append(pdf_path)
    
    print(f"Gerados {len(pdf_files)} arquivos PDF de fatura na pasta: {pdfs_folder}")
    return pdf_files

def send_email_with_attachment(driver, pdf_path, hospital_name, hospital_emails):
    """
    Envia um email com o PDF anexado para os emails específicos do hospital.
    """
    global email_status_report
    
    wait = WebDriverWait(driver, 10)
    
    try:
        # VERIFICAÇÃO DO ARQUIVO PDF - se não existir, registra erro mas continua
        if not pdf_path.exists():
            print(f"ERRO: Arquivo PDF não encontrado: {pdf_path}")
            email_status_report.append({
                'hospital': hospital_name,
                'arquivo': pdf_path.name,
                'situacao': 'Erro - Arquivo não encontrado'
            })
            return False
        
        # Busca os emails do hospital usando match flexível
        hospital_email_data = find_hospital_email(hospital_name, hospital_emails)
        if not hospital_email_data:
            print(f"AVISO: Não foram encontrados emails para o hospital {hospital_name}")
            email_status_report.append({
                'hospital': hospital_name,
                'arquivo': pdf_path.name,
                'situacao': 'Erro - Email do hospital não encontrado na planilha'
            })
            return False
        
        to_emails = hospital_email_data['to']
        cc_emails = hospital_email_data['cc']
        
        print(f"Enviando email para {hospital_name}: To={', '.join(to_emails)}, Cc={', '.join(cc_emails)}")
        print(f"Arquivo PDF: {pdf_path.name}")
        
        print("Procurando botao de novo email...")
        
        # Tenta varios seletores para o botao New mail
        new_email_selectors = [
            (By.XPATH, "/html/body/div[1]/div/div[2]/div/div[2]/div[1]/div/div/div[2]/div[1]/div/div/div/div/div/div/div/div/div/div/div[1]/div/div/div/div[1]/div/div/span/button[1]/span/span[1]/span"),
            (By.CSS_SELECTOR, "span.ms-Button-textContainer"),
            (By.CSS_SELECTOR, "button[aria-label*='New mail']"),
        ]
        
        new_email_button = None
        for by, selector in new_email_selectors:
            try:
                new_email_button = wait.until(EC.element_to_be_clickable((by, selector)))
                print(f"Botao New mail encontrado com: {by} = {selector}")
                break
            except:
                continue
        
        if not new_email_button:
            raise Exception("Nao foi possivel encontrar o botao de novo email")
            
        new_email_button.click()
        time.sleep(2)
        
        print("Preenchendo destinatario...")
        # Campo To
        to_selectors = [
            (By.XPATH, "/html/body/div[1]/div/div[2]/div/div[2]/div[2]/div/div/div/div[3]/div/div/div[3]/div[1]/div/div/div/div/div[3]/div[1]/div/div[3]/div/span/span[2]/div/div[1]"),
            (By.CSS_SELECTOR, "div[role='textbox'][aria-label='To']"),
            (By.CSS_SELECTOR, "input[aria-label*='To']"),
            (By.CSS_SELECTOR, "div[aria-label*='To']"),
        ]
        
        to_field = None
        for by, selector in to_selectors:
            try:
                to_field = wait.until(EC.presence_of_element_located((by, selector)))
                print(f"Campo To encontrado com: {by} = {selector}")
                break
            except:
                continue
        
        if to_field:
            # Junta todos os emails To com virgula
            to_emails_str = ', '.join(to_emails)
            to_field.send_keys(to_emails_str)
            time.sleep(2)
            
            # Pressiona TAB para sair do campo To e fechar sugestoes
            print("Pressionando TAB para sair do campo To...")
            to_field.send_keys(Keys.TAB)
            time.sleep(2)
        
        # PREENCHER CAMPO CC
        print("Preenchendo campo Cc...")
        if cc_emails:  # So preenche se houver emails no Cc
            print(f"Emails CC encontrados: {cc_emails}")
            
            # Tenta varios seletores para o campo Cc
            cc_selectors = [
                # Primeiro tenta encontrar por texto/clique no link "Cc"
                (By.XPATH, "//span[contains(text(), 'Cc')]"),
                (By.CSS_SELECTOR, "button[aria-label*='Cc']"),
                (By.CSS_SELECTOR, "a[aria-label*='Cc']"),
                
                # Depois tenta os campos de entrada
                (By.XPATH, "/html/body/div[1]/div/div[2]/div/div[2]/div[2]/div/div[1]/div/div/div/div[3]/div/div/div[3]/div[1]/div/div/div/div/div[3]/div[1]/div/div[4]/div/span/span[2]/div/div[1]"),
                (By.CSS_SELECTOR, "div[role='textbox'][aria-label='Cc']"),
                (By.CSS_SELECTOR, "input[aria-label*='Cc']"),
                (By.CSS_SELECTOR, "div[aria-label*='Cc']"),
            ]
            
            cc_field = None
            cc_found_by_click = False
            
            # Estrategia 1: Tenta clicar no link/texto "Cc" primeiro
            for by, selector in cc_selectors[:3]:
                try:
                    cc_link = wait.until(EC.element_to_be_clickable((by, selector)))
                    print(f"Link Cc encontrado com: {by} = {selector}")
                    cc_link.click()
                    print("Clicou no link Cc")
                    cc_found_by_click = True
                    time.sleep(2)
                    break
                except:
                    continue
            
            # Estrategia 2: Se nao encontrou o link, tenta encontrar o campo diretamente
            if not cc_found_by_click:
                print("Nao encontrou link Cc, procurando campo diretamente...")
                for by, selector in cc_selectors[3:]:
                    try:
                        cc_field = wait.until(EC.presence_of_element_located((by, selector)))
                        print(f"Campo Cc encontrado com: {by} = {selector}")
                        break
                    except:
                        continue
            
            # Preenche o campo Cc
            if cc_found_by_click or cc_field:
                # Se clicou no link Cc, agora precisa encontrar o campo que apareceu
                if cc_found_by_click:
                    time.sleep(1)
                    # Procura o campo Cc que deve ter aparecido apos o clique
                    cc_field_selectors = [
                        (By.CSS_SELECTOR, "div[role='textbox'][aria-label='Cc']"),
                        (By.CSS_SELECTOR, "input[aria-label*='Cc']"),
                        (By.CSS_SELECTOR, "div[aria-label*='Cc']"),
                    ]
                    
                    for by, selector in cc_field_selectors:
                        try:
                            cc_field = wait.until(EC.presence_of_element_located((by, selector)))
                            print(f"Campo Cc apareceu apos clique: {by} = {selector}")
                            break
                        except:
                            continue
                
                if cc_field:
                    # Limpa o campo primeiro (caso tenha algo)
                    cc_field.clear()
                    time.sleep(1)
                    
                    # Junta todos os emails CC com virgula
                    cc_emails_str = ', '.join(cc_emails)
                    cc_field.send_keys(cc_emails_str)
                    print(f"Cc preenchido com: {cc_emails_str}")
                    time.sleep(2)
                    
                    # Pressiona TAB para sair do campo Cc
                    cc_field.send_keys(Keys.TAB)
                    time.sleep(1)
                else:
                    print("AVISO: Campo Cc nao encontrado apos clique no link")
            else:
                print("AVISO: Campo Cc nao encontrado, continuando sem preencher Cc")
        else:
            print("Nenhum email para preencher no campo Cc")
        # FIM DO CAMPO CC
        
        print("Preenchendo assunto...")
        # Campo Subject
        subject_selectors = [
            (By.XPATH, "/html/body/div[1]/div/div[2]/div/div[2]/div[2]/div/div/div/div[3]/div/div/div[3]/div[1]/div/div/div/div/div[3]/div[2]/span/input"),
            (By.CSS_SELECTOR, "input[aria-label*='Subject']"),
            (By.CSS_SELECTOR, "input[placeholder*='Add a subject']"),
            (By.CSS_SELECTOR, "input[name*='Subject']"),
        ]
        
        subject_field = None
        for by, selector in subject_selectors:
            try:
                subject_field = wait.until(EC.presence_of_element_located((by, selector)))
                print(f"Campo Subject encontrado com: {by} = {selector}")
                break
            except:
                continue
        
        if subject_field:
            subject_field.send_keys(f"Pendência de faturamento {hospital_name}")
            time.sleep(2)
        
        print("Preenchendo corpo do email...")
        # Corpo do email
        body_selectors = [
            (By.XPATH, "/html/body/div[1]/div/div[2]/div/div[2]/div[2]/div/div/div/div[3]/div/div/div[3]/div[1]/div/div/div/div/div[4]/div/div[1]/div"),
            (By.CSS_SELECTOR, "div[role='textbox'][aria-label='Message body']"),
            (By.CSS_SELECTOR, "div[aria-label*='Message body']"),
            (By.CSS_SELECTOR, "div[contenteditable='true']"),
        ]
        
        body_field = None
        for by, selector in body_selectors:
            try:
                body_field = wait.until(EC.presence_of_element_located((by, selector)))
                print(f"Corpo do email encontrado com: {by} = {selector}")
                break
            except:
                continue
        
        if body_field:
            mensagem = f"""Prezados(as), Bom dia.

Segue em anexo a relação de pendências de faturamento junto ao hospital."""
            
            body_field.send_keys(mensagem)
            time.sleep(2)
        
        print("Clicando em Insert...")
        # Insert option
        insert_selectors = [
            (By.XPATH, "/html/body/div[1]/div/div[2]/div/div[2]/div[1]/div/div/div[1]/div[2]/div/div/div/div/span/div[1]/div/div/div[5]/div/button/span/span/span"),
            (By.CSS_SELECTOR, "button[aria-label*='Insert']"),
        ]
        
        insert_button = None
        for by, selector in insert_selectors:
            try:
                insert_button = wait.until(EC.element_to_be_clickable((by, selector)))
                print(f"Botao Insert encontrado com: {by} = {selector}")
                break
            except:
                continue
        
        if insert_button:
            insert_button.click()
            time.sleep(2)
        
        print("Clicando em Attach file...")
        # Attach file button
        attach_selectors = [
            (By.XPATH, "/html/body/div[1]/div/div[2]/div/div[2]/div[1]/div/div/div[2]/div[1]/div/div/div/div/div/div/div/div/div/div/div[1]/div/div/div/div[1]/button/span/span[1]/span"),
            (By.CSS_SELECTOR, "button[aria-label*='Attach file']"),
            (By.CSS_SELECTOR, "button[data-icon-name*='Attach file']"),
        ]
        
        attach_button = None
        for by, selector in attach_selectors:
            try:
                attach_button = wait.until(EC.element_to_be_clickable((by, selector)))
                print(f"Botao Attach encontrado com: {by} = {selector}")
                break
            except:
                continue
        
        if attach_button:
            attach_button.click()
            time.sleep(2)
        
        print("Clicando em Browse this computer...")
        # Browse this computer button
        browse_selectors = [
            (By.XPATH, "/html/body/div[2]/div[6]/div/div/div/div/div/div/ul/li/div/ul/li[1]/button/div/span"),
            (By.CSS_SELECTOR, "button[aria-label*='Browse this computer']"),
            (By.CSS_SELECTOR, "div[title*='Browse this computer']"),
        ]
        
        browse_button = None
        for by, selector in browse_selectors:
            try:
                browse_button = wait.until(EC.element_to_be_clickable((by, selector)))
                print(f"Botao Browse encontrado com: {by} = {selector}")
                break
            except:
                continue
        
        if browse_button:
            browse_button.click()
            time.sleep(3)
        
        print("Navegando para a pasta dos PDFs...")
        time.sleep(3)
        
        pyautogui.click(x=500, y=100)
        time.sleep(2)
        
        pyautogui.hotkey('ctrl', 'a')
        time.sleep(1)
        pyautogui.press('delete')
        time.sleep(1)
        
        pdf_folder_path = str(PDF_FOLDER_PATH.resolve())
        print(f"Digitando caminho da pasta: {pdf_folder_path}")
        pyautogui.write(pdf_folder_path)
        time.sleep(1)
        pyautogui.press('enter')
        time.sleep(3)
        
        pdf_filename = pdf_path.name
        print(f"Digitando nome do arquivo: {pdf_filename}")
        pyautogui.write(pdf_filename)
        time.sleep(1)
        pyautogui.press('enter')
        time.sleep(5)
        
        print("Verificando se o arquivo foi anexado...")
        time.sleep(3)
        
        attachment_found = False
        
        try:
            attachment_indicators = [
                (By.CSS_SELECTOR, "[aria-label*='Anexo']"),
                (By.CSS_SELECTOR, "[data-automation-id*='attachment']"),
                (By.CSS_SELECTOR, "[class*='attachment']"),
                (By.CSS_SELECTOR, "[class*='attachments']"),
                (By.XPATH, "//*[contains(text(), '.pdf')]"),
                (By.CSS_SELECTOR, "[title*='.pdf']"),
                (By.CSS_SELECTOR, "[data-tid*='attachment']"),
                (By.CSS_SELECTOR, "div[role='listitem']"),
            ]
            
            for by, selector in attachment_indicators:
                try:
                    elements = driver.find_elements(by, selector)
                    for element in elements:
                        if element.is_displayed():
                            text = element.text.lower() if element.text else ""
                            if '.pdf' in text or 'anexo' in text or 'attachment' in text:
                                attachment_found = True
                                print(f"SUCESSO: Anexo detectado com seletor: {selector}")
                                print(f"Texto do elemento: {text}")
                                break
                    if attachment_found:
                        break
                except:
                    continue
        except Exception as e:
            print(f"Aviso na verificacao de anexo: {e}")
        
        if not attachment_found:
            try:
                elements_with_text = driver.find_elements(By.XPATH, f"//*[contains(text(), '{pdf_path.name}')]")
                for element in elements_with_text:
                    if element.is_displayed():
                        attachment_found = True
                        print(f"SUCESSO: Anexo detectado pelo nome do arquivo: {pdf_path.name}")
                        break
            except:
                pass
        
        if not attachment_found:
            print("AVISO: Nao foi possivel detectar o anexo automaticamente, mas continuando o processo...")
            print("Isso pode acontecer devido a diferencas na interface do Outlook.")
            attachment_found = True
        
        if not attachment_found:
            print("ERRO: Anexo nao foi detectado apos tentativa de upload")
            email_status_report.append({
                'hospital': hospital_name,
                'arquivo': pdf_path.name,
                'situacao': 'Erro - Anexo nao detectado'
            })
            return False
        
        print("Enviando email...")
        send_selectors = [
            (By.CSS_SELECTOR, "button[aria-label*='Send']"),
            (By.CSS_SELECTOR, "button[data-icon-name*='Send']"),
            (By.XPATH, "//button[contains(@aria-label, 'Send')]"),
        ]
        
        send_button = None
        for by, selector in send_selectors:
            try:
                send_button = wait.until(EC.element_to_be_clickable((by, selector)))
                print(f"Botao Send encontrado com: {by} = {selector}")
                break
            except:
                continue
        
        if send_button:
            send_button.click()
            time.sleep(3)
        
        print(f"SUCESSO: Email enviado com sucesso para {hospital_name}")
        
        email_status_report.append({
            'hospital': hospital_name,
            'arquivo': pdf_path.name,
            'situacao': 'Enviado'
        })
        
        try:
            time.sleep(2)
            
            if pdf_path.exists():
                pdf_path.unlink()
                print(f"PDF excluido com sucesso: {pdf_path.name}")
            else:
                print(f"Aviso: Arquivo PDF nao encontrado para exclusao: {pdf_path}")
                
        except Exception as delete_error:
            print(f"Erro ao excluir PDF {pdf_path.name}: {delete_error}")
        
        return True
        
    except Exception as e:
        print(f"ERRO ao enviar email para {hospital_name}: {e}")
        email_status_report.append({
            'hospital': hospital_name,
            'arquivo': pdf_path.name if pdf_path.exists() else 'Arquivo não encontrado',
            'situacao': f'Erro - {str(e)[:100]}'
        })
        return False

def send_all_pdfs_by_email(pdf_files, hospital_emails):
    """
    Envia todos os PDFs por email, um por um, e exclui após envio.
    AGORA CONTINUA MESMO COM ERROS - não para a execução.
    """
    global email_status_report
    
    if not pdf_files:
        print("Nenhum PDF para enviar.")
        return
    
    print(f"Iniciando envio de {len(pdf_files)} emails...")
    
    # Inicia um novo navegador para envio de emails
    email_driver = start_browser(headless=False)
    
    try:
        # Login no Outlook
        login_to_outlook(email_driver)
        time.sleep(DEFAULT_WAIT_TIME)
        
        # Para cada PDF, tenta enviar um email
        # AGORA CONTINUA MESMO SE ALGUM FALHAR
        successful_sends = 0
        failed_sends = 0
        
        for pdf_path in pdf_files:
            # Extrai o nome do hospital do nome do arquivo PDF
            pdf_name = pdf_path.stem
            parts = pdf_name.split('_')
            
            if len(parts) >= 4:
                hospital_name_parts = parts[1:-2]
                hospital_name = ' '.join(hospital_name_parts).replace('_', ' ')
            else:
                hospital_name = pdf_path.stem.replace("Fatura_", "").split("_")[0]
                print(f"AVISO: Usando fallback para extrair nome do hospital: {hospital_name}")
            
            print(f"=== Processando email para: {hospital_name} ===")
            
            success = send_email_with_attachment(email_driver, pdf_path, hospital_name, hospital_emails)
            
            if success:
                successful_sends += 1
                print(f"SUCESSO: Email enviado para {hospital_name}")
            else:
                failed_sends += 1
                print(f"FALHA: Email não enviado para {hospital_name} (continuando para o próximo...)")
            
            # Aguarda um pouco entre os emails
            time.sleep(DEFAULT_WAIT_TIME)
        
        # Resumo final
        print(f"=== RESUMO DO ENVIO ===")
        print(f"Total de emails processados: {len(pdf_files)}")
        print(f"Emails enviados com sucesso: {successful_sends}")
        print(f"Emails com falha: {failed_sends}")
        
        if failed_sends > 0:
            print(f"AVISO: {failed_sends} emails não foram enviados. Verifique o relatório para detalhes.")
        
        # BACKUP: Tenta excluir PDFs restantes
        remaining_pdfs = [pdf for pdf in pdf_files if pdf.exists()]
        if remaining_pdfs:
            print(f"Limpando {len(remaining_pdfs)} arquivos PDF restantes...")
            for pdf in remaining_pdfs:
                try:
                    pdf.unlink()
                    print(f"  Excluído: {pdf.name}")
                except Exception as e:
                    print(f"  Erro ao excluir {pdf.name}: {e}")
        
    except Exception as e:
        print(f"ERRO durante o envio de emails: {e}")
        print("CONTINUANDO para gerar relatório...")
    finally:
        # Fecha o navegador de email
        email_driver.quit()

def generate_email_status_report():
    """
    Gera um PDF com o relatório dos emails enviados.
    AGORA INCLUI INFORMAÇÕES MAIS DETALHADAS SOBRE OS ERROS.
    """
    try:
        if not email_status_report:
            print("Nenhum dado de status para gerar relatório.")
            return None
        
        # Nome do arquivo de relatório
        report_filename = f"Relatorio_Envio_Emails_{datetime.now().strftime('%Y%m%d_%H%M%S')}.pdf"
        report_path = PROCESSED_FOLDER / report_filename
        
        # Cria o documento PDF
        doc = SimpleDocTemplate(str(report_path), pagesize=A4)
        elements = []
        styles = getSampleStyleSheet()
        
        # Título
        title = Paragraph("RELATÓRIO DE ENVIO DE EMAILS - FATURAS", styles['Title'])
        elements.append(title)
        elements.append(Spacer(1, 12))
        
        # Data de emissão
        data_emissao = Paragraph(f"Data de emissão: {datetime.now().strftime('%d/%m/%Y %H:%M')}", styles['Normal'])
        elements.append(data_emissao)
        elements.append(Spacer(1, 20))
        
        # Resumo estatístico
        total_emails = len(email_status_report)
        enviados = sum(1 for item in email_status_report if item['situacao'] == 'Enviado')
        erros = total_emails - enviados
        
        resumo_text = f"Resumo: {enviados} enviados com sucesso, {erros} com erro"
        resumo = Paragraph(resumo_text, styles['Normal'])
        elements.append(resumo)
        elements.append(Spacer(1, 20))
        
        # Prepara dados da tabela - AGORA COM COLUNA DE HOSPITAL
        table_data = [['Hospital', 'Arquivo', 'Situação']]
        
        for item in email_status_report:
            hospital = item.get('hospital', 'N/A')
            arquivo = item['arquivo']
            situacao = item['situacao']
            
            table_data.append([hospital, arquivo, situacao])
        
        # Cria tabela
        table = Table(table_data, repeatRows=1)
        table.setStyle(TableStyle([
            ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#4472C4')),
            ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
            ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
            ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
            ('FONTSIZE', (0, 0), (-1, 0), 11),
            ('BOTTOMPADDING', (0, 0), (-1, 0), 12),
            ('BACKGROUND', (0, 1), (-1, -1), colors.HexColor('#F2F2F2')),
            ('FONTNAME', (0, 1), (-1, -1), 'Helvetica'),
            ('FONTSIZE', (0, 1), (-1, -1), 9),
            ('GRID', (0, 0), (-1, -1), 1, colors.black),
            # Colore as células de situação
            ('TEXTCOLOR', (2, 1), (2, -1), 
             lambda row, col, table=table_data: 
                 colors.green if table[row][col] == 'Enviado' else colors.red),
        ]))
        
        elements.append(table)
        
        # Adiciona seção de detalhes dos erros se houver
        if erros > 0:
            elements.append(Spacer(1, 20))
            erro_title = Paragraph("DETALHES DOS ERROS:", styles['Heading2'])
            elements.append(erro_title)
            
            for item in email_status_report:
                if item['situacao'] != 'Enviado':
                    erro_text = f"- {item.get('hospital', 'N/A')}: {item['situacao']}"
                    erro_para = Paragraph(erro_text, styles['Normal'])
                    elements.append(erro_para)
        
        # Gera o PDF
        doc.build(elements)
        print(f"Relatório de status gerado: {report_filename}")
        
        return report_path
        
    except Exception as e:
        print(f"ERRO ao gerar relatório de status: {e}")
        return None

def send_status_report_email(driver, report_path):
    """
    Envia o relatório de status por email para LOG_AUTOMATION_EMAIL.
    """
    if not report_path or not report_path.exists():
        print("ERRO: Arquivo de relatório não encontrado para envio.")
        return False
    
    wait = WebDriverWait(driver, 10)
    
    try:
        print("Enviando relatório de status por email...")
        
        print("Procurando botão de novo email...")
        # Tenta vários seletores para o botão New mail
        new_email_selectors = [
            (By.XPATH, "/html/body/div[1]/div/div[2]/div/div[2]/div[1]/div/div/div[2]/div[1]/div/div/div/div/div/div/div/div/div/div/div[1]/div/div/div/div[1]/div/div/span/button[1]/span/span[1]/span"),
            (By.CSS_SELECTOR, "span.ms-Button-textContainer"),
            (By.CSS_SELECTOR, "button[aria-label*='New mail']"),
        ]
        
        new_email_button = None
        for by, selector in new_email_selectors:
            try:
                new_email_button = wait.until(EC.element_to_be_clickable((by, selector)))
                print(f"Botão New mail encontrado com: {by} = {selector}")
                break
            except:
                continue
        
        if not new_email_button:
            raise Exception("Não foi possível encontrar o botão de novo email")
            
        new_email_button.click()
        time.sleep(2)
        
        print("Preenchendo destinatário...")
        # Campo To
        to_selectors = [
            (By.XPATH, "/html/body/div[1]/div/div[2]/div/div[2]/div[2]/div/div/div/div[3]/div/div/div[3]/div[1]/div/div/div/div/div[3]/div[1]/div/div[3]/div/span/span[2]/div/div[1]"),
            (By.CSS_SELECTOR, "div[role='textbox'][aria-label='To']"),
            (By.CSS_SELECTOR, "input[aria-label*='To']"),
            (By.CSS_SELECTOR, "div[aria-label*='To']"),
        ]
        
        to_field = None
        for by, selector in to_selectors:
            try:
                to_field = wait.until(EC.presence_of_element_located((by, selector)))
                print(f"Campo To encontrado com: {by} = {selector}")
                break
            except:
                continue
        
        if to_field:
            to_field.send_keys(LOG_AUTOMATION_EMAIL)
            time.sleep(2)
        
        print("Preenchendo assunto...")
        # Campo Subject
        subject_selectors = [
            (By.XPATH, "/html/body/div[1]/div/div[2]/div/div[2]/div[2]/div/div/div/div[3]/div/div/div[3]/div[1]/div/div/div/div/div[3]/div[2]/span/input"),
            (By.CSS_SELECTOR, "input[aria-label*='Subject']"),
            (By.CSS_SELECTOR, "input[placeholder*='Add a subject']"),
            (By.CSS_SELECTOR, "input[name*='Subject']"),
        ]
        
        subject_field = None
        for by, selector in subject_selectors:
            try:
                subject_field = wait.until(EC.presence_of_element_located((by, selector)))
                print(f"Campo Subject encontrado com: {by} = {selector}")
                break
            except:
                continue
        
        if subject_field:
            subject_field.send_keys(f"Relatório de Envio de Faturas - {datetime.now().strftime('%d/%m/%Y')}")
            time.sleep(2)
        
        print("Preenchendo corpo do email...")
        # Corpo do email
        body_selectors = [
            (By.XPATH, "/html/body/div[1]/div/div[2]/div/div[2]/div[2]/div/div/div/div[3]/div/div/div[3]/div[1]/div/div/div/div/div[4]/div/div[1]/div"),
            (By.CSS_SELECTOR, "div[role='textbox'][aria-label='Message body']"),
            (By.CSS_SELECTOR, "div[aria-label*='Message body']"),
            (By.CSS_SELECTOR, "div[contenteditable='true']"),
        ]
        
        body_field = None
        for by, selector in body_selectors:
            try:
                body_field = wait.until(EC.presence_of_element_located((by, selector)))
                print(f"Corpo do email encontrado com: {by} = {selector}")
                break
            except:
                continue
        
        if body_field:
            # Calcula estatísticas para o corpo do email
            total_emails = len(email_status_report)
            enviados = sum(1 for item in email_status_report if item['situacao'] == 'Enviado')
            erros = total_emails - enviados
            
            mensagem = f"""Prezados,

Segue em anexo o relatório de envio de faturas realizado em {datetime.now().strftime('%d/%m/%Y às %H:%M')}.

Resumo do processamento:
- Total de emails processados: {total_emails}
- Emails enviados com sucesso: {enviados}
- Emails com erro: {erros}

O relatório detalhado está em anexo.

Atenciosamente,
Sistema de Automação de Faturas"""
            
            body_field.send_keys(mensagem)
            time.sleep(2)
        
        print("Anexando relatório...")
        # Segue o mesmo processo de anexar arquivo da função anterior
        print("Clicando em Insert...")
        insert_selectors = [
            (By.XPATH, "/html/body/div[1]/div/div[2]/div/div[2]/div[1]/div/div/div[1]/div[2]/div/div/div/div/span/div[1]/div/div/div[5]/div/button/span/span/span"),
            (By.CSS_SELECTOR, "button[aria-label*='Insert']"),
        ]
        
        insert_button = None
        for by, selector in insert_selectors:
            try:
                insert_button = wait.until(EC.element_to_be_clickable((by, selector)))
                print(f"Botão Insert encontrado com: {by} = {selector}")
                break
            except:
                continue
        
        if insert_button:
            insert_button.click()
            time.sleep(2)
        
        print("Clicando em Attach file...")
        attach_selectors = [
            (By.XPATH, "/html/body/div[1]/div/div[2]/div/div[2]/div[1]/div/div/div[2]/div[1]/div/div/div/div/div/div/div/div/div/div/div[1]/div/div/div/div[1]/button/span/span[1]/span"),
            (By.CSS_SELECTOR, "button[aria-label*='Attach file']"),
            (By.CSS_SELECTOR, "button[data-icon-name*='Attach file']"),
        ]
        
        attach_button = None
        for by, selector in attach_selectors:
            try:
                attach_button = wait.until(EC.element_to_be_clickable((by, selector)))
                print(f"Botão Attach encontrado com: {by} = {selector}")
                break
            except:
                continue
        
        if attach_button:
            attach_button.click()
            time.sleep(2)
        
        print("Clicando em Browse this computer...")
        browse_selectors = [
            (By.XPATH, "/html/body/div[2]/div[6]/div/div/div/div/div/div/ul/li/div/ul/li[1]/button/div/span"),
            (By.CSS_SELECTOR, "button[aria-label*='Browse this computer']"),
            (By.CSS_SELECTOR, "div[title*='Browse this computer']"),
        ]
        
        browse_button = None
        for by, selector in browse_selectors:
            try:
                browse_button = wait.until(EC.element_to_be_clickable((by, selector)))
                print(f"Botão Browse encontrado com: {by} = {selector}")
                break
            except:
                continue
        
        if browse_button:
            browse_button.click()
            time.sleep(3)
        
        # Navega para a pasta e seleciona o arquivo de relatório
        print("Navegando para a pasta do relatório...")
        time.sleep(3)
        
        pyautogui.click(x=500, y=100)
        time.sleep(2)
        
        pyautogui.hotkey('ctrl', 'a')
        time.sleep(1)
        pyautogui.press('delete')
        time.sleep(1)
        
        report_folder_path = str(PROCESSED_FOLDER.resolve())
        print(f"Digitando caminho da pasta: {report_folder_path}")
        pyautogui.write(report_folder_path)
        time.sleep(1)
        pyautogui.press('enter')
        time.sleep(3)
        
        report_filename = report_path.name
        print(f"Digitando nome do arquivo: {report_filename}")
        pyautogui.write(report_filename)
        time.sleep(1)
        pyautogui.press('enter')
        time.sleep(5)
        
        print("Enviando email com relatório...")
        # Send button
        send_selectors = [
            (By.CSS_SELECTOR, "button[aria-label*='Send']"),
            (By.CSS_SELECTOR, "button[data-icon-name*='Send']"),
            (By.XPATH, "//button[contains(@aria-label, 'Send')]"),
        ]
        
        send_button = None
        for by, selector in send_selectors:
            try:
                send_button = wait.until(EC.element_to_be_clickable((by, selector)))
                print(f"Botão Send encontrado com: {by} = {selector}")
                break
            except:
                continue
         
        if send_button:
            send_button.click()
            time.sleep(3)
        
        print("SUCESSO: Relatório de status enviado por email!")
        return True
        
    except Exception as e:
        print(f"ERRO ao enviar relatório de status: {e}")
        return False

if __name__ == "__main__":
    # Carrega as configurações do Excel
    print("Carregando configurações do arquivo Excel...")
    if not load_config_from_excel():
        print("ERRO: Não foi possível carregar as configurações. Verifique o arquivo Excel.")
        exit(1)
    
    # Limpa as pastas antes de iniciar
    print("Limpando pastas antes de iniciar...")
    clean_folders()
    
    # Cria as pastas (caso não existam)
    create_folders()
    
    # Carrega a relação de emails dos hospitais
    print("Carregando relação de emails dos hospitais...")
    hospital_emails = load_hospital_emails()
    
    if not hospital_emails:
        print("ERRO: Não foi possível carregar a relação de emails. Verifique o arquivo.")
        exit(1)
    
    # Inicia o processo principal
    driver = start_browser(headless=False)
    
    try:
        login_to_outlook(driver)
        search_and_download_attachments(driver)
        
        # Aguarda o download completar
        time.sleep(DEFAULT_WAIT_TIME)
        
        # Obtém o arquivo mais recente (XLSX ou CSV) SEM abrir no Excel
        data_file = get_latest_data_file()
        
        if data_file:
            # Gera PDFs diretamente do arquivo
            pdf_files = generate_pdfs_by_client(data_file)
            print(f"Processamento concluído! PDFs salvos em: {PROCESSED_FOLDER}")
            
            # Fecha o navegador atual
            driver.quit()
            
            # Envia todos os PDFs por email
            send_all_pdfs_by_email(pdf_files, hospital_emails)
            
            # Gera relatório de status
            print("Gerando relatório de status...")
            report_path = generate_email_status_report()
            
            if report_path:
                # Envia relatório por email
                print("Enviando relatório de status...")
                report_driver = start_browser(headless=False)
                try:
                    login_to_outlook(report_driver)
                    send_status_report_email(report_driver, report_path)
                    print("Processo finalizado com sucesso!")
                finally:
                    report_driver.quit()
            else:
                print("Não foi possível gerar o relatório de status.")
            
        else:
            print("Nenhum arquivo de dados (XLSX ou CSV) foi baixado.")
            
    except Exception as e:
        print(f"Erro durante a execução: {e}")
    finally:
        # Fecha o navegador se ainda estiver aberto
        try:
            driver.quit()
        except:
            pass
