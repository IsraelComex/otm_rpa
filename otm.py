import logging
from numpy import true_divide
from playwright.sync_api import sync_playwright, Browser
from datetime import datetime, timedelta
import pandas as pd
import time
import services
import os
import gspread
import warnings
import sys
warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")

# Obtém o diretório do executável
if getattr(sys, 'frozen', False):
    # Se for um executável
    base_path = os.path.dirname(sys.executable)
else:
    # Se for um script
    base_path = os.path.dirname(os.path.abspath(__file__))

# Define o caminho do arquivo de log no mesmo diretório do executável
log_path = os.path.join(base_path, 'logfile.log')

logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(message)s',
    handlers=[
        logging.FileHandler(log_path),
        logging.StreamHandler()
    ]
)

# Defina o ID da planilha do Google Sheets
id_planilha_google_sheets = "1BHSkznX6Vqm44pQTTYYMKIKMJWBoO2NzO2fLbDagduM"

def delay(time_in_seconds):
    time.sleep(time_in_seconds)

def login_to_website(page):
    logging.info('Navegando para a página de login.')
    # Navegue até a URL
    page.goto('https://otmgtm-natura01.otmgtm.us-phoenix-1.ocs.oraclecloud.com')
    logging.info('Preenchendo credenciais de login.')
    # Preencha as credenciais de login
    page.fill('#idcs-signin-basic-signin-form-username', 'ISRAEL.NASCIMENTO@NATURA.NET')
    page.fill('input[type="password"]', 'Uncharted@28')

    # Clique no botão de login
    page.click('#ui-id-4')
    logging.info('Aguardando a navegação ser concluída.')
    # Aguarde a navegação ser concluída
    page.wait_for_load_state('networkidle')

    delay(5)

def baixar_planilha(browser):
    logging.info('Iniciando sessão do navegador.')
    context = browser.new_context()
    page = context.new_page()
    
    login_to_website(page)
    logging.info('Navegando para a página da planilha.')
    
    page.goto('https://otmgtm-natura01.otmgtm.us-phoenix-1.ocs.oraclecloud.com/GC3/glog.webserver.home.HomeServlet?ct=NTY2MjczMDY0MTUwNTQzNTEwNw%3D%3D&ojr=coreotm%3Bsrc%3D%252FGC3%252Fglog.webserver.finder.FinderServlet%253Fct%253DNTY2MjczMDY0MTUwNTQzNTEwNw%25253D%25253D%2526bcKey%253Dnew%2526query_name%253Dglog.server.query.shipment.ShipmentQuery%2526finder_set_gid%253DNTR.TMS_SHIPMENT', wait_until='networkidle')
    time.sleep(2)
    
    logging.info('Preenchendo datas de pesquisa.')
    date_low = (datetime.now() - timedelta(days=15)).strftime('%d/%m/%Y')
    date_high = datetime.now().strftime('%d/%m/%Y')

    # page.frame_locator("#mainIFrame").get_by_role("textbox", name="Hora Inicial").wait_for(state="visible", timeout=60000)
    page.frame_locator("#mainIFrame").get_by_role("textbox", name="Hora Inicial").click()
    page.frame_locator("#mainIFrame").get_by_role("textbox", name="Hora Inicial").fill(date_low)
    page.frame_locator("#mainIFrame").get_by_label("Hora Inicial Operador").select_option("btw")
    page.frame_locator("#mainIFrame").locator("[id=\"shipment\\/start_time_2\\:\\:content\"]").click()
    page.frame_locator("#mainIFrame").locator("[id=\"shipment\\/start_time_2\\:\\:content\"]").fill(date_high)
    # page.frame_locator("#mainIFrame").locator("[id=\"shipment\\/status_value_1\\/xid_primary\"]").select_option("NTR_DT")
    # page.frame_locator("#mainIFrame").locator("[id=\"shipment\\/status_value_1\\/xid_secondary\"]").select_option("NTR/BR.NTR_DT NTR/BR.NTR_DT_APPROVED")
    
    # page.frame_locator("#mainIFrame").get_by_label("Qualificador do Número de referência da Shipment Operador").select_option("contains")
    # page.frame_locator("#mainIFrame").get_by_label("Qualificador do número de referência da Shipment", exact=True).click()
    # page.frame_locator("#mainIFrame").get_by_label("Qualificador do número de referência da Shipment", exact=True).fill("TIPO_OPERACAO")
    # delay(1) 
    # page.frame_locator("#mainIFrame").get_by_label("Qualificador do número de referência da Shipment", exact=True).press("Tab")
    # page.frame_locator("#mainIFrame").get_by_label("Número de referência da Shipment Operador", exact=True).select_option("contains")
    # delay(1) 
    # page.frame_locator("#mainIFrame").get_by_label("Número de referência da Shipment", exact=True).click()
    # page.frame_locator("#mainIFrame").get_by_label("Número de referência da Shipment", exact=True).fill("LINE HAUL")
    page.frame_locator("#mainIFrame").locator("button.enButton", has_text="Pesquisar").click()
    delay(6) 
    page.frame_locator("#mainIFrame").get_by_role("link", name="Todos").click()
    delay(15) 
    page.frame_locator("#mainIFrame").locator("input[type='checkbox'][class='sgHeadCheck']").click()
    # page.frame_locator("#mainIFrame").get_by_role("columnheader", name="Marcar/Desmarcar todas as").locator("div").click()
    delay(2) 
    
    # Adiciona uma espera explícita para o botão "Exportar"
    export_button = page.frame_locator("#mainIFrame").locator("button.enButton", has_text="Exportar")
    export_button.wait_for(state="visible", timeout=120000)  # Aguarda até 60 segundos para o botão ficar visível
    
    logging.info('Iniciando download da planilha.')
    try:
        export_button.click()
    except Exception as e:
        logging.error(f"Erro ao clicar no botão Exportar: {e}")
    
    delay(1)
    
    download_path = 'C:/RPA/DATA/'

    if not os.path.exists(download_path):
        os.makedirs(download_path)
       
    try:
        # Usar um timeout menor para o download
        with page.expect_download(timeout=120000) as download_info:  # Aumente para 120 segundos
            export_all_button = page.frame_locator("#mainIFrame").locator("#resultsPage\\:ExportPopupDialog\\:\\:all")
            export_all_button.click()
    
        # # Tenta clicar no botão "OK", se ele estiver presente
        # try:
        #     ok_button = page.frame_locator("#mainIFrame").get_by_role("button", name="OK")
        #     # ok_button.wait_for(state="visible", timeout=30000)  # Aguarda até 10 segundos para o botão OK ficar visível
        #     ok_button.click()
        # except:
        #     print("Botão OK não apareceu, continuando com a exportação.")
    
    
          
            download = download_info.value
            # download.wait_for(timeout=30000)  # 30 segundos
            download.save_as(os.path.join(download_path, 'otm.xlsx'))
    except Exception as e:
        print(f"Erro durante o download: {e}")
    finally:
        try:
            context.close()
            browser.close()
        except Exception as e:
            print(f"Erro ao fechar o navegador: {e}")

def import_plan():
    logging.info('Lendo a planilha baixada.')
    # Ler a planilha baixada
    file_path = 'C:/RPA/DATA/otm.xlsx'
    data = pd.read_excel(file_path, dtype=str)

    # Remover duplicatas baseadas em todas as colunas
    data.drop_duplicates(inplace=True)

    # Descartar as duas primeiras linhas
    data = data.iloc[2:]
    logging.info('Planilha processada com sucesso.')
    return data

def append_dataframe_to_google_sheet(credentials_filepath, sheet_id, sheet_name, start_range, df):
    logging.info('Autenticando no Google Sheets.')
    # Autentica com as credenciais fornecidas
    gc = gspread.service_account(filename=credentials_filepath)
    
    # Abre a planilha pelo ID e seleciona a aba pelo nome
    sh = gc.open_by_key(sheet_id)
    worksheet = sh.worksheet(sheet_name)
    
    # Converte o DataFrame em uma lista de listas
    data_list = df.values.tolist()
    
    # Adiciona as novas linhas ao final da planilha
    worksheet.append_rows(data_list, table_range=start_range)
    
    # Remove duplicatas após a adição das novas linhas
    all_values = worksheet.get_all_values()
    df_updated = pd.DataFrame(all_values[1:], columns=all_values[0])
    df_updated.drop_duplicates(inplace=True)
    
    # Limpa a planilha antes de reescrever os dados
    worksheet.clear()
    
    # Converte o DataFrame atualizado de volta para uma lista de listas
    data_list_updated = df_updated.values.tolist()
    data_list_updated.insert(0, df_updated.columns.tolist())
    
    # Escreve os dados atualizados na planilha
    worksheet.update('A1', data_list_updated)
    logging.info('Dados atualizados no Google Sheets.')
    
def get_next_empty_row(sheet_data):
    
    if sheet_data.empty:
        return 2  # Se o DataFrame estiver vazio, começa na segunda linha
    else:
        return len(sheet_data) + 2  # Adiciona 1 para o índice da próxima linha + 1 para a linha do cabeçalho

def run():
    logging.info('Iniciando processo de execução.')
    browser = None
    with sync_playwright() as p:
        browser = p.chromium.launch(
                channel="chrome", # Especifica explicitamente o uso do Chrome
                headless=True
            )   
        baixar_planilha(browser)
        data = import_plan()

        # Preencher valores NaN com string vazia
        data = data.fillna('')

        # Configurar o caminho para o arquivo de credenciais
        if getattr(sys, 'frozen', False):
            # Caminho temporário do executável
            base_path = sys._MEIPASS
        else:
            # Caminho local em ambiente de desenvolvimento
            base_path = os.path.dirname(os.path.abspath(__file__))
        
        credentials_filepath = os.path.join(base_path, 'credenciais_brlog.json')

        # Usar o ID da planilha corretamente definido
        sheet_id = id_planilha_google_sheets

        # Adicionar os dados novos sem sobrescrever os existentes e remover duplicatas
        services.append_dataframe_to_google_sheet(credentials_filepath, sheet_id, 'otm', 'A2', data)

        # Atualiza o timestamp de sincronização
        timestamp_data = pd.DataFrame([
            ['Modificado em', 'Sincronizado em', datetime.now().strftime('%d/%m/%Y %H:%M:%S')]
        ])
        services.append_dataframe_to_google_sheet(credentials_filepath, sheet_id, 'timestamp', 'A1', timestamp_data)
        logging.info('Processo de execução finalizado.')

if __name__ == '__main__':
    print('getting report from Base OTM')
    run()