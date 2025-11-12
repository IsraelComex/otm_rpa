from datetime import datetime, timedelta
import pandas as pd
import time
import services
import os
import sys
import pandas as pd
from selenium import webdriver
from selenium.webdriver.chrome.service import Service
from webdriver_manager.chrome import ChromeDriverManager
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.support.ui import Select
import warnings
import openpyxl
import urllib3
from selenium.common.exceptions import TimeoutException, WebDriverException


# Suprimir avisos de SSL
warnings.filterwarnings('ignore', category=urllib3.exceptions.InsecureRequestWarning)
warnings.simplefilter(action='ignore', category=UserWarning)

# Defina o ID da planilha do Google Sheets
id_planilha_google_sheets = "1BHSkznX6Vqm44pQTTYYMKIKMJWBoO2NzO2fLbDagduM"

def delay(time_in_seconds):
    time.sleep(time_in_seconds)


def wait_for_download(download_path, nome_final='otm.xlsx', tempo_maximo_espera=120):
    """Aguarda o download de um arquivo Excel e o renomeia para o nome final desejado"""
    tempo_inicio = time.time()
    arquivo_baixado = None
    
    print(f"Iniciando monitoramento da pasta: {download_path}")
    
    # Lista os arquivos antes do download para comparação
    arquivos_antes = set(os.listdir(download_path))
    
    while True:
        # Verifica se tempo expirou
        if time.time() - tempo_inicio > tempo_maximo_espera:
            print(f"Timeout após {tempo_maximo_espera} segundos. Arquivos na pasta:")
            for arq in os.listdir(download_path):
                print(f" - {arq}")
            return False
        
        # Lista arquivos atuais
        arquivos_atuais = set(os.listdir(download_path))
        
        # Encontra novos arquivos
        novos_arquivos = arquivos_atuais - arquivos_antes
        
        # Verifica se há novos arquivos Excel
        for arquivo in novos_arquivos:
            if arquivo.endswith('.xlsx') or arquivo.endswith('.xls'):
                caminho_arquivo = os.path.join(download_path, arquivo)
                
                # Verifica se o download está completo tentando abrir o arquivo
                try:
                    # Espera um pouco para garantir que o download terminou
                    time.sleep(2)  
                    pd.read_excel(caminho_arquivo)
                    arquivo_baixado = arquivo
                    print(f"Arquivo baixado detectado: {arquivo_baixado}")
                    
                    # Renomeia para o nome desejado
                    caminho_destino = os.path.join(download_path, nome_final)
                    if arquivo != nome_final:
                        # Remove arquivo de destino se já existir
                        if os.path.exists(caminho_destino):
                            os.remove(caminho_destino)
                        os.rename(caminho_arquivo, caminho_destino)
                        print(f"Arquivo renomeado para: {nome_final}")
                    
                    return True
                except Exception as e:
                    print(f"Arquivo encontrado mas ainda não está completo: {e}")
                    time.sleep(1)
        
        # Aguarda antes de verificar novamente
        time.sleep(1)

def executar_automacao():
    navegador = None
    try:
        # Configurações iniciais do Selenium
        os.environ['WDM_SSL_VERIFY'] = '0'
        options = webdriver.ChromeOptions()
        options.add_argument('--disable-blink-features=AutomationControlled')
        options.add_argument('--ignore-certificate-errors')
        options.add_argument(r'user-data-dir=C:\Users\nascisra\AppData\Local\Google\Chrome\User Data\Profile Selenium')
        options.add_argument('--no-sandbox')
        options.add_argument('--start-maximized')
        options.add_argument('--disable-dev-shm-usage')
        options.add_argument('--remote-debugging-port=9222')
        options.add_experimental_option('excludeSwitches', ['enable-logging'])

        # Configurar preferências de download
        download_path = r'C:\RPA\DATA'
        perfil = {
            'download.default_directory': download_path,
            'download.prompt_for_download': False,
            'download.directory_upgrade': True,
            'safebrowsing.enabled': True,
            'profile.default_content_settings.popups': 0
        }
        options.add_experimental_option('prefs', perfil)

        servico = Service(ChromeDriverManager().install())
        navegador = webdriver.Chrome(service=servico, options=options)
        wait = WebDriverWait(navegador, 20)

        # Login
        print("Iniciando processo de login...")
        navegador.get("https://otmgtm-natura01.otmgtm.us-phoenix-1.ocs.oraclecloud.com")
        
        # while len(navegador.find_elements(by.CLASSE_NAME, 'tm-sb-tile')) <1:
        time.sleep(1)
     
        try:
            # Aguardar até que a página de login esteja carregada
            
            # Localizar e preencher o campo de usuário
            usuario = wait.until(EC.element_to_be_clickable((By.XPATH, '//*[@id="idcs-signin-basic-signin-form-username"]')))
            usuario.send_keys('ISRAEL.NASCIMENTO@NATURA.NET')
            
            # Localizar e preencher o campo de senha
            senha = wait.until(EC.element_to_be_clickable((By.XPATH, '//*[@id="idcs-signin-basic-signin-form-password|input"]')))
            senha.send_keys('Uncharted@26')
            
            # Localizar e clicar no botão de login
            botao_login = wait.until(EC.element_to_be_clickable((By.XPATH, '//*[@id="idcs-signin-basic-signin-form-submit"]/button/div')))
            navegador.execute_script("arguments[0].click();", botao_login)  # Clicar via JavaScript para evitar problemas de visibilidade
            
            while len(navegador.find_elements(By.ID, 'globalBody')) <1:
                time.sleep(1)
            time.sleep(2)
            # elemento = WebDriverWait(navegador, 30).until(
            #     EC.presence_of_element_located((By.CLASS_NAME, "tm-sb-tile"))
            # )
            
            print("Login realizado, aguardando carregamento...")
        except TimeoutException as toe:
            print(f"Timeout ao esperar elementos: {toe}")
            navegador.save_screenshot("erro_timeout.png")
            raise
        except Exception as e:
            print(f"Erro no login: {e}")
            navegador.save_screenshot("erro_login.png")
            raise


        # Download da Planilha
        print("Navegando para página de relatório...")
        navegador.get('https://otmgtm-natura01.otmgtm.us-phoenix-1.ocs.oraclecloud.com/GC3/glog.webserver.home.HomeServlet?ojr=coreotm%3Bsrc%3D%252FGC3%252Fglog.webserver.finder.FinderServlet%253FbcKey%253Dnew%2526query_name%253Dglog.server.query.shipment.ShipmentQuery%2526finder_set_gid%253DNTR.TMS_SHIPMENT')
        
        time.sleep(3)
        # while len(navegador.find_elements(By.XPATH, '//*[@id="bodyDataDiv"]')) <1:
        #     time.sleep(1)
        iframe = wait.until(EC.presence_of_element_located((By.ID, "mainIFrame")))
        navegador.switch_to.frame(iframe)
            
        print("Filtrando dados...")
        date_low = (datetime.now() - timedelta(days=15)).strftime('%d/%m/%Y')
        date_high = datetime.now().strftime('%d/%m/%Y')
        
        
        data_ini = wait.until(EC.presence_of_element_located((By.XPATH, '//*[@id="shipment/start_time::content"]')))
        data_ini.send_keys(date_low)
        
        select_elemento = wait.until(EC.presence_of_element_located((By.NAME, "shipment/start_time_operator")))
        select_operador = Select(select_elemento)
        select_operador.select_by_value("btw")
        
        data_fim = wait.until(EC.presence_of_element_located((By.ID, 'shipment/start_time_2::content')))
        data_fim.send_keys(date_high)
               
        print("Pesquisando dados...")
        botao_pesquisar = wait.until(EC.element_to_be_clickable((By.XPATH, '//*[@id="search_button"]')))
        botao_pesquisar.click()
        
        print("Selecionando todos os regitros...")
        # link_todos = wait.until(EC.element_to_be_clickable((By.XPATH, '//a[text()="Todos"]')))
        # elemento_id = link_todos.get_attribute("id")
        # navegador.execute_script("arguments[0].click();", link_todos)
        # wait.until(EC.invisibility_of_element_located((By.ID, elemento_id)))
        # time.sleep(2)
        
        checkbox = wait.until(EC.element_to_be_clickable((By.XPATH, '//*[@id="rgSGSec.1.1.1.1.check"]')))
        checkbox.click()     

        # Download do arquivo
        print("Iniciando download...")
        nome_arquivo = 'otm.xlsx'
        caminho_completo = os.path.join(download_path, nome_arquivo)

        # Garantir que o diretório existe
        if not os.path.exists(download_path):
            os.makedirs(download_path)

        # Verificar e remover arquivo existente
        try:
            if os.path.exists(caminho_completo):
                os.remove(caminho_completo)
        except Exception as e: 
            print(f"Erro ao tentar remover arquivo existente: {e}")
              
        print("Exportando...") 
        botao_exportar = wait.until(EC.element_to_be_clickable((By.XPATH, '//*[@id="queryLine"]/table/tbody/tr/td[3]/div/button')))
        time.sleep(2)
        botao_exportar.click()
        # navegador.execute_script("arguments[0].click();", botao_exportar)
        
        while len(navegador.find_elements(By.XPATH, '//*[@id="exportMessageDiv"]')) <1:
            time.sleep(2)
        
        botao_todos = wait.until(EC.element_to_be_clickable((By.XPATH, '//*[@id="resultsPage:ExportPopupDialog::all"]')))
        botao_todos.click()

        navegador.switch_to.default_content()
         
        # Aguardar download
        print("Aguardando download...")
        if wait_for_download(download_path):
            print(f"Arquivo baixado com sucesso para: {caminho_completo}")
            time.sleep(120)
            return True
        else:
            raise Exception("Tempo limite excedido ao aguardar o download do arquivo.")

    except Exception as e:
        print(f"Erro durante a execução: {str(e)}")
        if navegador:
            navegador.save_screenshot("erro_execucao.png")
        return False
    finally:
        if navegador:
            navegador.quit()

        
        
def run():
    try:
        if executar_automacao():
            print("Processando dados...")
            caminho_completo = r'C:\RPA\DATA\otm.xlsx'
            
            # Verificar se o arquivo existe
            if not os.path.exists(caminho_completo):
                print(f"Arquivo não encontrado em: {caminho_completo}")
                print("Conteúdo do diretório:")
                for arquivo in os.listdir(r'C:\RPA\DATA'):
                    print(arquivo)
                raise FileNotFoundError(f"Arquivo não encontrado: {caminho_completo}")

            # Tentar ler o arquivo
            try:
                data = pd.read_excel(caminho_completo, dtype=str)
            except Exception as e:
                print(f"Erro ao ler o arquivo: {e}")
                raise
            
            # Configura Pandas para exibir o comportamento futuro
            pd.set_option('future.no_silent_downcasting', True)
            data = data.replace("-", "", regex=True).infer_objects(copy=False)
            data = data.fillna('')

            # Configurar caminho das credenciais
            base_path = sys._MEIPASS if getattr(sys, 'frozen', False) else os.path.dirname(os.path.abspath(__file__))
            credentials_filepath = os.path.join(base_path, 'credenciais_brlog.json')

            # Escrever no Google Sheets
            services.write_dataframe_to_google_sheet(
                credentials_filepath,
                id_planilha_google_sheets,
                'otm',
                'A1',
                data
            )

            # Atualizar timestamp
            timestamp_data = pd.DataFrame([
                ['Modificado em', 'Sincronizado em', 'Agora'],
                [datetime.now().strftime('%d/%m/%Y %H:%M:%S'),
                 datetime.now().strftime('%d/%m/%Y %H:%M:%S'),
                 datetime.now().strftime('%d/%m/%Y %H:%M:%S')]
            ])
            
            services.write_dataframe_to_google_sheet(
                credentials_filepath,
                id_planilha_google_sheets,
                'timestamp',
                'A1',
                timestamp_data
            )
            
            print("Processo concluído com sucesso!")
        else:
            print("Falha na automação")
    except Exception as e:
        print(f"Erro na execução: {e}")

if __name__ == '__main__':
    print('Iniciando extração do OTM')
    run()
