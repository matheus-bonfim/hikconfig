from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import TimeoutException
from selenium.webdriver.common.keys import Keys
import openpyxl

def extrair_ips_da_planilha(caminho_arquivo):
    """
    Abre o Excel, lê a coluna A (finais de IP) e retorna uma lista de dicionários
    contendo a linha exata e o valor do IP para facilitar a escrita depois.
    """
    wb = openpyxl.load_workbook(caminho_arquivo)
    planilha = wb.active
    lista_ips = []
    
    # Começa da linha 2 assumindo que a linha 1 é o cabeçalho ("IP" | "Status")
    # Se não tiver cabeçalho, mude o 2 para 1.
    for linha in range(2, planilha.max_row + 1):
        ip = planilha.cell(row=linha, column=1).value
        
        # Só adiciona se a célula não estiver vazia
        if ip is not None:
            lista_ips.append({
                'linha': linha,
                'ip': str(ip)
            })
            
    return lista_ips


def automatizar_login(usuario, senha, final_ip, subrede):
    # Inicializa as opções do Chrome
    opcoes = webdriver.ChromeOptions()
    # opcoes.add_argument('--headless')

    # Inicia o navegador
    driver = webdriver.Chrome(options=opcoes)
    driver.set_page_load_timeout(3)
    # Variável padrão de status
    status_final = "erro"

    try:
        print(f"Acessando o site... IP final: {final_ip}")
        driver.get(f"http://192.168.{subrede}.{final_ip}")

        wait = WebDriverWait(driver, 3)

        print("Preenchendo usuário...")
        campo_usuario = wait.until(EC.presence_of_element_located((By.XPATH, "//input[@placeholder='User Name']")))
        campo_usuario.send_keys(usuario)

        print("Preenchendo senha...")
        campo_senha = wait.until(EC.presence_of_element_located((By.XPATH, "//input[@placeholder='Password']")))
        campo_senha.send_keys(senha)

        print("Clicando no botão de entrar...")
        botao_login = driver.find_element(By.XPATH, "//button[@type='button']")
        botao_login.click()

        #Verifica se carregou a tela de entrada
        
        
        # Usamos element_to_be_clickable em vez de presence_of_element_located para garantir que ele pode receber o clique
        icone_config = wait.until(EC.element_to_be_clickable((By.XPATH, "//i[contains(@class, 'ic-icon_camerasetting_nor')]")))
        print("Login executado com sucesso!")
        icone_config.click()
        
        try:
            button_en_on = wait.until(EC.element_to_be_clickable((By.XPATH, "//span[text()=' On ']")))
            button_en_on.click()
        except TimeoutException:
            print("Sem popup de microfone")
        except Exception as e:
            print("Erro", e)


        icone_system = wait.until(EC.element_to_be_clickable((By.XPATH, "//span[text()='System']")))
        icone_system.click()

        icone_system_settings = wait.until(EC.element_to_be_clickable((By.XPATH, "//span[text()='System Settings']")))
        icone_system_settings.click()

        
        xpath_device_name = "//div[contains(@class, 'el-form-item') and .//span[text()='Device Name']]//input"

        campo_device = wait.until(EC.presence_of_element_located((By.XPATH, xpath_device_name)))

        # O site tem aquele bloqueio "event" no input. Antes de enviar texto, 
        # é uma boa prática limpar o campo, ou apenas mandar o texto:
        campo_device.click()

        # 2. Pressiona Ctrl + A para selecionar todo o texto que já está lá
        campo_device.send_keys(Keys.CONTROL, "a")

        # 3. Pressiona Backspace (ou Delete) para apagar
        campo_device.send_keys(Keys.BACKSPACE)

        # 4. Agora sim, envia o novo texto
        
        campo_device.send_keys(final_ip)
        botao_save = driver.find_element(By.XPATH, "//button[@class='el-button btn-save el-button--primary']")
        botao_save.click()
        
        status_final = "ok" # Se chegou até aqui, deu tudo certo
    
    except TimeoutException:
        try:
            print("Senha já está pronta, tentando logar...")
            wait.until(EC.presence_of_element_located((By.ID, "playback")))
            print("Tudo certo!")
            status_final = "ok" # Se passou nessa alternativa, também deu certo
        except Exception as e:
            print(f"Ocorreu um erro durante a automação (Timeout interno): {e}")
            
    except Exception as e:
        print(f"Ocorreu um erro durante a automação (Geral): {e}")

    finally:
        # Removido o input() para que o loop possa continuar rodando automaticamente
        driver.quit()
        return status_final # Retorna o status para a função principal
    

def run_bot(usuario, senha, caminho_arquivo_excel, subrede):
    print("Iniciando leitura da planilha...")
    
    # 1. Extrai a lista de IPs
    dados_ips = extrair_ips_da_planilha(caminho_arquivo_excel)
        
    if not dados_ips:
        print("Nenhum IP encontrado na planilha.")
        return

    # 2. Abre a planilha novamente para podermos escrever nela
    wb = openpyxl.load_workbook(caminho_arquivo_excel)
    planilha = wb.active
    
    # 3. Itera sobre cada IP extraído
    for item in dados_ips:
        linha_atual = item['linha']
        ip_atual = item['ip']
        
        print(f"\n--- Iniciando automação no IP final {ip_atual} (Linha {linha_atual}) ---")
        
        # Executa a automação e guarda o resultado ("ok" ou "erro")
        status = automatizar_login(usuario, senha, ip_atual, subrede)
        
        # 4. Escreve o resultado na Coluna 2 (Coluna B) da mesma linha
        planilha.cell(row=linha_atual, column=2, value=status)
        
        # Salva o arquivo a cada iteração para garantir que os dados não sejam
        # perdidos caso o script pare no meio do processo
        wb.save(caminho_arquivo_excel)
        print(f"Status '{status}' registrado na planilha para o IP {ip_atual}.")
        
    print("\nProcesso concluído para todos os IPs!")

# ==========================================
# ÁREA DE EXECUÇÃO
# ==========================================
if __name__ == "__main__":
    USUARIO = "admin"
    SENHA = "Wnidobrasil#26"
    NOVA_SENHA = "Wnidobrasil#2026"
    ARQUIVO_XLSX = "ips_nomes.xlsx" # Coloque o nome correto do seu arquivo aqui
    SUBREDE = 24
    
    run_bot(USUARIO, SENHA, ARQUIVO_XLSX, SUBREDE)