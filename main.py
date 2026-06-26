from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import TimeoutException
import openpyxl
import time 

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

def automatizar_login(usuario, senha, nova_senha, final_ip, subrede):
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

        # Validação
        reset_psw_div = wait.until(EC.presence_of_element_located((By.XPATH, "//div[@class='main main-show']")))

        inputs_list = reset_psw_div.find_elements(By.XPATH, ".//input[@class='el-input__inner']")
        
        inputs_list[1].send_keys(senha)
        inputs_list[2].send_keys(nova_senha)
        inputs_list[3].send_keys(nova_senha)
        
        botao_ok = driver.find_element(By.XPATH, "//button[@class='el-button el-button--primary']")
        botao_ok.click()
        
        wait.until(EC.presence_of_element_located((By.ID, "playback")))
        time.sleep(1)
        
        print("Login executado com sucesso!")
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

def run_bot(usuario, senha, nova_senha, caminho_arquivo_excel, subrede):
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
        status = automatizar_login(usuario, senha, nova_senha, ip_atual, subrede)
        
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
    USUARIO = "rtsp"
    SENHA = "Wnidobrasil#27"
    NOVA_SENHA = "Wnidobrasil#2026"
    ARQUIVO_XLSX = "ips.xlsx" # Coloque o nome correto do seu arquivo aqui
    SUBREDE = 52    
    run_bot(USUARIO, SENHA, NOVA_SENHA, ARQUIVO_XLSX, SUBREDE)