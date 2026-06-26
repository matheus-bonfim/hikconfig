from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import TimeoutException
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

def automatizar_login(usuario, senha, senha_central):
    # Inicializa as opções do Chrome
    opcoes = webdriver.ChromeOptions()
    # opcoes.add_argument('--headless')

    # Inicia o navegador
    driver = webdriver.Chrome(options=opcoes)
    
    # Variável padrão de status
    status_final = "erro"

    try:
        
        driver.get(f"http://189.4.2.61:8090")

        wait = WebDriverWait(driver, 3)

        print("Preenchendo usuário...")
        campo_usuario = wait.until(EC.presence_of_element_located((By.XPATH, "//input[@placeholder='Usuário']")))
        campo_usuario.send_keys(usuario)

        print("Preenchendo senha...")
        campo_senha = wait.until(EC.presence_of_element_located((By.XPATH, "//input[@placeholder='Senha']")))
        campo_senha.send_keys(senha)

        print("Clicando no botão de entrar...")
        botao_login = driver.find_element(By.XPATH, "//button[@id='bLogin']")
        botao_login.click()

        icone_centrais = wait.until(EC.element_to_be_clickable((By.XPATH, "//p[text()='Centrais de Alarme']")))
        icone_centrais.click()

        campo_search = wait.until(EC.presence_of_element_located((By.XPATH, "//input[@placeholder='Search']")))
        campo_search.send_keys('teste')

       # O comando ideal para botões é o element_to_be_clickable
       # O XPath desce na hierarquia: Linha (tr) -> Botão (button) -> Ícone (i)
        xpath_botao = "//tr[@class='el-table__row']//button[@class='btn btn-icon btn-primary btn-sm']"

        # Pode manter o presence_of_element_located neste caso
        botao_tabela = wait.until(EC.presence_of_element_located((By.XPATH, xpath_botao)))

        # 2. SUBSTITUA o .click() convencional por esta injeção de JavaScript:
        driver.execute_script("arguments[0].click();", botao_tabela)
        
        # Lê-se: Ache uma tag <a> que contenha um <span> com a palavra 'Configurações'
        xpath_config = "//a[.//span[contains(text(), 'Configurações')]]"

        menu_config = wait.until(EC.element_to_be_clickable((By.XPATH, xpath_config)))
        menu_config.click()


        for i in range (7500, 9999):

            input_senha_central = wait.until(EC.presence_of_element_located((By.XPATH, "//input[@name='senha']")))
            # 1. Clica no campo para dar "foco"
            input_senha_central.click()

            # 2. (Opcional, mas recomendado) Limpa caso tenha lixo lá dentro
            input_senha_central.clear() 

            # 3. Digita a senha
            input_senha_central.send_keys(i)

            
            btn_enviar = wait.until(EC.element_to_be_clickable((By.XPATH, "//button[contains(text(), 'ENVIAR')]")))
            btn_enviar.click()

        wait.until(EC.presence_of_element_located((By.ID, "playback")))
        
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


# ==========================================
# ÁREA DE EXECUÇÃO
# ==========================================
if __name__ == "__main__":
    USUARIO = "admin"
    SENHA = "WnidoBrasil#3240"
    SENHA_CENTRAL = "1234"
    ARQUIVO_XLSX = "ips.xlsx" # Coloque o nome correto do seu arquivo aqui
    SUBREDE = 27
    
    automatizar_login(USUARIO, SENHA, SENHA_CENTRAL)