import time
from openpyxl import load_workbook
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
# Importe as exceções corretas que o Selenium pode levantar
from selenium.common.exceptions import NoSuchElementException, TimeoutException

# Carregar o arquivo Excel
caminho_excel = 'inventario.xlsx'
workbook = load_workbook(caminho_excel)
sheet = workbook.active

# Inicializar o driver do Selenium
driver = webdriver.Chrome()
driver.get('https://www.afabrica.com/')

# IMPORTANTE: Espera longa inicial para login manual ou carregamento.
# O script original tinha 30s, mantendo aqui.
print("Você tem 30 segundos para fazer login manual ou fechar pop-ups...")
time.sleep(30)
print("Iniciando a automação.")

# Iterar sobre as células (ajuste o range conforme necessário)
# sheet['A'][1:10000] processa A2 e A3
for cell in sheet['A'][1:10000]:  
    dado = cell.value
    
    # Se a célula estiver vazia, pule para a próxima
    if not dado:
        continue

    print(f"Processando linha {cell.row}: {dado}")

    try:
        # 1. ENCONTRAR O CAMPO DE PESQUISA (usando WebDriverWait para segurança)
        campo_input = WebDriverWait(driver, 10).until(
            EC.presence_of_element_located((By.XPATH, '//*[@id="search-bar"]'))
        )
        campo_input.clear()
        campo_input.send_keys(str(dado) + Keys.ENTER)

        # 2. AGUARDAR E CLICAR NO PRIMEIRO RESULTADO DA LISTA
        # Espera o primeiro item da lista de resultados ficar clicável
        item_pesquisado = WebDriverWait(driver, 10).until(
            EC.element_to_be_clickable((By.XPATH, '//*[@id="spots-list"]/div/div'))
        )
        item_pesquisado.click()

        # 3. AGUARDAR E EXTRAIR O TEXTO DA DESCRIÇÃO
        # O time.sleep(2) foi removido, pois este WebDriverWait já faz a espera necessária.
        texto_elemento = WebDriverWait(driver, 10).until(
            EC.presence_of_element_located((By.CLASS_NAME, 'description__text'))
        ).text

        # 4. ESCREVER O TEXTO DE VOLTA NA COLUNA B (coluna 2)
        sheet.cell(row=cell.row, column=2).value = texto_elemento

    except (TimeoutException, NoSuchElementException) as e:
        # Se qualquer passo acima falhar (seja a busca, o clique ou a extração do texto):
        print(f"  -> Erro ao processar '{dado}' (Linha {cell.row}): Elemento não encontrado ou tempo esgotado.")
        # Escreve "NÃO ENCONTRADO" na Coluna B para sabermos que falhou
        sheet.cell(row=cell.row, column=2).value = "NÃO ENCONTRADO"


# 5. SALVAR O ARQUIVO EXCEL (APENAS UMA VEZ, DEPOIS QUE TUDO TERMINAR)
try:
    workbook.save(caminho_excel)
    print(f"\nProcessamento concluído. Arquivo '{caminho_excel}' salvo com sucesso.")
except PermissionError:
    print(f"\nERRO: Não foi possível salvar o arquivo. Verifique se o '{caminho_excel}' está fechado.")

# Fechar o driver do Selenium
driver.quit()