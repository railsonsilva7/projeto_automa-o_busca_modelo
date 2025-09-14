from openpyxl import load_workbook
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.common.exceptions import NoSuchElementException
import time
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC

# Carregar o arquivo Excel
workbook = load_workbook('inventario.xlsx')  # Substitua 'teste.xlsx' pelo caminho do seu arquivo Excel
sheet = workbook.active

# Inicializar o driver do Selenium (certifique-se de ter o driver do navegador instalado)
driver = webdriver.Chrome()  # Você pode usar outro navegador e seu driver correspondente
driver.get('https://www.afabrica.com/')  # Substitua 'https://www.exemplo.com' pela URL do site que você deseja acessar
time.sleep(30)

# Iterar sobre as células seguintes na coluna A da planilha
for cell in sheet['A'][1:3]:  # Aqui limitado para 10 células para fins de demonstração, ajuste conforme necessário
    dado = cell.value

    # Enviar o dado para um campo de entrada no site
    campo_input = driver.find_element(By.XPATH, '//*[@id="search-bar"]')  # Substitua pelo XPath correto do campo de entrada    
    campo_input.clear()  # Limpar o campo de entrada antes de enviar um novo dado
    campo_input.send_keys(str(dado) + Keys.ENTER)  # Enviar o dado concatenado com Keys.ENTER para pressionar "Enter"
    item_pesquisado = driver.find_element(By.XPATH, '//*[@id="spots-list"]/div/div')
    item_pesquisado.click()


    # Aguardar um tempo para a página carregar
    time.sleep(2)  # Você pode ajustar o tempo conforme necessário

    try:
        # Pegar o texto do elemento
        
        texto_elemento = WebDriverWait(driver, 10).until(EC.presence_of_element_located((By.CLASS_NAME, 'description__text'))
        ).text

        # Escrever o texto de volta na célula correspondente da coluna D
        cell_offset = sheet.cell(row=cell.row, column=2)  # Selecionar a célula na coluna C correspondente à célula atual na coluna A
        cell_offset.value = texto_elemento

        # Salvar as alterações no arquivo Excel dentro do loop
        workbook.save('inventario.xlsx')  # Substitua 'teste.xlsx' pelo caminho do seu arquivo Excel

    except NoSuchElementException:
        # Se o elemento não for encontrado, deixe a célula na coluna C e B vazias
        cell_offset_C = sheet.cell(row=cell.row, column=2)
        cell_offset_C.value = None
        
# Fechar o driver do Selenium
driver.quit()
