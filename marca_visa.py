
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import TimeoutException
from selenium.webdriver.chrome.options import Options
import os
import pandas as pd 
from datetime import datetime
import time

def executar_marca_visa():
    print("Concluindo extração de dados da marca VISA")

# Caminho do ChromeDriver
caminho_chromedriver = r"C:\Users\pse.100280\Projetos\Extrair dados\chromedriver-win64\chromedriver.exe"
service = Service(caminho_chromedriver)
driver = webdriver.Chrome(service=service)
driver.get("https://busca.inpi.gov.br/pePI/")
wait = WebDriverWait(driver, 0.5)


# Campos usando atributo name
usuario = driver.find_element(By.NAME, "T_Login")
senha = driver.find_element(By.NAME, "T_Senha")

usuario.send_keys("gustavotvs")
senha.send_keys("Tvsgustavo@")

# Botão Continuar
botao_login = driver.find_element(By.XPATH, "//input[@type='submit' and @value=' Continuar » ']")
botao_login.click()


# Clicar em "Marca"
marca = driver.find_element(By.XPATH, "//area[@data-mce-href='menu-servicos/marcas']")
marca.click()


# Clicar em Titular para realizar o filtro


titular = wait.until(EC.presence_of_element_located((By.XPATH, "//a[contains(@href,'Pesquisa_titular')]")))
driver.execute_script("arguments[0].scrollIntoView(true);", titular)
titular.click()

#Realizar pesquisa " colocar nome da empresa"
nome = wait.until(EC.presence_of_element_located((By.NAME, "nomeTitular")))
nome.send_keys("VISA INTERNATIONAL SERVICE ASSOCIATION")

botao_continuar = driver.find_element(By.XPATH, "//input[@type='submit' and @value=' pesquisar » ']")
botao_continuar.click()

# Clicar no primeiro resultado
primeiro_resultado = wait.until(EC.element_to_be_clickable((By.XPATH, "//a[contains(@href,'pos=0')]")))
primeiro_resultado.click()

# indo até a última página


while True:
    try:
        # Re-localiza o link "Próxima" a cada iteração
        proxima = wait.until(EC.presence_of_element_located((By.XPATH, "//a[text()='Próxima»']")))
        driver.execute_script("arguments[0].scrollIntoView(true);", proxima)  # Garante visibilidade
        proxima.click()
        time.sleep(2)  # Aguarda carregamento da nova página
    except TimeoutException:
        # print("ultima página detectada.")
        break



linhas = driver.find_elements(By.XPATH, "//table//tr[@bgcolor]")
dados = []
for linha in linhas:
    colunas = linha.find_elements(By.TAG_NAME, "td")
    valores = []
    for col in colunas:
        #TIRAR CHECKBOX
        checkbox = col.find_elements(By.XPATH, ".//input[@type='checkbox']")
        if checkbox:
            continue # Pula a coluna se for checkbox
        texto = col.text.strip()
        img = col.find_elements(By.TAG_NAME, "img")
        if img:
            # Se tiver imagem, pega o alt ou src
            icone = img[0].get_attribute("alt") or img[0].get_attribute("src")
            texto = f"{texto} ({icone})" if texto else icone
        valores.append(texto)
    dados.append(valores)
    


df = pd.DataFrame(dados, columns=["Número", "Prioridade", "Icone1", "Marca", "Icone2", "Situação", "Titular", "Classe"])
# salvando arquivos
data_atual = datetime.now().strftime("%d-%m-%Y")
caminho_salvar = r"C:\Users\pse.100280\OneDrive - elobr\Documentos\Extração de dados"
os.makedirs(caminho_salvar, exist_ok=True)
nome_arquivo = f"marca_visa_{data_atual}.xlsx"
caminho_completo = os.path.join(caminho_salvar, nome_arquivo)
df.to_excel(caminho_completo, index=False)
Print = "Realizado com sucesso!"
