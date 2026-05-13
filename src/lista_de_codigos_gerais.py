import os  # interagir com sistema de arquivos
import re  # para expressões regulares
import pandas as pd  # manipulação de dados em tabelas
from tqdm import tqdm  # barra de progresso

from selenium import webdriver  # automação de navegador
from selenium.webdriver.edge.service import Service  # gerenciar serviço do EdgeDriver
from selenium.webdriver.edge.options import Options  # configurar opções do navegador Edge
from selenium.webdriver.common.by import By  # localizar elementos com seletor
from webdriver_manager.microsoft import EdgeChromiumDriverManager  # gerenciar versão do driver

# Configurações do Selenium (navegador visível)
edge_options = Options()
edge_options.add_argument("--disable-gpu")  # desabilita GPU para redução de recursos
edge_options.add_argument("--window-size=1,1")  # define tamanho mínimo para rodar em background


def coletar_codigos_da_pagina(url):
    """
    Abre a página especificada pelo URL com Selenium,
    coleta todos os códigos genéricos no formato P0XXX e fecha o navegador.
    """
    # Instancia o serviço do EdgeDriver automaticamente instalado
    servico = Service(EdgeChromiumDriverManager().install())
    navegador = webdriver.Edge(service=servico, options=edge_options)

    try:
        navegador.get(url)  # navega até a URL

        # seleciona todos os links que contêm códigos genéricos
        elems = navegador.find_elements(By.CSS_SELECTOR, "li.cont.cc-white > a.fs-l")

        codigos = []  # lista para armazenar códigos válidos
        for a in elems:
            txt = a.text.strip()  # texto do link, ex: 'P0001' ou 'P0DE6'
            # filtra apenas códigos genéricos (P0XXX)
            if re.match(r"^P0[A-Z0-9]{3}$", txt):
                codigos.append(txt)

        return codigos

    finally:
        navegador.quit()  # garante fechamento do navegador mesmo em caso de erro


def main():
    """
    Percorre todas as páginas numeradas de 1 até 1611,
    coleta os códigos genéricos, remove duplicados e salva em planilha Excel.
    """
    todos = []  # acumula todos os códigos coletados

    PAGINA_INICIAL = 1
    PAGINA_FINAL = 1611
    
    for pagina in tqdm(range(PAGINA_INICIAL, PAGINA_FINAL), desc="Páginas"):
        url = f"https://www.autocodes.com/obd-code-list/powertrain/{pagina}"
        cods = coletar_codigos_da_pagina(url)
        todos.extend(cods)

    # remove duplicatas e ordena
    unicos = sorted(set(todos))

    # cria DataFrame
    df = pd.DataFrame({"Code": unicos})

    # determina pasta de saída dentro de 'planilhas'
    pasta_planilhas = os.path.join(os.path.dirname(__file__), "Planilhas")
    os.makedirs(pasta_planilhas, exist_ok=True)  # cria a pasta se não existir

    # caminho completo do arquivo Excel
    arquivo = os.path.join(pasta_planilhas, "codigos_gen_autocodes.xlsx")
    df.to_excel(arquivo, index=False)  # salva sem índice
    print(f"{len(unicos)} códigos salvos em '{arquivo}'")


if __name__ == "__main__":
    main()
