import os
import time
import re
import pandas as pd
from tqdm import tqdm
from selenium import webdriver
from selenium.webdriver.edge.service import Service
from selenium.webdriver.common.by import By
from selenium.webdriver.edge.options import Options
from bs4 import BeautifulSoup
from openpyxl import load_workbook
from openpyxl.styles import Alignment
from webdriver_manager.microsoft import EdgeChromiumDriverManager

# URLs base dos sites utilizados
BASE_DTC_URL_TEMPLATE = "https://www.dtcdecode.com/{fabricante}/{codigo}"
BASE_AUTOCODES_URL = "https://www.autocodes.com"
BASE_DTCS_URL = "https://www.dtcsearch.com"

# Intervalo de códigos genéricos a serem processados
INTERVALO_INICIAL = input("Código inicial: ").strip().upper()
INTERVALO_FINAL = input("Código final: ").strip().upper()

# Marcas a serem consultadas no dtcdecode.com
FABRICANTES = ["Ford", "Chevrolet", "Fiat", "Volkswagen"]

# Verifica se um código está dentro do intervalo especificado
def codigo_entre(codigo, inicio, fim):
    return inicio <= codigo <= fim

# Lê o arquivo Excel e extrai a lista de códigos válidos
def obter_codigos_disponiveis():
    try:
        caminho = os.path.join(os.path.dirname(__file__), "Planilhas/codigos_gen_autocodes.xlsx")
        df = pd.read_excel(caminho)
        codigos = df['Code'].dropna().astype(str).str.upper().str.strip()

        # Filtrar apenas códigos com formato "P" seguido de 4 dígitos numéricos
        codigos_filtrados = codigos[codigos.str.match(r'^P\d{4}$')]

        # Filtrar também pelo intervalo definido
        codigos_filtrados = codigos_filtrados[codigos_filtrados.apply(lambda x: codigo_entre(x, INTERVALO_INICIAL, INTERVALO_FINAL))]

        return codigos_filtrados.tolist()
    except Exception as e:
        print("[ERRO] ao obter lista de códigos:", e)
        return []

# Função utilitária para acessar uma página com Selenium e retornar o conteúdo
# Se a página não existir (erro 404), retorna None
def acessar_com_selenium(url):
    options = Options()
    options.add_argument("--window-size=1,1")

    driver = webdriver.Edge(
        service=Service(EdgeChromiumDriverManager().install()),
        options=options
    )

    try:
        driver.get(url)
        time.sleep(2)

        if "cannot be found" in driver.page_source:
            return None

        return driver.page_source
    except Exception as e:
        print(f"[ERRO] ao acessar {url} - {e}")
        return None
    finally:
        driver.quit()

# Extrai as informações da tabela principal do DTCSearch
def extrair_info_dtcsearch(codigo):
    try:
        url = f"{BASE_DTCS_URL}/{codigo}"
        html = acessar_com_selenium(url)
        if not html:
            return ""

        soup = BeautifulSoup(html, 'html.parser')
        table = soup.find("table", class_="one")
        if table:
            linha_type = table.find("th", string="Type")
            if linha_type:
                return linha_type.find_next("td").get_text(strip=True)
        return ""
    except Exception as e:
        print(f"[ERRO] ao extrair Type de {codigo}: {e}")
        return ""

# Extrai informações de uma marca específica no DTCDecode (descrição, causas e diagnóstico)
def extrair_infos_dtcdecode(codigo):
    descricoes = []
    causas = []
    diagnosticos = []

    for fabricante in FABRICANTES:
        url = BASE_DTC_URL_TEMPLATE.format(fabricante=fabricante, codigo=codigo)
        html = acessar_com_selenium(url)
        if not html:
            continue

        soup = BeautifulSoup(html, 'html.parser')

        desc_tag = soup.find("dt", string="Description:")
        if desc_tag:
            dd = desc_tag.find_next("dd")
            if dd:
                descricoes.append(f"[{fabricante}]\n" + dd.get_text(strip=True))

        causas_tag = soup.find("dt", string="Cause:")
        if causas_tag:
            dd = causas_tag.find_next("dd")
            if dd and dd.find("ul"):
                itens = [li.get_text(strip=True) for li in dd.find_all("li")]
                causas.append(f"[{fabricante}]\n" + "\n".join(itens))

        diag_tag = soup.find("dt", string="Diagnosis:")
        if diag_tag:
            dd = diag_tag.find_next("dd")
            if dd:
                diagnosticos.append(f"[{fabricante}]\n" + dd.get_text(strip=True))

    return "\n\n".join(descricoes), "\n\n".join(causas), "\n\n".join(diagnosticos)

# Extrai a descrição geral do código a partir do AutoCodes.com (também incluir como causa e diagnóstico se aplicável)
def extrair_infos_autocodes(codigo):
    try:
        url = f"{BASE_AUTOCODES_URL}/{codigo.lower()}.html"
        html = acessar_com_selenium(url)
        if not html:
            return "", "", ""

        soup = BeautifulSoup(html, "html.parser")
        descricao = ""
        causas = []

        h2 = soup.find("h2", string=re.compile(f"Code {codigo} .*Description", re.I))
        if h2:
            p = h2.find_next("p")
            if p:
                descricao = f"[AutoCodes]\n{p.get_text(strip=True)}"

        h2_causas = soup.find("h2", string=lambda t: t and "Cause" in t)
        if h2_causas:
            ul = h2_causas.find_next("ul")
            if ul:
                causas = [li.get_text(strip=True) for li in ul.find_all("li")]

        causas_texto = f"[AutoCodes]\n" + "\n".join(causas) if causas else ""
        return descricao, causas_texto, ""
    except Exception as e:
        print(f"[ERRO] ao extrair informações do AutoCodes: {e}")
        return "", "", ""

# Salva e formata os dados em uma planilha Excel
def salvar_planilha_formatada(dados, caminho_saida):
    df = pd.DataFrame(dados)
    df.to_excel(caminho_saida, index=False)

    wb = load_workbook(caminho_saida)
    ws = wb.active

    alinhamento_centro = Alignment(horizontal="center", vertical="center", wrap_text=True)
    alinhamento_esquerda = Alignment(horizontal="left", vertical="top", wrap_text=True)

    for col in ws.iter_cols(min_row=1, max_row=1):
        for cell in col:
            cell.alignment = alinhamento_centro

    for row in ws.iter_rows(min_row=2):
        row[0].alignment = alinhamento_centro  # Coluna Code
        for cell in row[1:]:
            cell.alignment = alinhamento_esquerda

    for row in ws.iter_rows():
        ws.row_dimensions[row[0].row].height = 22.5

    ws.column_dimensions['A'].width = 8      # Code
    ws.column_dimensions['B'].width = 25     # Type
    ws.column_dimensions['C'].width = 50     # Description
    ws.column_dimensions['D'].width = 40     # Causes
    ws.column_dimensions['E'].width = 30     # Diagnosis
    ws.column_dimensions['F'].width = 25     # Set Conditions

    wb.save(caminho_saida)

# Função principal
def main():
    codigos = obter_codigos_disponiveis()
    print(f"Coletando códigos entre {INTERVALO_INICIAL} e {INTERVALO_FINAL}: {len(codigos)} encontrados")

#   nome_arquivo = input("Qual será o nome dessa nova planilha? (sem .xlsx): ").strip()
#   if not nome_arquivo:
#       nome_arquivo = "Codigos_P_Montadoras_Novo"

    dados = []
    for codigo in tqdm(codigos, desc="Processando códigos"):
        tipo = extrair_info_dtcsearch(codigo)
        descricao_dtcdecode, causas_dtcdecode, diag_dtcdecode = extrair_infos_dtcdecode(codigo)
        descricao_autocodes, causas_autocodes, _ = extrair_infos_autocodes(codigo)

        descricao_completa = "\n\n".join(filter(None, [descricao_dtcdecode, descricao_autocodes]))
        causas_completa = "\n\n".join(filter(None, [causas_dtcdecode, causas_autocodes]))
        diagnostico_completo = diag_dtcdecode.strip()

        dados.append({
            "Code": codigo,
            "Type": tipo,
            "Description": descricao_completa,
            "Causes": causas_completa,
            "Diagnosis": diagnostico_completo,
            "Set Conditions": ""
        })

    caminho_saida = os.path.join(os.path.dirname(__file__), f"Planilhas/{INTERVALO_INICIAL} a {INTERVALO_FINAL}.xlsx")
    salvar_planilha_formatada(dados, caminho_saida)
    print("\n[SUCESSO] Planilha gerada com sucesso!")

if __name__ == "__main__":
    main()
