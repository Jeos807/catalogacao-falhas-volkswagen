from bs4 import BeautifulSoup
import re
import pandas as pd
from time import sleep
import os
from tqdm import tqdm

try:
    from selenium import webdriver
    from selenium.webdriver.edge.service import Service
    from selenium.webdriver.edge.options import Options
    from webdriver_manager.microsoft import EdgeChromiumDriverManager
    import openpyxl
    
    SELENIUM_DISPONIVEL = True
except ModuleNotFoundError as e:
    print("[AVISO] Selenium ou seus requisitos não estão disponíveis neste ambiente:", e)
    SELENIUM_DISPONIVEL = False

BASE_DTC_URL = "https://www.dtcdecode.com/Volkswagen/"
BASE_AUTOCODES_URL = "https://www.autocodes.com/"

# Altere os códigos abaixo para definir o intervalo desejado
INTERVALO_INICIAL = "P1604"
INTERVALO_FINAL = "P1604"

def codigo_entre(codigo, inicio, fim):
    return inicio <= codigo <= fim

def obter_codigos_disponiveis():
    """
    Lê uma lista local de códigos Volkswagen a partir de um arquivo .txt,
    filtra apenas códigos válidos no formato PXXXX e aplica o intervalo definido.
    """
    try:
        caminho_codigos = os.path.abspath(
            os.path.join(os.path.dirname(__file__), "..", "data", "codigos_vw.txt")
        )

        with open(caminho_codigos, "r", encoding="utf-8") as file:
            codigos = [
                linha.strip().upper()
                for linha in file
                if linha.strip()
            ]

        codigos_validos = [
            codigo
            for codigo in codigos
            if re.match(r"^P[0-9A-Z]{4}$", codigo)
        ]

        codigos_filtrados = [
            codigo
            for codigo in codigos_validos
            if codigo_entre(codigo, INTERVALO_INICIAL, INTERVALO_FINAL)
        ]

        return codigos_filtrados

    except FileNotFoundError:
        print("[ERRO] Arquivo data/codigos_vw.txt não encontrado.")
        return []

    except Exception as e:
        print("[ERRO] Não foi possível obter a lista de códigos:", e)
        return []

def fechar_aba_inicial_vazia(navegador):
    abas = navegador.window_handles
    for aba in abas:
        navegador.switch_to.window(aba)
        if navegador.current_url == "data:":
            navegador.close()
    abas = navegador.window_handles
    if abas:
        navegador.switch_to.window(abas[0])

def extrair_dtcdecode(codigo):
    if not SELENIUM_DISPONIVEL:
        return "Erro", "", ""

    edge_options = Options()
    edge_options.add_argument("--disable-gpu")
    edge_options.add_argument("--window-size=1,1")
    servico = Service(EdgeChromiumDriverManager().install())
    navegador = webdriver.Edge(service=servico, options=edge_options)

    try:
        url = BASE_DTC_URL + codigo
        navegador.get(url)
        sleep(1)
        fechar_aba_inicial_vazia(navegador)

        soup = BeautifulSoup(navegador.page_source, "html.parser")
        dl = soup.find("dl", class_="dlResult")
        if not dl:
            return "Erro", "", ""

        items = dl.find_all("dt")
        definition = description = causes = ""
        for item in items:
            label = item.text.strip().lower()
            content = item.find_next_sibling("dd")
            if not content:
                continue
            if "definition" in label:
                definition = content.text.strip()
            elif "description" in label:
                description = content.text.strip()
            elif "cause" in label:
                ul = content.find("ul")
                if ul:
                    causes = '\n'.join(li.text.strip() for li in ul.find_all("li"))
                else:
                    causes = content.text.strip()

        return definition, description, causes

    except Exception as e:
        print(f"[DTCDecode] Erro ao processar {codigo}: {e}")
        return "Erro", "", ""

    finally:
        navegador.quit()

def extrair_autocodes(codigo):
    if not SELENIUM_DISPONIVEL:
        return "Erro", "", ""

    edge_options = Options()
    edge_options.add_argument("--disable-gpu")
    edge_options.add_argument("--window-size=1,1")
    servico = Service(EdgeChromiumDriverManager().install())
    navegador = webdriver.Edge(service=servico, options=edge_options)

    try:
        url = f"{BASE_AUTOCODES_URL}{codigo.lower()}_volkswagen.html"
        navegador.get(url)
        sleep(1)
        fechar_aba_inicial_vazia(navegador)

        soup = BeautifulSoup(navegador.page_source, "html.parser")

        h1_tag = soup.find("h1")
        if h1_tag and "-" in h1_tag.text:
            definition2 = h1_tag.text.split("-", 1)[-1].strip()
        else:
            definition2 = soup.title.text.split(" - ")[-1].strip() if soup.title else ""

        description = []
        h2 = soup.find("h2", string=lambda t: t and "description" in t.lower())
        if h2:
            for tag in h2.find_all_next():
                if tag.name == "p":
                    text = tag.get_text(strip=True)
                    if "Still have questions" in text:
                        break
                    description.append(text)
                elif tag.name in ["h2", "div"]:
                    break
        
        description_text = " ".join(p.replace('\n', ' ').strip() for p in description)
        description_text = re.sub(r'\s+', ' ', description_text).strip()

        causes = []
        h2_causes = soup.find("h2", string=lambda t: t and "cause" in t.lower())
        if h2_causes:
            ul = h2_causes.find_next("ul")
            if ul:
                causes = [li.get_text(strip=True) for li in ul.find_all("li")]

        causes_text = "\r\n".join(c.replace('\n', ' ').strip() for c in causes)
        return definition2, description_text, causes_text

    except Exception as e:
        print(f"[AutoCodes] Erro ao processar {codigo}: {e}")
        return "Erro", "", ""

    finally:
        navegador.quit()


def definicao_valida(definicao):
    if not definicao:
        return False
    definicao = str(definicao).strip().lower()
    mensagens_invalidas = [
        "attention required",
        "page not found",
        "código não encontrado",
        "code not found",
        "invalid code",
        "no information",
        "não encontrado",
        "erro desconhecido",
    ]
    if not definicao or definicao in mensagens_invalidas:
        return False
    return True


def salvar_planilha_formatada(resultados, arquivo_excel):
    """
    Salva os resultados em uma planilha Excel e aplica formatação básica.
    """
    df_novo = pd.DataFrame(resultados)
    df_novo.to_excel(arquivo_excel, index=False, engine="openpyxl")

    wb = openpyxl.load_workbook(arquivo_excel)
    ws = wb.active

    ws.column_dimensions["A"].width = 10
    ws.column_dimensions["B"].width = 30
    ws.column_dimensions["C"].width = 30
    ws.column_dimensions["D"].width = 75
    ws.column_dimensions["E"].width = 50

    for row in ws.iter_rows():
        ws.row_dimensions[row[0].row].height = 22.5
        for cell in row:
            cell.alignment = openpyxl.styles.Alignment(
                wrap_text=True,
                vertical="center",
                horizontal="left"
            )

    for cell in ws["A"]:
        cell.alignment = openpyxl.styles.Alignment(
            wrap_text=True,
            vertical="center",
            horizontal="center"
        )

    for cell in ws[1]:
        cell.alignment = openpyxl.styles.Alignment(
            wrap_text=True,
            vertical="center",
            horizontal="center"
        )

    wb.save(arquivo_excel)


def main():
    """
    Executa a coleta de códigos DTC Volkswagen e gera uma planilha Excel.
    """
    pasta_saida = os.path.abspath(
        os.path.join(os.path.dirname(__file__), "..", "data", "saidas")
    )
    os.makedirs(pasta_saida, exist_ok=True)

    arquivo_excel = os.path.join(pasta_saida, "codigos_p_vw_novo.xlsx")

    todos_codigos = obter_codigos_disponiveis()
    novos_resultados = []

    print(
        f"Coletando códigos Volkswagen entre {INTERVALO_INICIAL} e {INTERVALO_FINAL}: "
        f"{len(todos_codigos)} encontrados"
    )

    for codigo in tqdm(todos_codigos, desc="Coletando códigos"):
        print(f"\nProcessando {codigo}...")

        def1, desc1, causes1 = extrair_dtcdecode(codigo)
        def2, desc2, causes2 = extrair_autocodes(codigo)

        if definicao_valida(def1):
            novos_resultados.append({
                "Code": codigo,
                "Definition": def1,
                "Definition 2": def2,
                "Description": f"{desc1}\n\n{desc2}".strip(),
                "Cause": f"{causes1}\n\n{causes2}".strip()
            })
        else:
            print(f"[AVISO] Código {codigo} ignorado por estar incompleto ou inválido.")

        sleep(0.5)

    if novos_resultados:
        salvar_planilha_formatada(novos_resultados, arquivo_excel)
        print(f"\nArquivo '{arquivo_excel}' gerado com sucesso!")
    else:
        print("\nNenhum código válido foi encontrado nesta execução. Nenhuma planilha foi gerada.")


if __name__ == "__main__":
    main()
