# Catalogação de Falhas de Veículos Volkswagen

Projeto em Python para automatizar a coleta, organização e catalogação de códigos de falhas automotivas DTC (*Diagnostic Trouble Codes*) relacionados a veículos Volkswagen e códigos genéricos de Powertrain.

O projeto foi desenvolvido como estudo prático de automação, web scraping, tratamento de dados e geração de planilhas técnicas em Excel.

## Objetivo

O objetivo deste projeto é facilitar a consulta e organização de códigos de falhas automotivas, reunindo informações como:

* código DTC;
* definição da falha;
* descrição técnica;
* possíveis causas;
* tipo do código;
* informações de diagnóstico, quando disponíveis.

Em vez de pesquisar manualmente código por código em diferentes páginas, os scripts automatizam parte desse processo e geram planilhas estruturadas para consulta.

## Contexto

Códigos DTC são utilizados em diagnósticos automotivos para identificar falhas em sistemas do veículo, como motor, transmissão, sensores, atuadores e comunicação eletrônica.

Este projeto nasceu da necessidade de organizar códigos de falhas do tipo Powertrain, principalmente códigos iniciados com a letra `P`, com foco inicial em veículos Volkswagen.

## Funcionalidades

* Coleta automatizada de códigos DTC Volkswagen.
* Coleta de códigos genéricos de Powertrain.
* Consulta automatizada a páginas públicas de referência técnica.
* Extração de informações como definição, descrição, causas e diagnóstico.
* Organização dos dados em planilhas Excel.
* Formatação automática das planilhas geradas.
* Separação entre scripts, exemplos de saída e documentação.

## Tecnologias utilizadas

* Python
* Selenium
* BeautifulSoup
* pandas
* openpyxl
* webdriver-manager
* tqdm
* regex

## Estrutura do projeto

```text
catalogacao-falhas-volkswagen/
│
├── data/
│   ├── codigos_vw.txt
│   └── exemplos/
│       ├── codigos_gerais_exemplo.xlsx
│       └── codigos_vw_exemplo.xlsx
│
├── docs/
│   └── fontes.md
│
├── src/
│   ├── catalogacao_codigos_gerais.py
│   ├── coletar_codigos_vw.py
│   └── lista_de_codigos_gerais.py
│
├── .gitignore
├── LICENSE
├── README.md
└── requirements.txt
```

## Scripts principais

### `coletar_codigos_vw.py`

Script voltado para códigos Volkswagen.

Ele lê uma lista local de códigos, filtra os códigos dentro do intervalo definido e consulta fontes externas para coletar informações como definição, descrição e possíveis causas.

A saída é uma planilha Excel formatada com colunas como:

* `Code`
* `Definition`
* `Definition 2`
* `Description`
* `Cause`

### `catalogacao_codigos_gerais.py`

Script voltado para códigos genéricos de Powertrain.

Ele lê uma planilha com códigos, filtra os códigos dentro de um intervalo definido e consulta diferentes fontes para montar uma planilha com informações técnicas.

A saída possui colunas como:

* `Code`
* `Type`
* `Description`
* `Causes`
* `Diagnosis`
* `Set Conditions`

### `lista_de_codigos_gerais.py`

Script utilizado para coletar uma lista de códigos genéricos de Powertrain a partir de páginas públicas e salvar os códigos em uma planilha Excel.

Esse script serve como etapa auxiliar para alimentar o processo de catalogação dos códigos gerais.

## Como executar

### 1. Clone o repositório

```bash
git clone https://github.com/Jeos807/catalogacao-falhas-volkswagen.git
```

### 2. Acesse a pasta do projeto

```bash
cd catalogacao-falhas-volkswagen
```

### 3. Crie um ambiente virtual

No Windows:

```bash
python -m venv .venv
.venv\Scripts\activate
```

No Linux/macOS:

```bash
python -m venv .venv
source .venv/bin/activate
```

### 4. Instale as dependências

```bash
pip install -r requirements.txt
```

### 5. Execute um dos scripts

Para coletar códigos Volkswagen:

```bash
python src/coletar_codigos_vw.py
```

Para catalogar códigos gerais:

```bash
python src/catalogacao_codigos_gerais.py
```

Para gerar a lista de códigos gerais:

```bash
python src/lista_de_codigos_gerais.py
```

## Configuração dos intervalos

Os scripts utilizam constantes para definir o intervalo de códigos que será processado.

Exemplo:

```python
INTERVALO_INICIAL = "P1604"
INTERVALO_FINAL = "P1681"
```

Para processar outro intervalo, altere esses valores diretamente no script desejado.

## Exemplos de saída

A pasta `data/exemplos/` contém planilhas de exemplo geradas durante o desenvolvimento do projeto.

Esses arquivos servem apenas como demonstração do formato de saída esperado.

## Aviso sobre scraping

Este projeto realiza coleta automatizada de informações em páginas públicas. Por isso, os scripts podem deixar de funcionar caso a estrutura dos sites consultados seja alterada.

Além disso, a execução pode demorar, principalmente nos scripts que utilizam Selenium para acessar muitas páginas.

## Observação sobre os dados

Durante o desenvolvimento, páginas públicas foram utilizadas como referência para montar listas e informações de códigos DTC.

Arquivos HTML baixados localmente durante o desenvolvimento não são redistribuídos neste repositório, para evitar publicação de conteúdo de terceiros. O repositório mantém apenas os scripts de automação, documentação e exemplos reduzidos de saída.

## Desenvolvimento com auxílio de IA

Este projeto foi desenvolvido com auxílio de ferramentas de inteligência artificial para acelerar a escrita e organização do código.

A ideia, o objetivo, a validação do fluxo, a aplicação prática e a organização do projeto foram definidos pelo autor.

## Status do projeto

Projeto funcional e publicado como material de estudo e portfólio.

Possíveis melhorias futuras:

* permitir configuração dos intervalos por argumentos no terminal;
* melhorar o tratamento de erros;
* gerar logs de execução;
* criar uma interface simples para consulta dos códigos;
* exportar também em CSV ou JSON;
* melhorar a organização das fontes de dados;
* adicionar testes automatizados.

## Licença

Este projeto está licenciado sob a licença MIT. Consulte o arquivo `LICENSE` para mais detalhes.

## Autor

Desenvolvido por **Jeosvan Ramos de Oliveira**.
