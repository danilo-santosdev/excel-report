# Excel Calculations - Automação de Planilhas com Python e XlsxWriter

![Python](https://img.shields.io/badge/python-3-blue)
![Excel](https://img.shields.io/badge/Excel-XLSX-217346)
![Library](https://img.shields.io/badge/library-XlsxWriter-blue)
![Status](https://img.shields.io/badge/status-em%20desenvolvimento-yellow)
![License](https://img.shields.io/badge/license-MIT-green)

## 📌 Descrição

Projeto desenvolvido em Python para demonstrar a criação e a automação
de planilhas Excel utilizando a biblioteca **XlsxWriter**.

O programa gera um arquivo chamado `calculos.xlsx`, cria uma planilha de
inspeção, insere dados de peças e registra fórmulas para calcular a
diferença entre o valor nominal e a medição realizada.

Além de gravar as fórmulas no arquivo Excel, o Python também calcula
previamente os resultados e os fornece ao XlsxWriter como valores em
cache. Dessa forma, a planilha pode exibir os resultados mesmo antes de
ser aberta e recalculada por um aplicativo de planilhas.

------------------------------------------------------------------------

## 📷 Preview

<p align="center">
  <img src="preview.png" width="700">
</p>


O projeto gera uma planilha Excel com a seguinte estrutura:

  Peça     Nominal   Medição   Diferença
  ------ --------- --------- -----------
  A001       10,00     10,02        0,02
  A002       15,00     15,08        0,08
  A003       20,00     19,98       -0,02

------------------------------------------------------------------------

## 🚀 Funcionalidades

-   📄 Criação de arquivos Excel no formato `.xlsx`
-   📑 Criação de uma planilha chamada `Inspeção`
-   🧾 Inserção de dados a partir de listas Python
-   🎨 Formatação do cabeçalho com negrito, cores, alinhamento e bordas
-   🔢 Formatação numérica com duas casas decimais
-   🧮 Cálculo da diferença entre medição e valor nominal utilizando
    Python
-   📐 Gravação de fórmulas diretamente nas células do Excel
-   💾 Armazenamento dos resultados calculados pelo Python como valores
    em cache
-   ↔️ Ajuste da largura das colunas
-   🔄 Configuração do recálculo automático ao abrir o arquivo

------------------------------------------------------------------------

## 🛠️ Tecnologias utilizadas

-   Python 3
-   XlsxWriter

O XlsxWriter é utilizado para criar e formatar o arquivo Excel, inserir
dados e gravar fórmulas. Não é necessário ter o Microsoft Excel
instalado para gerar a planilha.

------------------------------------------------------------------------

## 🧱 Estrutura do projeto

``` text
📂 excel-report/
│
├── main.py           # Código principal
├── calculos.xlsx     # Arquivo Excel gerado pelo programa
├── requirements.txt  # Dependências do projeto
├── preview.png       # Planilha aberta
├── LICENSE           # Licença MIT (opcional)
└── README.md         # Documentação do projeto
```

------------------------------------------------------------------------

## 🧠 Como funciona

O programa utiliza uma sequência simples de operações:

1.  Cria um objeto `Workbook` para representar o arquivo Excel.
2.  Configura o modo de recálculo automático.
3.  Cria a planilha `Inspeção`.
4.  Armazena os dados de inspeção em uma lista de listas.
5.  Define formatos para o cabeçalho e para os valores numéricos.
6.  Escreve o cabeçalho e os dados na planilha.
7.  Calcula, em Python, a diferença entre a medição e o valor nominal.
8.  Grava a fórmula correspondente e o resultado calculado na célula.
9.  Ajusta a largura das colunas e finaliza o arquivo.

### Fórmula gravada no Excel

Para cada registro, o programa insere uma fórmula equivalente a:

``` excel
=C2-B2
```

### Cálculo realizado em Python

O resultado também é calculado antes de ser gravado:

``` python
diferenca = medicao - nominal
```

Em seguida, o valor é passado como quinto argumento de
`write_formula()`:

``` python
worksheet.write_formula(
    linha,
    3,
    f'=C{linha + 1}-B{linha + 1}',
    formato_numero,
    diferenca
)
```

Esse último argumento é o **valor em cache**: ele informa ao XlsxWriter
o resultado calculado previamente. O XlsxWriter não executa a fórmula; o
cálculo é feito pelo Python neste projeto, enquanto Excel ou LibreOffice
podem recalcular a fórmula quando o arquivo for aberto.

------------------------------------------------------------------------

## ▶️ Como executar

**1. Clone o repositório:**

``` bash
git clone  https://github.com/danilo-santosdev/excel-report.git
```

**2. Acesse a pasta do projeto:**

``` bash
cd excel-report
```

**3. Crie um ambiente virtual:**

``` bash
python3 -m venv venv
```

**4. Ative o ambiente virtual:**

Linux:

``` bash
source venv/bin/activate
```

Windows:

``` bash
venv\Scripts\activate
```

**5. Instale as dependências:**

``` bash
pip install -r requirements.txt
```

**6. Execute o programa:**

``` bash
python main.py
```

Após a execução, o arquivo `calculos.xlsx` será criado na pasta do
projeto.

------------------------------------------------------------------------

## 📦 Dependências

Arquivo `requirements.txt`:

``` text
XlsxWriter
```

Para instalar a dependência diretamente, também é possível executar:

``` bash
pip install XlsxWriter
```

------------------------------------------------------------------------

## ⚠️ Limitações

-   O projeto cria um novo arquivo `.xlsx`; não foi desenvolvido para
    editar arquivos Excel existentes.
-   O XlsxWriter grava fórmulas, mas não possui um mecanismo próprio
    para calculá-las.
-   Neste projeto, os resultados são calculados em Python e informados
    ao XlsxWriter como valores em cache.
-   O recálculo automático depende do aplicativo de planilhas utilizado
    para abrir o arquivo.
-   Os dados e cálculos estão definidos diretamente no código; ainda não
    há entrada de dados pelo usuário.
-   O exemplo calcula somente a diferença entre o valor nominal e a
    medição, sem classificar as peças por tolerância.

------------------------------------------------------------------------

## 🔮 Melhorias futuras

-   📥 Carregamento dos dados a partir de arquivos ou outras fontes.
-   📏 Inclusão de limites de tolerância.
-   ✅ Classificação automática de peças como aprovadas ou reprovadas.
-   🎨 Formatação condicional para destacar resultados.
-   📊 Criação de gráficos e indicadores de inspeção.
-   📋 Geração de tabelas com filtros.
-   🧮 Inclusão de cálculos estatísticos, como média, mínimo e máximo.
-   🔗 Integração com Pandas e OpenPyXL em projetos que necessitem de
    análise ou edição de planilhas existentes.

------------------------------------------------------------------------

## 📜 Licença

Distribuído sob a **Licença MIT**, caso acompanhada pelo arquivo
`LICENSE` correspondente.

Este projeto tem finalidade educacional e pode ser adaptado para estudos
e desenvolvimento de soluções de automação.

------------------------------------------------------------------------

## 👨‍💻 Autor

**Danilo Santos**

-   🐙 GitHub: https://github.com/danilo-santosdev
- 🌐 Repositório: https://github.com/danilo-santosdev/excel-report

------------------------------------------------------------------------

⭐ Se este projeto foi útil para você, deixe uma estrela no repositório.
