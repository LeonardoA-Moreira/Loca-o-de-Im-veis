# 🏠 Sistema de Locação de Imóveis

![Python](https://img.shields.io/badge/Python-3-3776AB?style=flat-square&logo=python&logoColor=white)
![pandas](https://img.shields.io/badge/pandas-DataFrames-150458?style=flat-square&logo=pandas&logoColor=white)
![Jupyter](https://img.shields.io/badge/Jupyter-Notebook-F37626?style=flat-square&logo=jupyter&logoColor=white)
![Excel](https://img.shields.io/badge/Excel-Base_de_dados-217346?style=flat-square)

**Da consulta de disponibilidade ao cálculo de uma locação: regras de negócio aplicadas com Python e pandas.**

Protótipo interativo que organiza operações de locação de imóveis em um Jupyter Notebook. A partir de uma planilha Excel, permite consultar o catálogo, filtrar imóveis e simular reservas, cancelamentos e devoluções, com menus específicos para usuário e administração.

**50 imóveis na base · 11 campos por registro · 8 opções de filtro · 2 menus de operação**

> Projeto de portfólio com foco em lógica de programação, manipulação de dados e regras de negócio. A persistência das alterações está em evolução, conforme descrito ao final deste README.

[Explorar o notebook](Locacao-Imoveis.ipynb) · [Consultar a base de dados](imoveis_data_de_hoje.xlsx)

## O que o projeto demonstra

O desafio é transformar informações de uma planilha em um fluxo de atendimento: encontrar um imóvel, verificar disponibilidade, calcular valores e acompanhar devoluções.

| Competência | Aplicação no código |
| --- | --- |
| Organização de código | Funções dedicadas a consultas, locação, cancelamento, devolução e administração. |
| Manipulação de dados | Filtros com pandas, seleção por ID, atualização de registros e criação de DataFrames. |
| Regras de negócio | Cálculo de diárias, reembolso por antecedência e multa por atraso. |
| Tratamento de datas | Conversão de entradas, comparação de períodos e identificação de devoluções atrasadas. |
| Validação de entradas | Tratamento de IDs inexistentes, indisponibilidade e entradas inválidas em diferentes operações. |
| Integração com arquivos | Leitura e exportação de dados em Excel com pandas e openpyxl. |

## Funcionalidades

| Menu | Operações disponíveis no notebook |
| --- | --- |
| Usuário | Listar imóveis disponíveis, consultar por ID, simular locação, devolver imóvel e cancelar reserva. |
| Administrativo | Consultar imóveis alugados e atrasados, acompanhar devoluções do dia, cadastrar, remover e recarregar a base. |

A consulta oferece filtros por **tipo de imóvel, quartos, banheiros, cidade, bairro, faixa de diária, disponibilidade em uma data e avaliação**. Os filtros são selecionados individualmente pelo menu.

Os dois menus organizam a navegação; esta versão não implementa autenticação ou permissões de acesso.

## Regras de negócio

As regras abaixo são usadas na simulação do projeto.

### Locação e devolução

- O imóvel deve existir e estar marcado como disponível para ser locado.
- A data de entrada não pode estar no passado, e a saída deve ser posterior à entrada.
- O valor da locação é calculado por **diária × quantidade de dias**.
- A devolução com atraso calcula uma multa de **10% da diária por dia de atraso**.
- A remoção de um imóvel é bloqueada quando ele não está disponível.

**Exemplo ilustrativo:** uma diária de R$ 200,00 por três dias resulta em R$ 600,00. Dois dias de atraso, com essa mesma diária, geram uma multa de R$ 40,00.

### Cancelamento

| Antecedência em relação à entrada | Reembolso calculado |
| --- | --- |
| Mais de 10 dias | 100% do valor da reserva |
| De 3 a 10 dias | 50% do valor da reserva |
| De 1 a 2 dias | Sem reembolso |
| Na data de entrada ou depois | Cancelamento bloqueado |

Os valores são calculados e exibidos pelo programa; não há integração com pagamentos.

## Tecnologias

- **Python 3:** funções, estruturas condicionais, laços e tratamento de exceções.
- **pandas:** leitura da base e manipulação dos registros em DataFrames.
- **openpyxl:** suporte à leitura e escrita de arquivos `.xlsx` pelo pandas.
- **datetime:** operações com a data atual e formatação de datas.
- **Jupyter Notebook:** execução interativa das células e exibição das tabelas.

## Estrutura do projeto

```text
.
├── Locacao-Imoveis.ipynb        # Código, funções e menus interativos
├── imoveis_data_de_hoje.xlsx    # Base inicial dos imóveis
└── README.md                   # Apresentação e instruções de execução
```

As operações de cadastro e remoção podem gerar o arquivo `imoveis_com_datas_aleatorias.xlsx` no diretório de execução.

## Como executar no VS Code

### 1. Preparar o ambiente

Baixe ou clone o repositório e abra a pasta do projeto no VS Code. É necessário ter Python 3 e as extensões **Python** e **Jupyter** instalados no editor.

No terminal dessa pasta, crie um ambiente virtual e instale as dependências.

**Windows / PowerShell:**

```powershell
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install pandas openpyxl ipykernel
```

**Linux / macOS:**

```bash
python3 -m venv .venv
.venv/bin/python -m pip install pandas openpyxl ipykernel
```

Abra `Locacao-Imoveis.ipynb` e selecione o interpretador da pasta `.venv` como kernel do notebook.

### 2. Ajustar o caminho da planilha

A versão atual do notebook contém caminhos absolutos da máquina de desenvolvimento em dois pontos. Para executar em outro computador, mantenha o Excel ao lado do notebook e faça os ajustes abaixo.

Na célula que carrega a base, use:

```python
from pathlib import Path
import pandas as pd

ARQUIVO_IMOVEIS = Path("imoveis_data_de_hoje.xlsx")
imoveis = pd.read_excel(ARQUIVO_IMOVEIS)

imoveis.head()
```

Na célula que define a função de atualização, use:

```python
def atualizar_datafreme():
    return pd.read_excel(ARQUIVO_IMOVEIS)
```

O nome `atualizar_datafreme` foi mantido para corresponder às chamadas existentes no projeto.

O diretório de execução precisa ser a pasta que contém a planilha. Se ocorrer `FileNotFoundError`, execute `print(Path.cwd())` para conferir a pasta atual e ajuste `ARQUIVO_IMOVEIS` para o local correto.

### 3. Iniciar o sistema

Execute as células de cima para baixo: primeiro as importações e a leitura da planilha, depois as definições das funções. A última célula inicia a interação:

```python
menu()
```

Informe as opções nas caixas de entrada do notebook. Ao alterar uma função, execute novamente sua célula antes de iniciar o menu.

## Demonstração rápida

O menu inicial apresenta:

```text
Bem vindo ao Sistema de Locação de Imóveis!
[0]. Interface de Usuário
[1]. Interface Administrativo
[2]. Sair
```

Para conhecer o projeto por meio de uma consulta:

1. Digite `0` para entrar no menu do usuário.
2. Digite `0` para listar os imóveis disponíveis.
3. Responda `n` à pergunta sobre filtros para visualizar a tabela.
4. Digite `5` para encerrar o menu do usuário.

Para explorar os relatórios, execute `menu()` novamente, escolha `1` e utilize as opções administrativas de consulta.

## Organização da base

A planilha fornecida contém **50 registros e 11 colunas**:

| Grupo | Colunas |
| --- | --- |
| Identificação | `ID`, `Tipo de Imóvel` |
| Características | `Quartos`, `Banheiros` |
| Localização | `Cidade`, `Bairro` |
| Valor e avaliação | `diaria`, `Avaliação` |
| Situação da locação | `Disponibilidade`, `Data de entrada`, `Data de Saída` |

Os nomes das colunas, incluindo acentos e maiúsculas, são usados diretamente pelo código. As datas solicitadas ao usuário seguem o formato `dd/mm/aaaa`.

## Estado atual e evolução

A leitura da planilha e os fluxos de consulta de imóveis disponíveis e alugados foram verificados com **Python 3.14.7, pandas 3.0.5 e openpyxl 3.1.5**. O projeto ainda não possui uma suíte de testes automatizados.

**Persistência:** cadastro e remoção exportam para `imoveis_com_datas_aleatorias.xlsx`, enquanto a atualização lê `imoveis_data_de_hoje.xlsx`. Locação, cancelamento e devolução alteram o DataFrame em memória, e a recarga feita pelo menu pode descartar essas alterações. A unificação da gravação e da leitura é a próxima melhoria necessária para conservar as operações entre execuções.

Próximas melhorias propostas:

- [ ] Centralizar leitura e gravação em uma única fonte de dados.
- [ ] Substituir os caminhos absolutos do notebook por uma configuração compartilhada.
- [ ] Reforçar as validações de entradas vazias, datas e limites numéricos.
- [ ] Organizar a navegação com laços, eliminando chamadas recursivas dos menus.
- [ ] Separar acesso a dados, regras de negócio e interface em módulos Python.
- [ ] Criar testes para consultas, cancelamento, devolução e persistência.
- [ ] Evoluir o armazenamento para SQLite e desenvolver uma interface web.
