<div align="center">

# 🤖 Automação de Tratamento e Preenchimento Semanal de Planilhas (Python + Excel)

**Protótipo de ETL Automatizado que Consolida Múltiplas Bases `.csv` de Compras, Vendas e Estoque e Gera Planilha Semanal Excel com Nomenclatura Dinâmica por Calendário**

![Python](https://img.shields.io/badge/Python-3776AB?style=for-the-badge&logo=python&logoColor=white)
![Pandas](https://img.shields.io/badge/Pandas-150458?style=for-the-badge&logo=pandas&logoColor=white)
![OpenPyXL](https://img.shields.io/badge/OpenPyXL-217346?style=for-the-badge&logo=microsoftexcel&logoColor=white)
![Microsoft Excel](https://img.shields.io/badge/Excel-217346?style=for-the-badge&logo=microsoftexcel&logoColor=white)
![CSV](https://img.shields.io/badge/ETL%20CSV-0F172A?style=for-the-badge&logo=files&logoColor=white)

</div>

---

## 🎯 Visão Resolutiva do Projeto

### 1. Problema
No fechamento semanal de operações de **Compras, Vendas e Estoque**, consolidar manualmente várias exportações `.csv` vindas do ERP em uma planilha gerencial Excel exige tempo repetitivo, aumenta o risco de erros de digitação, divergências de conversão de unidades (baldes em kg vs. potes em gramas), problemas de codificação de caracteres (`UTF-8` / `Latin1`) e falhas ao atualizar datas e nomes de arquivos semana após semana.

### 2. Raciocínio
Para eliminar o trabalho manual mantendo **compatibilidade total com o modelo Excel já usado pela operação**, a automação foi desenhada em **Python** (`pandas` + `openpyxl`) com foco em robustez e rastreabilidade:
- **Leitura tolerante de arquivos `.csv` / `.xlsx`:** busca automática por palavras-chave (`controle`/`compra`, `venda`, `estoque`), suporte a `utf-8-sig` e `latin1`, separador `;` ou `,` e remoção de colunas vazias (`Unnamed`).
- **Regras de negócio e higienização integradas:** filtragem automática de devoluções abaixo do corte operacional, classificação de produtos por categoria e conversão de embalagens para **quilogramas (KG)** via expressão regular (`regex`).
- **Gestão automática de calendário:** identificação da última planilha gerada para calcular automaticamente o novo ciclo semanal (**quinta-feira a quarta-feira**), atualizar os cabeçalhos internos e salvar o arquivo com o novo período no nome.

### 3. Solução
Script [`automacao_quinta.py`](automacao_quinta.py) responsável por executar todo o fluxo de ponta a ponta:

1. **Detecção dinâmica de período e nome do arquivo:**
   - Localiza a última planilha `PLANILHA SEMANAL *.xlsx` (ou modelo base `resumo semanal*.xlsx`).
   - Extrai a data final via regex (`---\s*(\d{2})-(\d{2})`) e calcula automaticamente a próxima semana (**quinta-feira até quarta-feira**).
   - Gera o arquivo de saída com nome padronizado: `PLANILHA SEMANAL DD-MM --- DD-MM.xlsx`.
2. **ETL de Compras (`controle_azeitonas.csv`):**
   - Remove registros com `Evento financeiro = "Devolução"` e `Quantidade < 500`.
   - Agrupa `Quantidade` e `Valor total` por grupo de produto.
3. **ETL de Vendas (`tabela_vendas_azeitonas 1(in).csv`):**
   - Extrai o peso unitário do nome do produto via regex (`B` = quilogramas, `P` = gramas ÷ 1000).
   - Converte quantidade vendida para **KG** (`Qtd_Kg`) e consolida `Valor total`.
4. **ETL de Estoque (`tabela_estoque_azeitonas(in).csv`):**
   - Respeita a unidade de medida original (`kg` direto ou conversão por embalagem) e consolida `Estoque_Kg` e `cmv medio`.
5. **Preenchimento seguro do Excel (`openpyxl`):**
   - Duplica o modelo preservando layout, formatação e fórmulas existentes (ex.: coluna `G` mantendo `=B+D-H`).
   - Atualiza os cabeçalhos de semana (`B1` e `J1`), preenche colunas `B, C, D, E, H, I` nas linhas `3–7` com máscara `#,##0.00` e atualiza os totais na linha `8` (`=SUM(...)`).

### 4. Resultado
Redução do esforço manual de fechamento semanal para um único comando, padronização da nomenclatura histórica das planilhas, maior confiabilidade nos cálculos de conversão de peso e preservação das fórmulas gerenciais existentes no Excel.

---

## 📂 Arquivos do Repositório

| Arquivo | Função |
| :--- | :--- |
| [`automacao_quinta.py`](automacao_quinta.py) | Script principal da automação (ETL + cálculo de calendário + preenchimento Excel) |
| [`controle_azeitonas.csv`](controle_azeitonas.csv) | Base `.csv` de exemplo — Compras e Devoluções *(dados fictícios)* |
| [`tabela_vendas_azeitonas 1(in).csv`](tabela_vendas_azeitonas%201(in).csv) | Base `.csv` de exemplo — Vendas por embalagem *(dados fictícios)* |
| [`tabela_estoque_azeitonas(in).csv`](tabela_estoque_azeitonas(in).csv) | Base `.csv` de exemplo — Estoque e CMV Médio *(dados fictícios)* |
| [`PLANILHA SEMANAL 07-01 --- 13-01.xlsx`](PLANILHA%20SEMANAL%2007-01%20---%2013-01.xlsx) | Planilha semanal Excel gerada/modelo de saída com nomenclatura automática |
| [`requirements.txt`](requirements.txt) | Dependências Python (`pandas`, `openpyxl`) |
| [`.gitignore`](.gitignore) | Regras para ignorar caches Python, temporários do Excel (`~$*`) e dados sensíveis |

---

## 📊 Mapeamento de Categorias e Colunas no Excel

### Categorização automática (`classificar_azeitona`)
| Termo identificado no produto | Grupo no Excel | Linha |
| :--- | :--- | :---: |
| `azeitona verde inteira` | `whole olive` | `3` |
| `azeitona verde sem caroço` / `sem caroco` | `pitted olive` | `4` |
| `azeitona verde fatiada` | `sliced olive` | `5` |
| `azeitona preta` | `black olives` | `6` |
| *Demais itens* | `other olive` | `7` |

### Colunas preenchidas em `Planilha1`
- **Coluna `B`:** Compras (KG)
- **Coluna `C`:** Compras (R$)
- **Coluna `D`:** Vendas (KG)
- **Coluna `E`:** Vendas (R$)
- **Coluna `F`:** Separadora (`-`)
- **Coluna `G`:** Fórmula preservada (`=B+D-H`)
- **Coluna `H`:** Estoque (KG)
- **Coluna `I`:** Estoque (R$ / CMV Médio)
- **Linha `8`:** Totais dinâmicos `=SUM(col3:col7)`

---

## ▶️ Como Executar Localmente

1. **Instale as dependências:**
   ```bash
   pip install -r requirements.txt
   ```
2. **Prepare a pasta de entrada:**
   - Crie uma subpasta chamada `arquivos_erp/` no mesmo diretório do script `automacao_quinta.py`.
   - Coloque os arquivos `.csv` (ou `.xlsx`) de **compras**, **vendas** e **estoque** dentro de `arquivos_erp/` (neste repositório, os arquivos de exemplo estão na raiz para fácil visualização).
3. **Execute o script:**
   ```bash
   python automacao_quinta.py
   ```
4. Ao final, uma nova planilha será salva automaticamente no mesmo diretório com o período da semana seguinte no formato `PLANILHA SEMANAL DD-MM --- DD-MM.xlsx`.

---

<div align="center">
  <sub>Desenvolvido por <a href="https://github.com/AdriellyMenezes">Adrielly Menezes Viana</a> — Graduanda em Gestão da Tecnologia da Informação (Fatec Jundiaí)</sub>
</div>
