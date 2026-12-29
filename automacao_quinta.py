import os
import re
import glob
import shutil
import traceback
from datetime import datetime, timedelta
import pandas as pd
import openpyxl

try:
    # 1. LOCALIZAR AUTOMATICAMENTE A PASTA ONDE O SCRIPT ESTÁ SALVO
    pasta_base = os.path.dirname(os.path.abspath(__file__))
    pasta_erp = os.path.join(pasta_base, "arquivos_erp")

    if not os.path.exists(pasta_erp):
        raise FileNotFoundError(f"A pasta 'arquivos_erp' não foi encontrada em: {pasta_base}")

    def encontrar_arquivo_erp(palavras_chave: list[str], descricao: str) -> str:
        """Busca automaticamente o arquivo na pasta arquivos_erp (aceita .csv ou .xlsx)."""
        arquivos = [
            f for f in os.listdir(pasta_erp)
            if not f.startswith("~$") and f.lower().endswith((".csv", ".xlsx"))
        ]
        for palavra in palavras_chave:
            for arq in arquivos:
                if palavra in arq.lower():
                    return os.path.join(pasta_erp, arq)
        raise FileNotFoundError(
            f"Não encontrei o arquivo de {descricao} dentro de 'arquivos_erp'.\n"
            f"Arquivos encontrados na pasta: {arquivos}"
        )

    def ler_tabela_erp(caminho: str) -> pd.DataFrame:
        if caminho.lower().endswith(".csv"):
            # Tenta ler tanto em UTF-8 quanto em Latin1 (padrão do Excel em Português)
            for enc in ("utf-8-sig", "latin1"):
                try:
                    df = pd.read_csv(caminho, sep=";", encoding=enc, decimal=",", thousands=".")
                    if len(df.columns) <= 1:
                        df = pd.read_csv(caminho, sep=",", encoding=enc)
                    # Remove colunas totalmente vazias criadas por ';' extra no final da linha
                    df = df.loc[:, ~df.columns.str.contains("^Unnamed", case=False)]
                    return df
                except UnicodeDecodeError:
                    continue
            raise ValueError(f"Não foi possível decodificar o arquivo: {caminho}")
        return pd.read_excel(caminho)

    # 2. DEFINIR AS DATAS DA SEMANA (QUINTA-FEIRA ATÉ QUARTA-FEIRA) E MODELO BASE
    planilhas_geradas = [
        f for f in glob.glob(os.path.join(pasta_base, "PLANILHA SEMANAL *.xlsx"))
        if not os.path.basename(f).startswith("~$")
    ]

    if not planilhas_geradas:
        modelos = [
            f for f in glob.glob(os.path.join(pasta_base, "resumo semanal*.xlsx"))
            if not os.path.basename(f).startswith("~$")
        ]
        if not modelos:
            raise FileNotFoundError(f"Arquivo modelo 'resumo semanal.xlsx' não encontrado em: {pasta_base}")
        ultima_planilha = max(modelos, key=os.path.getmtime)
        dt_inicio = datetime(2026, 12, 17)
        dt_fim = datetime(2026, 12, 23)
    else:
        ultima_planilha = max(planilhas_geradas, key=os.path.getmtime)
        match_data = re.search(r"---\s*(\d{2})-(\d{2})", os.path.basename(ultima_planilha))
        if match_data:
            dia_fim, mes_fim = int(match_data.group(1)), int(match_data.group(2))
            ano_ref = datetime.fromtimestamp(os.path.getmtime(ultima_planilha)).year
            ultima_quarta = datetime(ano_ref, mes_fim, dia_fim)
            dt_inicio = ultima_quarta + timedelta(days=1)  # Quinta-feira seguinte
            dt_fim = dt_inicio + timedelta(days=6)         # Quarta-feira seguinte
        else:
            hoje = datetime.now()
            dias_desde_quinta = (hoje.weekday() - 3) % 7
            dt_inicio = hoje - timedelta(days=dias_desde_quinta)
            dt_fim = dt_inicio + timedelta(days=6)

    prox_inicio = dt_fim + timedelta(days=1)
    prox_fim = prox_inicio + timedelta(days=6)

    periodo_atual_str = f"{dt_inicio.strftime('%d-%m')} --- {dt_fim.strftime('%d-%m')}"
    periodo_prox_str = f"{prox_inicio.strftime('%d-%m')} --- {prox_fim.strftime('%d-%m')}"

    nome_novo_arquivo = f"PLANILHA SEMANAL {periodo_atual_str}.xlsx"
    nova_planilha = os.path.join(pasta_base, nome_novo_arquivo)

    # 3. FUNÇÕES DE CLASSIFICAÇÃO E EXTRAÇÃO DE PESO (B = KG, P = GRAMAS)
    def classificar_azeitona(nome_produto: str) -> str:
        texto = str(nome_produto).lower()
        if "azeitona verde inteira" in texto:
            return "whole olive"
        elif "azeitona verde sem caroço" in texto or "azeitona verde sem caroco" in texto:
            return "pitted olive"
        elif "azeitona verde fatiada" in texto:
            return "sliced olive"
        elif "azeitona preta" in texto:
            return "black olives"
        else:
            return "other olive"

    def extrair_peso_kg(nome_produto: str) -> float:
        match = re.search(r"\b([BP])(\d+(?:[.,]\d+)?)\b", str(nome_produto), re.IGNORECASE)
        if not match:
            return 1.0
        tipo = match.group(1).upper()
        valor = float(match.group(2).replace(",", "."))
        if tipo == "B":
            return valor
        elif tipo == "P":
            return valor / 1000.0
        return 1.0

    # 4. ETAPA 1: COMPRAS (Coluna B = KG | Coluna C = Valor R$)
    arq_compras = encontrar_arquivo_erp(["controle", "compra"], "Compras")
    df_compras = ler_tabela_erp(arq_compras)
    df_compras.columns = [c.strip() for c in df_compras.columns]

    condicao_excluir = (
        (df_compras["Evento financeiro"].astype(str).str.strip().str.lower() == "devolução") &
        (pd.to_numeric(df_compras["Quantidade"], errors="coerce") < 500)
    )
    df_compras = df_compras[~condicao_excluir].copy()
    df_compras["Grupo"] = df_compras["Nome do produto"].apply(classificar_azeitona)
    res_compras = df_compras.groupby("Grupo")[["Quantidade", "Valor total"]].sum()

    # 5. ETAPA 2: VENDAS (Coluna D = KG | Coluna E = Valor R$)
    arq_vendas = encontrar_arquivo_erp(["venda"], "Vendas")
    df_vendas = ler_tabela_erp(arq_vendas)
    df_vendas.columns = [c.strip() for c in df_vendas.columns]

    df_vendas["Grupo"] = df_vendas["Produto"].apply(classificar_azeitona)
    df_vendas["Peso_Unit_Kg"] = df_vendas["Produto"].apply(extrair_peso_kg)
    df_vendas["Qtd_Kg"] = pd.to_numeric(df_vendas["Quantidade"], errors="coerce") * df_vendas["Peso_Unit_Kg"]
    res_vendas = df_vendas.groupby("Grupo")[["Qtd_Kg", "Valor total"]].sum()

    # 6. ETAPA 3: ESTOQUE (Coluna H = KG | Coluna I = Valor R$ / CMV Médio)
    arq_estoque = encontrar_arquivo_erp(["estoque"], "Estoque")
    df_estoque = ler_tabela_erp(arq_estoque)
    df_estoque.columns = [c.strip() for c in df_estoque.columns]

    df_estoque["Grupo"] = df_estoque["produto"].apply(classificar_azeitona)

    def calcular_estoque_kg(row) -> float:
        unid = str(row["unidade de medida"]).strip().lower()
        qtd = float(row["estoque"])
        if unid == "kg":
            return qtd
        return qtd * extrair_peso_kg(row["produto"])

    df_estoque["Estoque_Kg"] = df_estoque.apply(calcular_estoque_kg, axis=1)
    res_estoque = df_estoque.groupby("Grupo")[["Estoque_Kg", "cmv medio"]].sum()

    # 7. COPIAR MODELO E PREENCHER AS CÉLULAS (B, C, D, E, H, I)
    shutil.copy2(ultima_planilha, nova_planilha)
    wb = openpyxl.load_workbook(nova_planilha)
    ws = wb["Planilha1"]

    # Atualiza cabeçalhos das semanas nas células mescladas B1 e J1
    ws["B1"] = f"week {periodo_atual_str}"
    ws["J1"] = f"next week {periodo_prox_str}"

    mapa_linhas = {
        "whole olive": 3,
        "pitted olive": 4,
        "sliced olive": 5,
        "black olives": 6,
        "other olive": 7,
    }

    for grupo, linha in mapa_linhas.items():
        c_kg = float(res_compras.loc[grupo, "Quantidade"]) if grupo in res_compras.index else 0.0
        c_rs = float(res_compras.loc[grupo, "Valor total"]) if grupo in res_compras.index else 0.0
        v_kg = float(res_vendas.loc[grupo, "Qtd_Kg"]) if grupo in res_vendas.index else 0.0
        v_rs = float(res_vendas.loc[grupo, "Valor total"]) if grupo in res_vendas.index else 0.0
        e_kg = float(res_estoque.loc[grupo, "Estoque_Kg"]) if grupo in res_estoque.index else 0.0
        e_rs = float(res_estoque.loc[grupo, "cmv medio"]) if grupo in res_estoque.index else 0.0

        ws[f"B{linha}"] = round(c_kg, 2)
        ws[f"C{linha}"] = round(c_rs, 2)
        ws[f"D{linha}"] = round(v_kg, 2)
        ws[f"E{linha}"] = round(v_rs, 2)
        # Coluna F (-) é separadora e Coluna G (consult) mantém sua fórmula =B+D-H
        ws[f"H{linha}"] = round(e_kg, 2)
        ws[f"I{linha}"] = round(e_rs, 2)

        for col in ("B", "C", "D", "E", "H", "I"):
            ws[f"{col}{linha}"].number_format = "#,##0.00"

    # Linha 8: Totais das colunas preenchidas
    for col in ("B", "C", "D", "E", "H", "I"):
        ws[f"{col}8"] = f"=SUM({col}3:{col}7)"
        ws[f"{col}8"].number_format = "#,##0.00"

    wb.save(nova_planilha)

    print("=" * 60)
    print("AUTOMAÇÃO CONCLUÍDA COM SUCESSO!")
    print(f"Arquivo criado: {nome_novo_arquivo}")
    print("=" * 60)

except Exception as erro:
    print("=" * 60)
    print("OCORREU UM ERRO AO RODAR A AUTOMAÇÃO:")
    print(erro)
    print("-" * 60)
    traceback.print_exc()
    print("=" * 60)

input("\nPressione ENTER para fechar esta janela...")