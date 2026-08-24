import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import os
import traceback

try:
    from PIL import Image, ImageTk
    PIL_DISPONIVEL = True
except ImportError:
    PIL_DISPONIVEL = False

import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
import pandas as pd


# ─────────────────────────────────────────────
# CONSTANTES DE LAYOUT
# ─────────────────────────────────────────────
ANOS = list(range(2021, 2027))

# ─────────────────────────────────────────────
# Mapeamento de colunas na planilha de saída
# Calculado dinamicamente a partir de ANOS, para que adicionar/remover
# anos no futuro não desalinhe cabeçalhos, mesclagens e dados.
# ─────────────────────────────────────────────
_N_ANOS = len(ANOS)                 # ex.: 6 anos (2021..2026)
_LARG_BLOCO_ANO = 2 + _N_ANOS       # MÊS + ACUMULADO + 1 coluna por ano

_COL_OBRA          = 1
_COL_PROD_INICIO   = _COL_OBRA + 1                      # 2
_COL_CUSTO_INICIO  = _COL_PROD_INICIO + _LARG_BLOCO_ANO  # 2 + (2+n)
_COL_RESULT_INICIO = _COL_CUSTO_INICIO + _LARG_BLOCO_ANO # + (2+n)
_COL_INFO_INICIO   = _COL_RESULT_INICIO + 4              # + 4 (mês/%, acum/%)
_COL_ND_INICIO     = _COL_INFO_INICIO + 2                # + 2 (prateleira, estoque)
_COL_LCM_INICIO    = _COL_ND_INICIO + 3                  # + 3 (mês, 2025, total)

COL = {
    "obra":          _COL_OBRA,                    # A  – CCL / Nome da obra
    "prod_mes":      _COL_PROD_INICIO,             # Produção Mês
    "prod_acum":     _COL_PROD_INICIO + 1,         # Produção Acumulado
}
for _i, _ano in enumerate(ANOS):
    COL[f"prod_{_ano}"] = _COL_PROD_INICIO + 2 + _i

COL["custo_mes"]  = _COL_CUSTO_INICIO
COL["custo_acum"] = _COL_CUSTO_INICIO + 1
for _i, _ano in enumerate(ANOS):
    COL[f"custo_{_ano}"] = _COL_CUSTO_INICIO + 2 + _i

COL["res_mes"]      = _COL_RESULT_INICIO
COL["res_mes_pct"]  = _COL_RESULT_INICIO + 1
COL["res_acum"]     = _COL_RESULT_INICIO + 2
COL["res_acum_pct"] = _COL_RESULT_INICIO + 3

COL["prateleira"] = _COL_INFO_INICIO
COL["estoque"]    = _COL_INFO_INICIO + 1

COL["nd_mes"]   = _COL_ND_INICIO
COL["nd_2025"]  = _COL_ND_INICIO + 1
COL["nd_total"] = _COL_ND_INICIO + 2

# Colunas extras do modo 50%
COL["lcm_mes"]   = _COL_LCM_INICIO
COL["lcm_total"] = _COL_LCM_INICIO + 1

MAX_COL_PADRAO = _COL_LCM_INICIO - 1      # última coluna sem o modo 50%
MAX_COL_METADE = _COL_LCM_INICIO + 1      # última coluna com o modo 50%

PROD_ANO_COL = {ano: COL["prod_2021"] + (ano - 2021) for ano in ANOS}
CUSTO_ANO_COL = {ano: COL["custo_2021"] + (ano - 2021) for ano in ANOS}

COR_CABECALHO    = "1F4E79"   # azul escuro
COR_SUBCABECALHO = "2E75B6"   # azul médio
COR_ZEBRA        = "DEEAF1"   # azul claro (linhas pares)
FONTE_BRANCA     = Font(name="Calibri", bold=True, color="FFFFFF", size=10)
FONTE_CABECALHO2 = Font(name="Calibri", bold=True, color="FFFFFF", size=9)
FONTE_DADOS      = Font(name="Calibri", size=9)
FONTE_OBRA       = Font(name="Calibri", bold=True, size=9)
ALINHA_CENTRO    = Alignment(horizontal="center", vertical="center", wrap_text=True)
ALINHA_DIREITA   = Alignment(horizontal="right",  vertical="center")
ALINHA_ESQUERDA  = Alignment(horizontal="left",   vertical="center")
BORDA_FINA = Border(
    left=Side(style="thin"), right=Side(style="thin"),
    top=Side(style="thin"),  bottom=Side(style="thin"),
)
FORMATO_MOEDA = 'R$ #,##0.00'
FORMATO_PCT   = '0.00%'


# ─────────────────────────────────────────────
# HELPERS DE BUSCA EM PLANILHA
# ─────────────────────────────────────────────

def encontrar_coluna(ws, *nomes, min_row=1, max_row=20):
    """
    Retorna o índice (1-based) da primeira coluna cujo valor
    corresponda a qualquer um dos nomes fornecidos (case-insensitive).
    Varre as primeiras max_row linhas.
    """
    nomes_lower = [n.lower().strip() for n in nomes]
    for row in ws.iter_rows(min_row=min_row, max_row=max_row, values_only=True):
        for idx, cell in enumerate(row, start=1):
            if cell is not None and str(cell).lower().strip() in nomes_lower:
                return idx
    return None


def ultimo_valor_coluna(ws, col_idx, min_row=15):
    """Retorna o último valor numérico não-nulo de uma coluna."""
    ultimo = None
    for row in ws.iter_rows(min_row=min_row, values_only=True):
        if col_idx - 1 < len(row):
            val = row[col_idx - 1]
            if val is not None and isinstance(val, (int, float)):
                ultimo = val
    return ultimo


def valores_coluna(ws, col_idx, min_row=15, apenas_positivos=False):
    """Retorna lista de (mes, valor) para uma coluna."""
    resultado = []
    for row in ws.iter_rows(min_row=min_row, values_only=True):
        if col_idx - 1 >= len(row):
            continue
        val = row[col_idx - 1]
        if val is not None and isinstance(val, (int, float)):
            if apenas_positivos and val <= 0:
                continue
            resultado.append(val)
    return resultado


# ─────────────────────────────────────────────
# EXTRAÇÃO DE DADOS DA OBRA
# ─────────────────────────────────────────────

def extrair_info_obra(ws_dados):
    """Retorna 'numero - nome' da obra."""
    numero = ws_dados["H13"].value or "Desconhecido"
    nome   = ws_dados["H14"].value or "Desconhecido"
    return f"{numero} - {nome}"


def extrair_producao(planilha_origem, fator=1.0):
    """
    Lê aba 'Produção x Medição x Prateleira' (header na linha 15, índice 14).
    Retorna dict {mes_str: valor} já com fator aplicado.
    Lança ValueError se colunas não encontradas ou sem dados.
    """
    df = pd.read_excel(
        planilha_origem,
        sheet_name="Produção x Medição x Prateleira",
        header=14,
    )

    # Tenta variações de nome de coluna
    col_mes  = next((c for c in df.columns if str(c).strip().lower() in ("mês", "mes")), None)
    col_pir  = next((c for c in df.columns if str(c).strip().upper() in ("PI+R", "PI + R", "PIR")), None)

    if col_mes is None:
        raise ValueError("Coluna 'Mês' não encontrada na aba de Produção.")
    if col_pir is None:
        raise ValueError("Coluna 'PI+R' não encontrada na aba de Produção.")

    meses = {}

    for _, row in df.iterrows():
        mes = row[col_mes]
        val = row[col_pir]
        if str(mes).strip() == "Total":
            continue
        if pd.notna(mes) and pd.notna(val) and isinstance(val, (int, float)):
            mes_str = str(mes).strip()
            meses[mes_str] = float(val) * fator

    if not meses:
        raise ValueError("Nenhum dado de produção encontrado.")

    return meses


def extrair_custo(ws_resultado, fator=1.0):
    """
    Lê aba 'Resultado Econômico' via openpyxl (já aberto com data_only=True).
    Retorna dict {mes_str: valor} e lista completa de valores (para acumulado).
    Lança ValueError se colunas não encontradas.
    """
    col_mes   = encontrar_coluna(ws_resultado, "Mês", "mes")
    col_desp  = encontrar_coluna(ws_resultado, "Despesas Total", "despesas total", "total despesas")

    if col_mes is None:
        raise ValueError("Coluna 'Mês' não encontrada na aba Resultado Econômico.")
    if col_desp is None:
        raise ValueError("Coluna 'Despesas Total' não encontrada na aba Resultado Econômico.")

    meses = {}
    todos_valores = []

    for row in ws_resultado.iter_rows(min_row=15, values_only=True):
        mes = row[col_mes - 1]  if col_mes  - 1 < len(row) else None
        val = row[col_desp - 1] if col_desp - 1 < len(row) else None

        if val is not None and isinstance(val, (int, float)):
            todos_valores.append(float(val))
            if mes is not None and val > 0:
                meses[str(mes).strip()] = float(val) * fator

    return meses, todos_valores


def extrair_nota_debito(ws_resultado):
    """
    Extrai dados de Nota de Débito (coluna CCL) da aba Resultado Econômico.
    Retorna (valor_mes, total_2025, total_geral).
    """
    col_mes = encontrar_coluna(ws_resultado, "Mês", "mes")
    col_ccl = encontrar_coluna(ws_resultado, "CCL", "ccl")

    if col_mes is None or col_ccl is None:
        return None, None, None

    valor_mes   = None
    total_2025  = 0.0
    total_geral = None

    for row in ws_resultado.iter_rows(min_row=15, values_only=True):
        mes = row[col_mes - 1] if col_mes - 1 < len(row) else None
        val = row[col_ccl - 1] if col_ccl - 1 < len(row) else None

        if val is None or not isinstance(val, (int, float)):
            continue

        val = float(val)

        if mes is not None:
            valor_mes = val
            if str(2025) in str(mes):
                total_2025 += val

        total_geral = val  # último valor numérico

    return valor_mes, total_2025, total_geral


def extrair_lcm(ws_resultado):
    """
    Extrai LCM (coluna 16, hardcoded como no original).
    Retorna (valor_mes, total).
    """
    col_mes = encontrar_coluna(ws_resultado, "Mês", "mes")
    col_lcm = 16  # hardcoded conforme lógica original

    valor_mes = None
    total     = 0.0

    for row in ws_resultado.iter_rows(min_row=15, values_only=True):
        mes = row[col_mes - 1] if col_mes and col_mes - 1 < len(row) else None
        val = row[col_lcm - 1] if col_lcm - 1 < len(row) else None

        if mes is not None and val is not None:
            try:
                val = float(val)
                valor_mes = val
                total += val
            except (ValueError, TypeError):
                pass

    return valor_mes, total


def extrair_prateleira_estoque(ws_resultado, fator=1.0):
    """Retorna (prateleira, estoque) – último valor numérico de cada coluna."""
    col_prat  = encontrar_coluna(ws_resultado, "Prateleira", "prateleira")
    col_estq  = encontrar_coluna(ws_resultado, "Estoque", "estoque")

    prat  = ultimo_valor_coluna(ws_resultado, col_prat)  if col_prat else None
    estq  = ultimo_valor_coluna(ws_resultado, col_estq)  if col_estq else None

    return (
        prat * fator if prat is not None else None,
        estq * fator if estq is not None else None,
    )




# ─────────────────────────────────────────────
# CÁLCULOS
# ─────────────────────────────────────────────

def ultimo_mes_dict(meses_dict):
    """Retorna a chave do mês mais recente num dict {mes_str: valor}."""
    if not meses_dict:
        return None
    try:
        return max(meses_dict.keys(), key=lambda m: pd.to_datetime(m, dayfirst=False, errors="coerce"))
    except Exception:
        return max(meses_dict.keys())


def totais_por_ano(meses_dict):
    """Retorna dict {ano: soma} para anos em ANOS."""
    totais = {ano: 0.0 for ano in ANOS}
    for mes_str, val in meses_dict.items():
        for ano in ANOS:
            if str(ano) in mes_str:
                totais[ano] += val
                break
    return totais


def acumulado_por_ano(totais_dict):
    """
    Recebe um dict {ano: valor_do_ano} (ex.: saída de totais_por_ano)
    e retorna um dict {ano: valor_acumulado}, onde o valor de cada ano
    é a soma de todos os anos anteriores + o próprio ano (acumulado real).
    """
    acumulado = {}
    corrente = 0.0
    for ano in ANOS:
        corrente += totais_dict.get(ano, 0.0)
        acumulado[ano] = corrente
    return acumulado


def acumulado_custo_sem_ultimo(todos_valores, fator=1.0):
    """
    Acumulado de custo excluindo o último valor da lista
    (comportamento do código original).
    """
    if not todos_valores:
        return 0.0
    return sum(todos_valores[:-1]) * fator


# ─────────────────────────────────────────────
# MONTAGEM DO CABEÇALHO DA PLANILHA DE SAÍDA
# ─────────────────────────────────────────────

def criar_cabecalho(ws, metade=False):
    """Cria o cabeçalho no mesmo layout da planilha modelo corrigida."""
    # Evita que um cabeçalho antigo ou desalinhado permaneça ao recriar a aba.
    if ws.max_row:
        ws.delete_rows(1, ws.max_row)
    for intervalo in list(ws.merged_cells.ranges):
        ws.unmerge_cells(str(intervalo))

    # Layout padrão corrigido: A:X (24 colunas).
    # No modo 50%, as duas colunas LCM ficam em Y:Z.
    anos_labels = [f"até {ANOS[0]}"] + [str(a) for a in ANOS[1:]]
    l2 = (
        ["CCL"]
        + ["MÊS", "ACUMULADO"] + anos_labels
        + ["MÊS", "ACUMULADO"] + anos_labels
        + ["RESULTADO MÊS", "", "RESULTADO ACUMULADO", ""]
        + ["PRATELEIRA", "ESTOQUE"]
        + ["MÊS", "2025", "TOTAL"]
    )
    if metade:
        l2 += ["MÊS", "TOTAL"]

    max_col = MAX_COL_METADE if metade else MAX_COL_PADRAO
    if len(l2) != max_col:
        raise ValueError(
            f"Cabeçalho desalinhado: {len(l2)} colunas geradas, esperado {max_col}."
        )

    ws.append(["OBRAS"] + [""] * (max_col - 1))
    ws.append(l2)

    # Mesclagens calculadas diretamente pelas posições reais das colunas.
    grupos = [
        (COL["prod_mes"], COL[f"prod_{ANOS[-1]}"], "PRODUÇÃO"),
        (COL["custo_mes"], COL[f"custo_{ANOS[-1]}"], "CUSTO"),
        (COL["res_mes"], COL["res_acum_pct"], "RESULTADO OBRA"),
        (COL["prateleira"], COL["estoque"], "INFORMAÇÕES COMPLEMENTARES"),
        (COL["nd_mes"], COL["nd_total"], "NOTA DE DÉBITO"),
    ]
    if metade:
        grupos.append((COL["lcm_mes"], COL["lcm_total"], "LCM"))

    for col_ini, col_fim, titulo in grupos:
        ws.merge_cells(
            start_row=1, start_column=col_ini,
            end_row=1, end_column=col_fim
        )
        ws.cell(row=1, column=col_ini, value=titulo)

    # A coluna OBRAS ocupa as duas linhas, evitando o espaço visual incorreto.
    ws.merge_cells(start_row=1, start_column=COL["obra"], end_row=2, end_column=COL["obra"])

    ws.merge_cells(
        start_row=2, start_column=COL["res_mes"],
        end_row=2, end_column=COL["res_mes_pct"]
    )
    ws.merge_cells(
        start_row=2, start_column=COL["res_acum"],
        end_row=2, end_column=COL["res_acum_pct"]
    )

    fill1 = PatternFill("solid", fgColor=COR_CABECALHO)
    fill2 = PatternFill("solid", fgColor=COR_SUBCABECALHO)

    for col in range(1, max_col + 1):
        cell1 = ws.cell(row=1, column=col)
        cell1.font = FONTE_BRANCA
        cell1.fill = fill1
        cell1.alignment = ALINHA_CENTRO
        cell1.border = BORDA_FINA

        cell2 = ws.cell(row=2, column=col)
        cell2.font = FONTE_CABECALHO2
        cell2.fill = fill2
        cell2.alignment = ALINHA_CENTRO
        cell2.border = BORDA_FINA

    # Mantém as mesmas proporções da planilha corrigida manualmente.
    ws.column_dimensions["A"].width = 40
    ws.column_dimensions["B"].width = 16
    for col in range(3, max_col + 1):
        ws.column_dimensions[get_column_letter(col)].width = 13

    ws.row_dimensions[1].height = 22
    ws.row_dimensions[2].height = 30
    ws.freeze_panes = "A3"

def formatar_linha_dados(ws, linha, metade=False):
    """Aplica formatação zebra + bordas + moeda numa linha de dados."""
    max_col = MAX_COL_METADE if metade else MAX_COL_PADRAO
    fill_zebra = PatternFill("solid", fgColor=COR_ZEBRA) if linha % 2 == 0 else None

    for col in range(1, max_col + 1):
        cell = ws.cell(row=linha, column=col)
        cell.border = BORDA_FINA

        if fill_zebra:
            cell.fill = fill_zebra

        if col == COL["obra"]:
            cell.font      = FONTE_OBRA
            cell.alignment = ALINHA_ESQUERDA
        elif col in (COL["res_mes_pct"], COL["res_acum_pct"]):
            # percentuais já são string formatada, apenas alinhar
            cell.font      = FONTE_DADOS
            cell.alignment = ALINHA_DIREITA
        elif cell.value is not None and isinstance(cell.value, (int, float)):
            cell.number_format = FORMATO_MOEDA
            cell.font          = FONTE_DADOS
            cell.alignment     = ALINHA_DIREITA
        else:
            cell.font      = FONTE_DADOS
            cell.alignment = ALINHA_DIREITA

    ws.row_dimensions[linha].height = 15


# ─────────────────────────────────────────────
# ABA "ACUMULADO" (produção e custo acumulados, ano a ano)
# ─────────────────────────────────────────────

def criar_cabecalho_acumulado(ws):
    """
    Cria o cabeçalho da aba 'Acumulado'.
    Colunas: CCL | Acumulado Produção <ano> (um por ano) | Acumulado Custo <ano> (um por ano)
    """
    cabecalho = ["CCL"]
    cabecalho += [f"Acumulado Produção {ano}" for ano in ANOS]
    cabecalho += [f"Acumulado Custo {ano}"    for ano in ANOS]
    ws.append(cabecalho)

    max_col = len(cabecalho)
    fill = PatternFill("solid", fgColor=COR_CABECALHO)
    for col in range(1, max_col + 1):
        cell = ws.cell(row=1, column=col)
        cell.font      = FONTE_BRANCA
        cell.fill      = fill
        cell.alignment = ALINHA_CENTRO
        cell.border    = BORDA_FINA

    ws.column_dimensions["A"].width = 40
    for col in range(2, max_col + 1):
        ws.column_dimensions[get_column_letter(col)].width = 20

    ws.row_dimensions[1].height = 24
    ws.freeze_panes = "A2"


def escrever_linha_acumulado(ws, linha, dados):
    """
    Escreve, na aba 'Acumulado', o acumulado real (soma progressiva ano a ano)
    de produção e de custo de uma obra.
    """
    acum_prod  = acumulado_por_ano(dados["prod_por_ano"])
    acum_custo = acumulado_por_ano(dados["custo_por_ano"])

    ws.cell(row=linha, column=1, value=dados["nome"])

    col = 2
    for ano in ANOS:
        ws.cell(row=linha, column=col, value=acum_prod[ano])
        col += 1
    for ano in ANOS:
        ws.cell(row=linha, column=col, value=acum_custo[ano])
        col += 1

    max_col = 1 + 2 * len(ANOS)
    fill_zebra = PatternFill("solid", fgColor=COR_ZEBRA) if linha % 2 == 0 else None

    for c in range(1, max_col + 1):
        cell = ws.cell(row=linha, column=c)
        cell.border = BORDA_FINA
        if fill_zebra:
            cell.fill = fill_zebra

        if c == 1:
            cell.font      = FONTE_OBRA
            cell.alignment = ALINHA_ESQUERDA
        else:
            cell.font      = FONTE_DADOS
            cell.alignment = ALINHA_DIREITA
            if isinstance(cell.value, (int, float)):
                cell.number_format = FORMATO_MOEDA

    ws.row_dimensions[linha].height = 15


# ─────────────────────────────────────────────
# PROCESSAMENTO DE UMA OBRA
# ─────────────────────────────────────────────

def processar_obra(planilha_origem, fator=1.0, log=None):
    """
    Processa um arquivo de obra e retorna um dict com todos os valores
    prontos para escrever na planilha de resumo.
    Lança exceção em caso de erro crítico.
    """
    def _log(msg):
        if log:
            log(msg)

    wb = openpyxl.load_workbook(planilha_origem, data_only=True)

    abas_necessarias = [
        "Dados da Obra",
        "Produção x Medição x Prateleira",
        "Resultado Econômico",
    ]
    for aba in abas_necessarias:
        if aba not in wb.sheetnames:
            raise ValueError(f"Aba '{aba}' não encontrada no arquivo.")

    ws_dados      = wb["Dados da Obra"]
    ws_resultado  = wb["Resultado Econômico"]

    nome_obra = extrair_info_obra(ws_dados)
    _log(f"  Obra: {nome_obra}")

    # --- Produção ---
    meses_prod = extrair_producao(planilha_origem, fator=fator)
    ult_mes_prod   = ultimo_mes_dict(meses_prod)
    val_prod_mes   = meses_prod[ult_mes_prod] if ult_mes_prod else 0.0
    val_prod_acum  = sum(meses_prod.values())
    prod_por_ano   = totais_por_ano(meses_prod)
    _log(f"  Produção mês: {val_prod_mes:,.2f}  |  Acumulado: {val_prod_acum:,.2f}")

    # --- Custo ---
    meses_custo, todos_vals_custo = extrair_custo(ws_resultado, fator=fator)
    ult_mes_custo   = ultimo_mes_dict(meses_custo)
    val_custo_mes   = meses_custo[ult_mes_custo] if ult_mes_custo else 0.0
    val_custo_acum  = acumulado_custo_sem_ultimo(todos_vals_custo, fator=fator)
    custo_por_ano   = totais_por_ano(meses_custo)
    _log(f"  Custo   mês: {val_custo_mes:,.2f}  |  Acumulado: {val_custo_acum:,.2f}")

    # --- Resultado ---
    res_mes  = val_prod_mes - val_custo_mes
    res_acum = val_prod_acum - val_custo_acum
    res_mes_pct  = (res_mes  / val_custo_mes)  if val_custo_mes  != 0 else 0.0
    res_acum_pct = (res_acum / val_custo_acum) if val_custo_acum != 0 else 0.0
    _log(f"  Resultado acumulado: {res_acum:,.2f}")

    # --- Prateleira / Estoque ---
    prateleira, estoque = extrair_prateleira_estoque(ws_resultado, fator=fator)

    # --- Nota de Débito ---
    nd_mes, nd_2025, nd_total = extrair_nota_debito(ws_resultado)

    # --- LCM (só usado no modo 50%) ---
    lcm_mes, lcm_total = extrair_lcm(ws_resultado)

    return {
        "nome":         nome_obra,
        "prod_mes":     val_prod_mes,
        "prod_acum":    val_prod_acum,
        "prod_por_ano": prod_por_ano,
        "custo_mes":    val_custo_mes,
        "custo_acum":   val_custo_acum,
        "custo_por_ano":custo_por_ano,
        "res_mes":      res_mes,
        "res_mes_pct":  res_mes_pct,
        "res_acum":     res_acum,
        "res_acum_pct": res_acum_pct,
        "prateleira":   prateleira,
        "estoque":      estoque,
        "nd_mes":       nd_mes,
        "nd_2025":      nd_2025,
        "nd_total":     nd_total,
        "lcm_mes":      lcm_mes,
        "lcm_total":    lcm_total,
    }


# ─────────────────────────────────────────────
# ESCRITA NA PLANILHA DE RESUMO
# ─────────────────────────────────────────────

def escrever_linha(ws, linha, dados, metade=False):
    """Escreve uma linha de dados na planilha de resumo."""
    def w(col_key, valor):
        if valor is None:
            return
        ws.cell(row=linha, column=COL[col_key], value=valor)

    w("obra",        dados["nome"])
    w("prod_mes",    dados["prod_mes"])
    w("prod_acum",   dados["prod_acum"])
    w("custo_mes",   dados["custo_mes"])
    w("custo_acum",  dados["custo_acum"])
    w("res_mes",     dados["res_mes"])
    w("res_acum",    dados["res_acum"])
    w("prateleira",  dados["prateleira"])
    w("estoque",     dados["estoque"])
    w("nd_mes",      dados["nd_mes"])
    w("nd_2025",     dados["nd_2025"])
    w("nd_total",    dados["nd_total"])

    # Percentuais só são exibidos quando houver valor.
    if dados["res_mes_pct"] is not None:
        ws.cell(row=linha, column=COL["res_mes_pct"],
                value=f"{dados['res_mes_pct']:.2%}")
    if dados["res_acum_pct"] is not None:
        ws.cell(row=linha, column=COL["res_acum_pct"],
                value=f"{dados['res_acum_pct']:.2%}")

    # Totais por ano – produção
    for ano in ANOS:
        col = PROD_ANO_COL[ano]
        val = dados["prod_por_ano"].get(ano, 0.0)
        if val:
            ws.cell(row=linha, column=col, value=val)

    # Totais por ano – custo
    for ano in ANOS:
        col = CUSTO_ANO_COL[ano]
        val = dados["custo_por_ano"].get(ano, 0.0)
        if val:
            ws.cell(row=linha, column=col, value=val)

    # LCM (apenas modo 50%)
    if metade:
        if dados["lcm_mes"] is not None:
            ws.cell(row=linha, column=COL["lcm_mes"],   value=dados["lcm_mes"])
        if dados["lcm_total"] is not None:
            ws.cell(row=linha, column=COL["lcm_total"], value=dados["lcm_total"])

    formatar_linha_dados(ws, linha, metade=metade)


# ─────────────────────────────────────────────
# FLUXO PRINCIPAL DE IMPORTAÇÃO
# ─────────────────────────────────────────────

def importar(planilha_resumo, metade=False):
    """
    Fluxo completo de importação.
    planilha_resumo: "novo" | caminho de arquivo existente
    metade: True = modo 50%
    """
    planilhas_origem = filedialog.askopenfilenames(
        title="Selecione as planilhas de origem",
        filetypes=[("Excel", "*.xlsx")],
    )
    if not planilhas_origem:
        messagebox.showwarning("Aviso", "Nenhuma planilha selecionada.")
        return

    # Prepara workbook de resumo
    if planilha_resumo == "novo":
        wb_resumo = openpyxl.Workbook()
        ws_resumo = wb_resumo.active
        ws_resumo.title = "Resumo Obras"
        criar_cabecalho(ws_resumo, metade=metade)
        proxima_linha = 3

        ws_acumulado = wb_resumo.create_sheet("Acumulado")
        criar_cabecalho_acumulado(ws_acumulado)
        proxima_linha_acumulado = 2

    else:
        try:
            wb_resumo = openpyxl.load_workbook(planilha_resumo)
        except Exception as e:
            messagebox.showerror("Erro", f"Não foi possível abrir a planilha:\n{e}")
            return
        ws_resumo    = wb_resumo.active
        proxima_linha = ws_resumo.max_row + 1

        if "Acumulado" in wb_resumo.sheetnames:
            ws_acumulado = wb_resumo["Acumulado"]
            proxima_linha_acumulado = ws_acumulado.max_row + 1
        else:
            ws_acumulado = wb_resumo.create_sheet("Acumulado")
            criar_cabecalho_acumulado(ws_acumulado)
            proxima_linha_acumulado = 2

    total = len(planilhas_origem)
    progress["value"] = 0
    text_log.delete(1.0, tk.END)
    fator = 0.5 if metade else 1.0
    modo_str = "50%" if metade else "100%"
    log(f"Modo: {modo_str} | {total} planilha(s) selecionada(s)\n")

    erros = []
    processadas = 0

    for i, path in enumerate(planilhas_origem):
        nome_arquivo = os.path.basename(path)
        log(f"⏳ [{i+1}/{total}] {nome_arquivo}")
        try:
            dados = processar_obra(path, fator=fator, log=log)
            escrever_linha(ws_resumo, proxima_linha, dados, metade=metade)
            proxima_linha += 1

            escrever_linha_acumulado(ws_acumulado, proxima_linha_acumulado, dados)
            proxima_linha_acumulado += 1

            processadas += 1
            log(f"✓  Concluído: {dados['nome']}\n")
        except Exception as e:
            erro_msg = f"✗  ERRO em {nome_arquivo}:\n   {e}\n"
            log(erro_msg)
            erros.append((nome_arquivo, str(e)))

        progress["value"] = (i + 1) / total * 100
        root.update_idletasks()

    if processadas == 0:
        messagebox.showerror("Erro", "Nenhuma planilha foi processada com sucesso.")
        return

    # Salvar
    if planilha_resumo == "novo":
        nome_saida = "Resumo_Obras_50%.xlsx" if metade else "Resumo_Obras.xlsx"
        caminho_salvar = filedialog.asksaveasfilename(
            initialfile=nome_saida,
            defaultextension=".xlsx",
            filetypes=[("Excel", "*.xlsx")],
            title="Salvar resumo como",
        )
        if not caminho_salvar:
            log("⚠ Salvamento cancelado pelo usuário.\n")
            return
    else:
        caminho_salvar = planilha_resumo

    try:
        wb_resumo.save(caminho_salvar)
        resumo_erros = f"\n\n⚠ {len(erros)} arquivo(s) com erro." if erros else ""
        messagebox.showinfo(
            "Concluído",
            f"✓ {processadas} obra(s) importada(s).\n"
            f"Arquivo salvo em:\n{caminho_salvar}{resumo_erros}",
        )
        log(f"\n✅ Arquivo salvo: {caminho_salvar}\n")
    except Exception as e:
        messagebox.showerror("Erro ao salvar", str(e))
        log(f"✗ Erro ao salvar: {e}\n")


# ─────────────────────────────────────────────
# CALLBACKS DOS BOTÕES
# ─────────────────────────────────────────────

def criar_nova_planilha():
    importar("novo", metade=False)

def criar_nova_planilha_50():
    importar("novo", metade=True)

def selecionar_planilha_existente():
    path = filedialog.askopenfilename(
        title="Selecione a planilha de resumo existente",
        filetypes=[("Excel", "*.xlsx")],
    )
    if path:
        importar(path, metade=False)

def resetar():
    text_log.delete(1.0, tk.END)
    progress["value"] = 0


# ─────────────────────────────────────────────
# LOG
# ─────────────────────────────────────────────

def log(msg):
    text_log.insert(tk.END, msg + "\n")
    text_log.see(tk.END)
    root.update_idletasks()


# ─────────────────────────────────────────────
# AJUDA
# ─────────────────────────────────────────────

def mostrar_ajuda():
    messagebox.showinfo("Ajuda", (
        "Criar Nova Planilha (100%):\n"
        "Cria uma nova planilha de resumo com valores integrais.\n"
        "Não importa LCM.\n\n"
        "Criar Nova Planilha (50%):\n"
        "Cria nova planilha com 50% dos valores de produção e custo.\n"
        "Inclui colunas de LCM.\n\n"
        "Adicionar a Planilha Existente:\n"
        "Acrescenta obras a uma planilha já gerada pelo sistema.\n"
        "A planilha precisa seguir o padrão do sistema.\n\n"
        "Aba 'Acumulado':\n"
        "Toda planilha gerada também recebe automaticamente uma aba\n"
        "chamada 'Acumulado', com colunas 'Acumulado Produção <ano>'\n"
        "e 'Acumulado Custo <ano>' para cada ano (2021 a 2025), trazendo\n"
        "o total acumulado (soma progressiva) de produção e de custo\n"
        "de cada obra até aquele ano.\n\n"
        "Atenção:\n"
        "Ao criar uma nova planilha, você escolhe onde salvar.\n"
        "Confira se há dados importantes na planilha anterior antes de sobrescrever."
    ))


# ─────────────────────────────────────────────
# INTERFACE
# ─────────────────────────────────────────────

def main():
    global root, progress, text_log

    root = tk.Tk()
    root.title("Importação Resultado – Controle de Obras CCL")
    root.geometry("960x640")
    root.configure(bg="#F0F4F8")
    root.resizable(True, True)

    # ── Logo ──────────────────────────────────
    if PIL_DISPONIVEL:
        try:
            img = Image.open("logo.png").resize((220, 80), Image.LANCZOS)
            foto = ImageTk.PhotoImage(img)
            tk.Label(root, image=foto, bg="#F0F4F8").pack(pady=(12, 0))
            root._logo = foto  # evita garbage collection
        except FileNotFoundError:
            pass

    # ── Título ────────────────────────────────
    tk.Label(
        root,
        text="Importação Resultado – Controle de Obras CCL",
        font=("Segoe UI", 15, "bold"),
        bg="#F0F4F8", fg="#1F4E79",
    ).pack(pady=(8, 4))

    tk.Label(
        root,
        text="Selecione uma operação para iniciar",
        font=("Segoe UI", 9),
        bg="#F0F4F8", fg="#555",
    ).pack(pady=(0, 10))

    # ── Botões ────────────────────────────────
    frame_btn = tk.Frame(root, bg="#F0F4F8")
    frame_btn.pack(pady=4)

    estilo_btn = dict(font=("Segoe UI", 11, "bold"), fg="white",
                      relief="flat", padx=18, pady=10, cursor="hand2",
                      bd=0, activeforeground="white")

    botoes = [
        ("➕  Nova Planilha (100%)",    "#2E7D32", criar_nova_planilha),
        ("➕  Nova Planilha (50%)",     "#E65100", criar_nova_planilha_50),
        ("📂  Adicionar a Existente",   "#1565C0", selecionar_planilha_existente),
        ("🧹  Limpar Log",              "#616161", resetar),
        ("❓  Ajuda",                   "#4A148C", mostrar_ajuda),
    ]

    for col, (texto, cor, cmd) in enumerate(botoes):
        btn = tk.Button(frame_btn, text=texto, bg=cor, command=cmd,
                        activebackground=cor, **estilo_btn)
        btn.grid(row=0, column=col, padx=6)

    # ── Barra de progresso ────────────────────
    frame_prog = tk.Frame(root, bg="#F0F4F8")
    frame_prog.pack(fill="x", padx=30, pady=(10, 4))

    tk.Label(frame_prog, text="Progresso:", bg="#F0F4F8",
             font=("Segoe UI", 9)).pack(side="left", padx=(0, 8))

    progress = ttk.Progressbar(frame_prog, length=600, mode="determinate")
    progress.pack(side="left", fill="x", expand=True)

    # ── Log ───────────────────────────────────
    frame_log = tk.Frame(root, bg="#F0F4F8")
    frame_log.pack(fill="both", expand=True, padx=20, pady=(4, 16))

    tk.Label(frame_log, text="Log de execução:", bg="#F0F4F8",
             font=("Segoe UI", 9, "bold"), anchor="w").pack(fill="x")

    frame_texto = tk.Frame(frame_log)
    frame_texto.pack(fill="both", expand=True)

    scroll_y = tk.Scrollbar(frame_texto, orient="vertical")
    scroll_y.pack(side="right", fill="y")

    scroll_x = tk.Scrollbar(frame_texto, orient="horizontal")
    scroll_x.pack(side="bottom", fill="x")

    text_log = tk.Text(
        frame_texto,
        height=16,
        font=("Consolas", 9),
        bg="#1E1E1E", fg="#D4D4D4",
        insertbackground="white",
        yscrollcommand=scroll_y.set,
        xscrollcommand=scroll_x.set,
        wrap="none",
    )
    text_log.pack(side="left", fill="both", expand=True)

    scroll_y.config(command=text_log.yview)
    scroll_x.config(command=text_log.xview)

    log("Sistema iniciado. Aguardando ação do usuário...\n")

    root.mainloop()


if __name__ == "__main__":
    main()
