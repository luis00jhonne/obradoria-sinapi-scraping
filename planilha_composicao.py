"""Leitura das abas CSD e CCD, onde o código da composição é uma fórmula HYPERLINK."""

import pandas as pd
from openpyxl import load_workbook

from comum import extrair_codigo_hiperlink, limpar_colunas

LINHA_CABECALHO = 9  # linha 10 do Excel; a 9 traz as UFs


def ler_abas(caminho, aba):
    """DataFrame com os códigos extraídos das fórmulas, e a linha das UFs."""
    # Duas leituras: os valores calculados e as fórmulas da coluna de código
    wb = load_workbook(filename=caminho, data_only=True, read_only=True)
    linhas = list(wb[aba].iter_rows(values_only=True))
    wb.close()
    cabecalho = linhas[LINHA_CABECALHO]
    coluna = next((i for i, c in enumerate(cabecalho)
                   if c and "Composição" in str(c) and "digo" in str(c)), None)
    if coluna is None:
        raise ValueError(f"aba {aba}: coluna 'Código da Composição' não encontrada")

    wb = load_workbook(filename=caminho, data_only=False, read_only=True)
    formulas = [linha[0] for linha in wb[aba].iter_rows(
        min_row=LINHA_CABECALHO + 2, min_col=coluna + 1, max_col=coluna + 1, values_only=True)]
    wb.close()

    dados = linhas[LINHA_CABECALHO + 1:]
    if len(formulas) != len(dados):
        raise ValueError(f"aba {aba}: {len(formulas)} fórmulas para {len(dados)} linhas")
    codigos = [extrair_codigo_hiperlink(f) if isinstance(f, str) and f.startswith("=") else f
               for f in formulas]
    df = pd.DataFrame(dados, columns=cabecalho)
    df.isetitem(coluna, pd.Series(codigos, dtype=object))
    return limpar_colunas(df), linhas[LINHA_CABECALHO - 1]
