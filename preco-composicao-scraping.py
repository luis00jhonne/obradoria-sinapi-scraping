"""Carga dos preços de composição por UF e mês (abas CSD, sem desoneração, e CCD, com)."""

import sys

import pandas as pd
from openpyxl import load_workbook

from comum import (Counter, LogEnvio, codigo_inteiro, executar, exigir_registros,
                   ler_cabecalho, mostrar_descartes)
from planilha_composicao import ler_abas


def abrir_log():
    return LogEnvio("log_envio_precos_composicoes.csv", ["chave", "data_envio"],
                    "erros_envio_precos_composicoes.csv")


def numero_ou_none(valor):
    """Número da célula, ou None se vazia, zerada ou texto ('-', por exemplo)."""
    if isinstance(valor, str):
        valor = valor.strip().replace("%", "").replace(",", ".")
    numero = pd.to_numeric(valor, errors="coerce")
    return None if pd.isna(numero) or numero == 0 else float(numero)


def nomear_colunas_uf(df, linha_ufs):
    """As UFs ficam na linha acima do cabeçalho; cada uma cobre duas colunas, Custo e %AS."""
    nomes = list(df.columns)
    ufs = []
    i = next(n for n, c in enumerate(nomes) if "Unidade" in c) + 1
    while i < min(len(linha_ufs), len(nomes) - 1):
        uf = str(linha_ufs[i]).strip()
        if len(uf) == 2 and uf.isalpha() and uf.isupper():
            ufs.append(uf)
            nomes[i], nomes[i + 1] = f"{uf}_Custo", f"{uf}_AC"
            i += 2
        else:
            i += 1
    df.columns = nomes
    return df, ufs


def ler_precos(caminho, aba):
    return nomear_colunas_uf(*ler_abas(caminho, aba))


def processar_precos(df_sem, df_com, ufs, mes, emissao):
    precos, chaves, descartes = [], [], Counter()
    com_desoneracao = {}
    if df_com is not None:
        for linha in df_com.to_dict("records"):
            com_desoneracao[codigo_inteiro(linha["Codigo da Composicao"])] = linha

    for linha in df_sem.to_dict("records"):
        codigo = codigo_inteiro(linha["Codigo da Composicao"])
        if codigo is None:
            descartes["linhas sem código"] += 1
            continue
        par = com_desoneracao.get(codigo, {})
        for uf in ufs:
            valores = {
                "custoSemDesoneracao": numero_ou_none(linha.get(f"{uf}_Custo")),
                "acSemDesoneracao": numero_ou_none(linha.get(f"{uf}_AC")),
                "custoComDesoneracao": numero_ou_none(par.get(f"{uf}_Custo")),
                "acComDesoneracao": numero_ou_none(par.get(f"{uf}_AC")),
            }
            # Linha vazia no banco esconderia o último preço real na busca do mais recente
            if all(v is None for v in valores.values()):
                descartes["preços vazios"] += 1
                continue
            precos.append({"codigoComposicao": codigo, "mesAnoReferencia": mes,
                           "dataEmissao": emissao, "estado": uf, **valores})
            chaves.append(f"{codigo}|{uf}|{mes}")
    return precos, chaves, descartes


def processar(caminho, remessa):
    mes, emissao = ler_cabecalho(caminho, "CSD")
    print(f"  📅 Mês: {mes} | Emissão: {emissao}")
    df_csd, ufs = ler_precos(caminho, "CSD")
    wb = load_workbook(caminho, read_only=True)
    abas = wb.sheetnames
    wb.close()
    df_ccd = None
    if "CCD" in abas:
        df_ccd, _ = ler_precos(caminho, "CCD")
    else:
        print("  ⚠️  Sem a aba CCD: preços só sem desoneração")
    precos, chaves, descartes = processar_precos(df_csd, df_ccd, ufs, mes, emissao)
    mostrar_descartes(descartes)
    exigir_registros(precos)
    return remessa.enviar(precos, chaves)


if __name__ == "__main__":
    sys.exit(executar("PREÇOS DE COMPOSIÇÕES", "/api/preco-composicoes/lote", abrir_log, processar))
