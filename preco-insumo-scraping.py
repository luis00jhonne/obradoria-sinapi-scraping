"""Carga dos preços de insumo por UF e mês (abas ISD, sem desoneração, e ICD, com)."""

import sys

import pandas as pd

from comum import (Counter, LogEnvio, codigo_inteiro, executar, exigir_registros,
                   ler_cabecalho, limpar_colunas, mostrar_descartes, texto_ou_none)


def abrir_log():
    return LogEnvio("log_envio_precos_insumos.csv", ["chave", "mes_referencia", "data_envio"],
                    "erros_envio_precos_insumos.csv")


def ler_precos(caminho, aba):
    df = limpar_colunas(pd.read_excel(caminho, sheet_name=aba, skiprows=9))
    ufs = [c for c in df.columns if len(c) == 2 and c.isupper()]
    for uf in ufs:
        df[uf] = pd.to_numeric(df[uf].astype(str).str.replace(",", ".").str.strip(), errors="coerce")
    return df, ufs


def preco_ou_none(valor):
    """Preço nulo ou zerado é ausência de preço."""
    return None if valor is None or pd.isna(valor) or valor == 0 else float(valor)


def processar_precos(df_sem, df_com, ufs, mes, emissao):
    precos, chaves, descartes = [], [], Counter()
    com_desoneracao = {}
    if df_com is not None:
        for linha in df_com.to_dict("records"):
            com_desoneracao[codigo_inteiro(linha["Codigo do Insumo"])] = linha

    for linha in df_sem.to_dict("records"):
        codigo = codigo_inteiro(linha["Codigo do Insumo"])
        if codigo is None:
            descartes["linhas sem código"] += 1
            continue
        origem = str(texto_ou_none(linha.get("Origem de Preco")) or "").strip() or "CR"
        par = com_desoneracao.get(codigo, {})
        for uf in ufs:
            sem = preco_ou_none(linha.get(uf))
            if sem is None:
                descartes["preços vazios"] += 1
                continue
            precos.append({
                "codigoInsumo": codigo,
                "origemPreco": origem,
                "mesAnoReferencia": mes,
                "dataEmissao": emissao,
                "estado": uf,
                "coeficienteSemDesoneracao": sem,
                "coeficienteComDesoneracao": preco_ou_none(par.get(uf)),
            })
            chaves.append(f"{codigo}|{uf}|{mes}")
    return precos, chaves, descartes


def processar(caminho, remessa):
    mes, emissao = ler_cabecalho(caminho, "ISD")
    print(f"  📅 Mês: {mes} | Emissão: {emissao}")
    df_isd, ufs = ler_precos(caminho, "ISD")
    df_icd = None
    if "ICD" in pd.ExcelFile(caminho).sheet_names:
        df_icd, _ = ler_precos(caminho, "ICD")
    else:
        print("  ⚠️  Sem a aba ICD: preços só sem desoneração")
    precos, chaves, descartes = processar_precos(df_isd, df_icd, ufs, mes, emissao)
    mostrar_descartes(descartes)
    exigir_registros(precos)
    return remessa.enviar(precos, chaves, mes)


if __name__ == "__main__":
    sys.exit(executar("PREÇOS DE INSUMOS", "/api/preco-insumos/lote", abrir_log, processar))
