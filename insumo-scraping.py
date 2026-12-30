"""Carga dos insumos do SINAPI (aba ISD)."""

import sys

import pandas as pd

from comum import (Counter, LogEnvio, codigo_inteiro, executar, exigir_registros,
                   limpar_colunas, mostrar_descartes, texto_ou_none)


def abrir_log():
    return LogEnvio("log_envio_insumos.csv", ["codigo", "data_envio"], "erros_envio_insumos.csv")


def montar_insumos(df):
    insumos, chaves, descartes = [], [], Counter()
    for _, linha in df.iterrows():
        codigo = codigo_inteiro(linha["Codigo do Insumo"])
        nome = texto_ou_none(linha["Descricao do Insumo"])
        if codigo is None or nome is None:
            descartes["sem código ou descrição"] += 1
            continue
        insumos.append({
            "classificacao": texto_ou_none(linha["Classificacao"]),
            "codigo": codigo,
            "nome": nome,
            "unidadeMedida": texto_ou_none(linha["Unidade"]),
        })
        chaves.append(str(codigo))
    return insumos, chaves, descartes


def processar(caminho, remessa):
    df = limpar_colunas(pd.read_excel(caminho, sheet_name="ISD", skiprows=9))
    insumos, chaves, descartes = montar_insumos(df)
    mostrar_descartes(descartes)
    exigir_registros(insumos)
    return remessa.enviar(insumos, chaves)


if __name__ == "__main__":
    # O log é por código, sem mês: o primeiro arquivo que traz o insumo define a descrição
    sys.exit(executar("INSUMOS", "/api/insumos/lote", abrir_log, processar, mais_novo_primeiro=True))
