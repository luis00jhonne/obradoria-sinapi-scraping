"""Carga dos itens de cada composição (aba Analítico)."""

import sys

import pandas as pd

from comum import (Counter, LogEnvio, codigo_inteiro, executar, exigir_registros,
                   limpar_colunas, mostrar_descartes, texto_ou_none)


def abrir_log():
    return LogEnvio("log_envio_itens_composicoes.csv", ["chave", "data_envio"],
                    "erros_envio_itens_composicoes.csv")


def processar_itens(df):
    itens, chaves, descartes = [], [], Counter()
    pai = None
    for linha in df.to_dict("records"):
        if texto_ou_none(linha.get("Codigo da Composicao")) is not None:
            pai = codigo_inteiro(linha["Codigo da Composicao"])
        tipo = texto_ou_none(linha.get("Tipo Item"))
        if tipo is None:
            continue  # linha da própria composição
        tipo = str(tipo).strip().upper()
        codigo = codigo_inteiro(linha.get("Codigo do Item"))
        coeficiente = pd.to_numeric(str(linha.get("Coeficiente")).replace(",", "."), errors="coerce")
        if pai is None or codigo is None or tipo not in ("COMPOSICAO", "INSUMO"):
            descartes["itens sem código ou de tipo desconhecido"] += 1
            continue
        if pd.isna(coeficiente):
            descartes["coeficientes vazios, enviados como 0"] += 1
            coeficiente = 0
        itens.append({
            "codigoPai": pai,
            "codigoFilho": codigo if tipo == "COMPOSICAO" else None,
            "codigoInsumo": codigo if tipo == "INSUMO" else None,
            "tipoItem": tipo,
            "coeficiente": float(coeficiente),
            "descricao": texto_ou_none(linha.get("Descricao")),
            "unidadeMedida": texto_ou_none(linha.get("Unidade")),
            "situacao": texto_ou_none(linha.get("Situacao")) or "COM CUSTO",
        })
        chaves.append(f"{pai}|{tipo}|{codigo}")
    return itens, chaves, descartes


def processar(caminho, remessa):
    df = limpar_colunas(pd.read_excel(caminho, sheet_name="Analítico", skiprows=9))
    itens, chaves, descartes = processar_itens(df)
    mostrar_descartes(descartes)
    exigir_registros(itens)
    return remessa.enviar(itens, chaves)


if __name__ == "__main__":
    # O log é por item, sem mês: o primeiro arquivo que traz o item define o coeficiente
    sys.exit(executar("ITENS DE COMPOSIÇÃO", "/api/itens-composicoes/lote", abrir_log, processar,
                      mais_novo_primeiro=True))
