"""Carga das composições do SINAPI (aba CSD)."""

import sys

from comum import (Counter, LogEnvio, codigo_inteiro, executar, exigir_registros,
                   mostrar_descartes, texto_ou_none)
from planilha_composicao import ler_abas


def abrir_log():
    return LogEnvio("log_envio_composicoes.csv", ["codigo", "data_envio"], "erros_envio_composicoes.csv")


def montar_composicoes(df):
    composicoes, chaves, descartes = [], [], Counter()
    for _, linha in df.iterrows():
        codigo = codigo_inteiro(linha["Codigo da Composicao"])
        nome = texto_ou_none(linha["Descricao"])
        if codigo is None or nome is None:
            descartes["sem código ou descrição"] += 1
            continue
        composicoes.append({
            "grupo": texto_ou_none(linha["Grupo"]),
            "codigo": codigo,
            "nome": nome,
            "unidadeMedida": texto_ou_none(linha["Unidade"]),
        })
        chaves.append(str(codigo))
    return composicoes, chaves, descartes


def processar(caminho, remessa):
    df, _ = ler_abas(caminho, "CSD")
    composicoes, chaves, descartes = montar_composicoes(df)
    mostrar_descartes(descartes)
    exigir_registros(composicoes)
    # Cada mês é reenviado inteiro, do mais antigo ao mais novo: vale a descrição mais recente
    remessa.log.zerar()
    return remessa.enviar(composicoes, chaves)


if __name__ == "__main__":
    sys.exit(executar("COMPOSIÇÕES", "/api/composicoes/lote", abrir_log, processar))
