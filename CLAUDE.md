# CLAUDE.md — obradoria-sinapi-scraping

Orientações para o Claude Code neste repositório.
Contexto do produto e regras gerais: `../CLAUDE.md` do workspace.

## Visão geral

Scripts de carga que leem as planilhas SINAPI (Caixa) e alimentam a API do
ObradorIA pelos endpoints `/lote`. É processo **offline e incremental**: cada
script mantém um CSV de log e nunca reenvia o que já foi enviado.

Origem dos dados: dataset no Zenodo — DOI `10.5281/zenodo.18344137`.
Os `.xlsx` vão em `excels/` e **não são versionados**.

## Comandos

```bash
pip install -r requirements.txt
./start.sh                                # login e os cinco scripts, na ordem
python -m unittest discover -s testes     # testes, sem API nem planilha
```

A ordem (insumo → composição → preços → itens) respeita a integridade referencial: a
API recusa com 400 o lote que cita código sem cadastro. O destino é
`OBRADORIA_API_BASE` (padrão `http://localhost:8891`); host remoto exige `https` e
`OBRADORIA_CONFIRMAR_HOST`, que o `start.sh` preenche depois de perguntar.

**A conta usada para gerar `OBRADORIA_TOKEN` precisa ter `administrador = true`.**
Os cinco endpoints `/lote` (`seguranca-backend/task_04`) passaram a exigir
administrador — só a leitura de dados de referência continua aberta a qualquer
autenticado. Token de usuário comum agora recebe 403 em vez de gravar. A conta
administradora é criada por `UPDATE` deliberado (ver `../docs/cadastro-de-usuario.md`),
nunca por cadastro comum.

## Scripts e correspondências

| Script | Aba da planilha | Endpoint | Log |
| ------ | --------------- | -------- | --- |
| `insumo-scraping.py` | ISD | `/api/insumos/lote` | `log_envio_insumos.csv` |
| `composicao-scraping.py` | CSD | `/api/composicoes/lote` | `log_envio_composicoes.csv` |
| `preco-insumo-scraping.py` | ISD + ICD | `/api/preco-insumos/lote` | `log_envio_precos_insumos.csv` |
| `preco-composicao-scraping.py` | CSD + CCD | `/api/preco-composicoes/lote` | `log_envio_precos_composicoes.csv` |
| `itens-composicao-scraping.py` | Analítico | `/api/itens-composicoes/lote` | `log_envio_itens_composicoes.csv` |

ISD/CSD = sem desoneração; ICD/CCD = com desoneração (nem toda planilha tem).

## Convenções dos scripts

O que é igual nos cinco mora em `comum.py`; cada script só lê a sua aba e monta os
registros (`abrir_log`, `processar` e a função que monta, que é a testada).

- Token sempre de `OBRADORIA_TOKEN`, **nunca literal no código**: o repositório é
  público. Não imprima os cabeçalhos da requisição.
- Lote de 500. O log ganha uma linha por registro **a cada lote aceito**, com `fsync`.
- 401/403 abortam a carga; 429, 5xx e rede têm nova tentativa; outro 4xx vai para
  `erros_envio_*.csv` e a carga segue. Três lotes seguidos sem resposta abortam.
- **A nova tentativa depende de a API atualizar a chave existente** (backend com a
  `V19`). Contra um backend anterior, um timeout reenviado duplica.
- Saída com código 1 se algo falhou; o `start.sh` para ali.
- Linha descartada é contada e impressa; planilha sem registro válido é erro.

## Armadilhas

- **Todos os caminhos são relativos ao próprio script**, via
  `BASE_DIR = os.path.dirname(os.path.abspath(__file__))`: `EXCEL_PATH`, os
  `log_envio_*.csv` e os `erros_envio_*.csv`. Os scripts funcionam de qualquer
  diretório de execução — não reintroduza caminho literal nem absoluto.
- **Fórmulas HYPERLINK**: a coluna de código da composição traz fórmula, não
  valor. Os scripts extraem o número por regex — preserve isso.
- **Uma coluna por UF** nas planilhas de preço: cada linha vira até 27 registros.
  Preços nulos ou zerados são descartados de propósito.
- **Apagar os `log_envio_*.csv` reenvia tudo.** Não duplica mais, mas leva cerca de uma hora e meia:
  confirme com o usuário antes.
- **Volume alto**: 10 meses são cerca de 970 mil preços de insumos e 2,8 milhões de
  composições. Mudança no lote ou no timeout pesa no tempo total.
- **Insumo e item têm log sem mês**: só o que ainda não foi enviado sobe, e os meses
  vão do mais novo ao mais antigo. Coeficiente que muda num mês novo **não** é
  atualizado enquanto o item estiver no log.

## Contexto acadêmico

O repositório faz parte de uma dissertação de mestrado. O `README.md` documenta o
formato dos dados e traz a citação do dataset — mantenha-o atualizado ao mudar as
entidades enviadas.
