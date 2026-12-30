"""O que os cinco scripts de carga têm em comum: destino, token, log, envio e saída."""

import csv
import fcntl
import glob
import os
import re
import sys
import time
import traceback
import unicodedata
from collections import Counter
from datetime import datetime
from urllib.parse import urlparse

import requests
from openpyxl import load_workbook

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
# Planilhas baixadas do dataset no Zenodo
EXCEL_PATH = os.path.join(BASE_DIR, "excels")

HOSTS_LOCAIS = {"localhost", "127.0.0.1", "::1"}
TAMANHO_LOTE = 500
TIMEOUT = 60
# Espera, em segundos, antes de cada nova tentativa em 429, 5xx e falha de rede
ESPERAS = (2, 5, 15)
# Tantos lotes seguidos perdidos por servidor ou rede: não adianta continuar
MAXIMO_SEGUIDOS = 3


class CargaAbortada(Exception):
    """Falha que o próximo lote também teria (token, permissão, servidor fora)."""


# ------------------------------
# DESTINO E TOKEN
# ------------------------------

def api_base():
    """Endereço da API (OBRADORIA_API_BASE); host remoto exige https e confirmação."""
    base = os.getenv("OBRADORIA_API_BASE", "http://localhost:8891").rstrip("/")
    url = urlparse(base)
    if url.scheme not in ("http", "https") or not url.hostname:
        raise CargaAbortada(f"OBRADORIA_API_BASE inválida: {base}")
    if url.hostname not in HOSTS_LOCAIS:
        if url.scheme != "https":
            raise CargaAbortada("host remoto só por https: o token iria em claro.")
        if os.getenv("OBRADORIA_CONFIRMAR_HOST") != url.hostname:
            raise CargaAbortada(
                f"a carga iria para {url.hostname}. Se for isso mesmo, exporte "
                f"OBRADORIA_CONFIRMAR_HOST={url.hostname}")
    return base


def cabecalhos():
    token = os.getenv("OBRADORIA_TOKEN", "").strip()
    if not token:
        raise CargaAbortada("OBRADORIA_TOKEN não definido (use o ./start.sh, que faz o login).")
    return {"Content-Type": "application/json", "Authorization": f"Bearer {token}"}


# ------------------------------
# LOG DE ENVIO
# ------------------------------

def normalizar_chave(chave):
    """'104658|COMPOSICAO|88316.0' (logs antigos) e '104658|COMPOSICAO|88316' são o mesmo item."""
    return "|".join(re.sub(r"\.0$", "", parte) for parte in str(chave).split("|"))


class LogEnvio:
    """CSV do que já foi aceito pela API, acrescentado a cada lote."""

    def __init__(self, nome, colunas, nome_erros):
        self.arquivo = os.path.join(BASE_DIR, nome)
        self.arquivo_erros = os.path.join(BASE_DIR, nome_erros)
        self.colunas = colunas
        self.enviadas = set()
        self._descartar_linha_cortada()
        self._carregar()

    def _descartar_linha_cortada(self):
        # Queda no meio da escrita deixa a última linha sem quebra; '12' cortado de
        # '1234' passaria por outro código. Sem ela, o registro só é reenviado.
        if not os.path.exists(self.arquivo):
            return
        with open(self.arquivo, "rb+") as f:
            tamanho = fim = f.seek(0, os.SEEK_END)
            while fim > 0:
                inicio = max(0, fim - 4096)
                f.seek(inicio)
                quebra = f.read(fim - inicio).rfind(b"\n")
                if quebra >= 0:
                    fim = inicio + quebra + 1
                    break
                fim = inicio
            if fim < tamanho:
                f.truncate(fim)

    def _carregar(self):
        if not os.path.exists(self.arquivo) or os.path.getsize(self.arquivo) == 0:
            return
        with open(self.arquivo, newline="", encoding="utf-8") as f:
            leitor = csv.reader(f)
            colunas = next(leitor)
            if colunas != self.colunas:
                raise CargaAbortada(f"cabeçalho inesperado em {self.arquivo}: {colunas}")
            self.enviadas = {normalizar_chave(linha[0]) for linha in leitor if linha}

    def zerar(self):
        self.enviadas = set()
        if os.path.exists(self.arquivo):
            os.remove(self.arquivo)

    def registrar(self, chaves, *extras):
        agora = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        self._acrescentar(self.arquivo, self.colunas, [[c, *extras, agora] for c in chaves])
        self.enviadas.update(chaves)

    def registrar_erro(self, chaves, erro):
        agora = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        self._acrescentar(self.arquivo_erros, ["chaves", "erro", "data"],
                          [[",".join(map(str, chaves)), erro[:500], agora]])

    @staticmethod
    def _acrescentar(arquivo, colunas, linhas):
        with open(arquivo, "a", newline="", encoding="utf-8") as f:
            escritor = csv.writer(f, lineterminator="\n")
            if f.tell() == 0:
                escritor.writerow(colunas)
            escritor.writerows(linhas)
            f.flush()
            os.fsync(f.fileno())


# ------------------------------
# ENVIO
# ------------------------------

class Remessa:
    """Envia registros em lotes. Reenviar é seguro: a API atualiza a chave que já existe."""

    def __init__(self, endpoint, log):
        self.url = api_base() + endpoint
        self.headers = cabecalhos()
        self.log = log
        self.seguidos = 0

    def enviar(self, registros, chaves, *extras_do_log):
        """Envia o que falta e devolve (sucessos, falhas)."""
        novos = {}
        for registro, chave in zip(registros, chaves):
            if chave not in self.log.enviadas:
                novos[chave] = registro
        print(f"  📦 Total: {len(chaves)} | A enviar: {len(novos)}")

        pendentes = list(novos.items())
        lotes = [pendentes[i:i + TAMANHO_LOTE] for i in range(0, len(pendentes), TAMANHO_LOTE)]
        sucessos = falhas = 0
        for n, lote in enumerate(lotes, 1):
            chaves_lote = [chave for chave, _ in lote]
            erro = self._postar([registro for _, registro in lote], chaves_lote)
            if erro is None:
                self.log.registrar(chaves_lote, *extras_do_log)
                sucessos += len(lote)
                print(f"    ✓ Lote {n}/{len(lotes)}: {len(lote)} enviados")
            else:
                self.log.registrar_erro(chaves_lote, erro)
                falhas += len(lote)
                print(f"    ✗ Lote {n}/{len(lotes)}: {erro[:300]}")
                if self.seguidos >= MAXIMO_SEGUIDOS:
                    raise CargaAbortada(f"{self.seguidos} lotes seguidos sem resposta da API.")
        return sucessos, falhas

    def _postar(self, lote, chaves):
        """None se a API aceitou; senão, o erro. Token e permissão abortam a carga."""
        erro = ""
        for espera in (*ESPERAS, None):
            try:
                # Redirecionamento levaria o token a outro endereço, ou viraria GET
                resposta = requests.post(self.url, json=lote, headers=self.headers,
                                         timeout=TIMEOUT, allow_redirects=False)
            except (requests.ConnectionError, requests.Timeout) as e:
                erro = str(e)
            else:
                status = resposta.status_code
                if status in (200, 201, 202):
                    self.seguidos = 0
                    return None
                erro = f"HTTP {status}: {resposta.text[:400]}"
                if status in (401, 403):
                    self.log.registrar_erro(chaves, erro)
                    motivo = ("token inválido ou expirado" if status == 401
                              else "a conta do token não é administradora")
                    raise CargaAbortada(f"HTTP {status}: {motivo}.")
                if status != 429 and status < 500:
                    self.seguidos = 0
                    return erro
            if espera is not None:
                print(f"    … nova tentativa em {espera} s ({erro[:80]})")
                time.sleep(espera)
        self.seguidos += 1
        return erro


# ------------------------------
# PLANILHA
# ------------------------------

def remover_acentos(texto):
    if not isinstance(texto, str):
        return "" if texto is None else str(texto)
    return "".join(c for c in unicodedata.normalize("NFD", texto) if unicodedata.category(c) != "Mn")


def limpar_colunas(df):
    df.columns = [remover_acentos(c).strip().replace("\n", " ") for c in df.columns]
    return df


def codigo_inteiro(valor):
    """Código do SINAPI como int, ou None se a célula não traz um código."""
    try:
        numero = float(str(valor).strip())
        codigo = int(numero)
    except (ValueError, OverflowError):
        return None
    return codigo if codigo > 0 and codigo == numero else None


def texto_ou_none(valor):
    """NaN não é JSON válido: célula vazia vai como nulo."""
    return None if valor is None or valor != valor else valor


def extrair_codigo_hiperlink(formula):
    """Extrai o código do segundo argumento de HIPERLIGAÇÃO/HYPERLINK.

    PT: =HIPERLIGAÇÃO("#"&CÉL("address";DESLOCAMENTO(...));103370)
    EN: =HYPERLINK("#"&CELL("address",OFFSET(...)),105003)
    """
    if not isinstance(formula, str):
        return None
    achado = re.search(r"[,;](\d+)\)\s*$", formula)
    return int(achado.group(1)) if achado else None


def ler_cabecalho(caminho, aba):
    """Mês de referência (B3, MM/AAAA) e data de emissão (B4, em ISO). Falha se não reconhecer."""
    wb = load_workbook(filename=caminho, data_only=True, read_only=True)
    try:
        mes, emissao = (linha[0] for linha in wb[aba].iter_rows(
            min_row=3, max_row=4, min_col=2, max_col=2, values_only=True))
    finally:
        wb.close()
    return validar_cabecalho(mes, emissao)


def validar_cabecalho(mes, emissao):
    mes = str(mes).strip()
    if not re.fullmatch(r"(0[1-9]|1[0-2])/\d{4}", mes):
        raise ValueError(f"mês de referência inesperado em B3: {mes!r}")
    if isinstance(emissao, str):
        emissao = datetime.strptime(emissao.strip(), "%d/%m/%Y")
    if not hasattr(emissao, "strftime"):
        raise ValueError(f"data de emissão inesperada em B4: {emissao!r}")
    return mes, emissao.strftime("%Y-%m-%d")


def mostrar_descartes(descartes):
    if descartes:
        print("  🗑️  Descartados: " + ", ".join(f"{n} {motivo}" for motivo, n in descartes.most_common()))


# ------------------------------
# EXECUÇÃO
# ------------------------------

def executar(titulo, endpoint, log, processar, mais_novo_primeiro=False):
    """Processa cada planilha e devolve o código de saída (0 só se nada falhou).

    `processar(caminho, remessa)` devolve (sucessos, falhas). O nome do arquivo traz
    AAAA_MM, então a ordem alfabética é a dos meses.
    """
    print("=" * 70, f"INICIANDO: {titulo}", "=" * 70, sep="\n")
    trava = open(os.path.join(BASE_DIR, f".{os.path.basename(sys.argv[0])}.lock"), "w")
    try:
        fcntl.flock(trava, fcntl.LOCK_EX | fcntl.LOCK_NB)
    except OSError:
        print("❌ Este script já está rodando em outro terminal.")
        return 1

    sucessos = falhas = 0
    com_erro = []
    abortada = None
    try:
        registro = log()
        remessa = Remessa(endpoint, registro)
        print(f"🌐 Destino: {remessa.url}")
        arquivos = sorted(glob.glob(os.path.join(EXCEL_PATH, "*.xlsx")), reverse=mais_novo_primeiro)
        arquivos = [a for a in arquivos if not os.path.basename(a).startswith("~$")]
        if not arquivos:
            raise CargaAbortada(f"nenhuma planilha .xlsx em {EXCEL_PATH}")
        for n, arquivo in enumerate(arquivos, 1):
            nome = os.path.basename(arquivo)
            print(f"\n[{n}/{len(arquivos)}] 📄 {nome}")
            try:
                certos, errados = processar(arquivo, remessa)
            except CargaAbortada:
                raise
            except Exception:
                traceback.print_exc()
                com_erro.append(nome)
                continue
            sucessos += certos
            falhas += errados
            print(f"  Concluído: {certos} enviados, {errados} falhas")
    except CargaAbortada as e:
        abortada = e
    except KeyboardInterrupt:
        abortada = "interrompida pelo usuário"
    finally:
        trava.close()

    print("\n" + "=" * 70, "RESUMO FINAL", "=" * 70, sep="\n")
    print(f"✓ Enviados: {sucessos}")
    print(f"✗ Falhas: {falhas}")
    if com_erro:
        print(f"✗ Planilhas com erro: {', '.join(com_erro)}")
    if abortada:
        print(f"❌ Carga abortada: {abortada}")
    if falhas:
        print(f"⚠️  Verifique: {registro.arquivo_erros}")
    if abortada or falhas or com_erro:
        print("Rode de novo depois de corrigir: o que já foi aceito não é reenviado.")
        return 1
    return 0


def exigir_registros(registros):
    """Planilha sem nenhum registro válido é mudança de layout, não sucesso."""
    if not registros:
        raise ValueError("nenhum registro válido na planilha: o layout mudou?")


