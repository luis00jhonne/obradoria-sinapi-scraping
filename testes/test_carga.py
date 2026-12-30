"""Rodar da raiz do repositório: python -m unittest discover -s testes"""

import importlib.util
import io
import os
import sys
import tempfile
import unittest
from contextlib import redirect_stdout
from unittest import mock

import pandas as pd
import requests

RAIZ = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, RAIZ)

import comum  # noqa: E402


def script(nome):
    spec = importlib.util.spec_from_file_location(nome.replace("-", "_"), os.path.join(RAIZ, nome + ".py"))
    modulo = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(modulo)
    return modulo


def resposta(status, texto=""):
    r = requests.Response()
    r.status_code = status
    r._content = texto.encode()
    return r


class ComPastaTemporaria(unittest.TestCase):
    def setUp(self):
        pasta = tempfile.TemporaryDirectory()
        self.addCleanup(pasta.cleanup)
        self.pasta = pasta.name
        ambiente = {k: v for k, v in os.environ.items() if not k.startswith("OBRADORIA_")}
        ambiente["OBRADORIA_TOKEN"] = "t"
        for alvo in (mock.patch.object(comum, "BASE_DIR", self.pasta),
                     mock.patch.object(comum, "EXCEL_PATH", self.pasta),
                     mock.patch.object(comum.time, "sleep"),
                     mock.patch.dict(os.environ, ambiente, clear=True),
                     redirect_stdout(io.StringIO())):
            alvo.__enter__()
            self.addCleanup(alvo.__exit__, None, None, None)

    def log(self):
        return comum.LogEnvio("log.csv", ["chave", "data_envio"], "erros.csv")

    def gravar_log(self, texto):
        with open(os.path.join(self.pasta, "log.csv"), "w") as f:
            f.write(texto)


class LogTest(ComPastaTemporaria):
    def test_registra_e_recarrega(self):
        self.log().registrar(["1|MA", "2|MA"])
        self.log().registrar(["3|MA"])
        self.assertEqual(self.log().enviadas, {"1|MA", "2|MA", "3|MA"})

    def test_linha_cortada_no_fim_e_descartada(self):
        self.gravar_log("chave,data_envio\n1234,2026\n12")
        log = self.log()
        self.assertEqual(log.enviadas, {"1234"})
        log.registrar(["5"])
        self.assertEqual(self.log().enviadas, {"1234", "5"})

    def test_log_vazio_e_so_com_pedaco_do_cabecalho(self):
        for texto in ("", "chav"):
            self.gravar_log(texto)
            log = self.log()
            self.assertEqual(log.enviadas, set())
            log.registrar(["1"])
            self.assertEqual(self.log().enviadas, {"1"})

    def test_le_chave_antiga_com_ponto_zero(self):
        self.gravar_log("chave,data_envio\n104658|COMPOSICAO|88316.0,2026\n")
        self.assertEqual(self.log().enviadas, {"104658|COMPOSICAO|88316"})


class RemessaTest(ComPastaTemporaria):
    def enviar(self, quantidade, respostas):
        self.registro = self.log()
        self.remessa = comum.Remessa("/api/x/lote", self.registro)
        with mock.patch.object(comum.requests, "post", side_effect=respostas) as self.post:
            return self.remessa.enviar([{"n": i} for i in range(quantidade)],
                                       [str(i) for i in range(quantidade)])

    def test_fatia_em_lotes_e_nao_reenvia(self):
        self.assertEqual(self.enviar(1001, [resposta(202)] * 3), (1001, 0))
        self.assertEqual([len(c.kwargs["json"]) for c in self.post.call_args_list], [500, 500, 1])
        self.assertEqual(self.enviar(1001, []), (0, 0))

    def test_interrupcao_preserva_os_lotes_aceitos(self):
        with self.assertRaises(KeyboardInterrupt):
            self.enviar(1000, [resposta(202), KeyboardInterrupt()])
        self.assertEqual(len(self.log().enviadas), 500)

    def test_401_e_403_abortam_na_primeira(self):
        for status in (401, 403):
            with self.assertRaises(comum.CargaAbortada):
                self.enviar(1000, [resposta(status)])
            self.assertEqual(self.post.call_count, 1)

    def test_erro_passageiro_e_tentado_de_novo(self):
        self.assertEqual(self.enviar(1, [resposta(503), requests.Timeout(), resposta(202)]), (1, 0))

    def test_400_nao_repete_e_segue_para_o_proximo_lote(self):
        self.assertEqual(self.enviar(501, [resposta(400, "código 9"), resposta(202)]), (1, 500))
        self.assertEqual(len(self.log().enviadas), 1)
        with open(self.registro.arquivo_erros) as f:
            self.assertIn("código 9", f.read())

    def test_servidor_fora_aborta_depois_de_tres_lotes(self):
        with self.assertRaises(comum.CargaAbortada):
            self.enviar(5000, requests.ConnectionError("fora"))
        self.assertEqual(self.post.call_count, 3 * (len(comum.ESPERAS) + 1))

    def test_redirecionamento_nao_conta_como_sucesso(self):
        self.assertEqual(self.enviar(1, [resposta(302)]), (0, 1))
        self.assertFalse(self.post.call_args.kwargs["allow_redirects"])


class DestinoTest(ComPastaTemporaria):
    def test_local_por_padrao(self):
        self.assertEqual(comum.api_base(), "http://localhost:8891")

    def test_remoto_exige_https_e_confirmacao(self):
        for base, confirmado in (("http://api.exemplo.com", "api.exemplo.com"),
                                 ("https://api.exemplo.com", ""), ("api.exemplo.com", "")):
            os.environ.update(OBRADORIA_API_BASE=base, OBRADORIA_CONFIRMAR_HOST=confirmado)
            with self.assertRaises(comum.CargaAbortada):
                comum.api_base()
        os.environ.update(OBRADORIA_API_BASE="https://api.exemplo.com/",
                          OBRADORIA_CONFIRMAR_HOST="api.exemplo.com")
        self.assertEqual(comum.api_base(), "https://api.exemplo.com")


class ExecutarTest(ComPastaTemporaria):
    def rodar(self, processar, arquivos=("SINAPI_2026_01.xlsx", "SINAPI_2026_02.xlsx"), **opcoes):
        for nome in arquivos:
            open(os.path.join(self.pasta, nome), "w").close()
        return comum.executar("T", "/x", self.log, processar, **opcoes)

    def test_codigo_de_saida(self):
        self.assertEqual(self.rodar(lambda a, r: (1, 0)), 0)
        self.assertEqual(self.rodar(lambda a, r: (1, 1)), 1)
        self.assertEqual(self.rodar(mock.Mock(side_effect=ValueError)), 1)
        self.assertEqual(self.rodar(mock.Mock(side_effect=KeyboardInterrupt)), 1)

    def test_sem_token_ou_sem_planilha_falha(self):
        self.assertEqual(self.rodar(lambda a, r: (1, 0), arquivos=()), 1)
        del os.environ["OBRADORIA_TOKEN"]
        processar = mock.Mock(return_value=(1, 0))
        self.assertEqual(self.rodar(processar), 1)
        processar.assert_not_called()

    def test_aborto_nao_passa_para_a_proxima_planilha(self):
        processar = mock.Mock(side_effect=comum.CargaAbortada("x"))
        self.assertEqual(self.rodar(processar), 1)
        self.assertEqual(processar.call_count, 1)

    def test_ordem_dos_meses(self):
        vistos = []
        def anotar(arquivo, _):
            vistos.append(arquivo[-7:-5])
            return 1, 0
        self.rodar(anotar)
        self.rodar(anotar, mais_novo_primeiro=True)
        self.assertEqual(vistos, ["01", "02", "02", "01"])

    def test_segunda_instancia_e_recusada(self):
        dentro = []
        def outra(a, r):
            dentro.append(comum.executar("T", "/x", self.log, lambda a, r: (1, 0)))
            return 1, 0
        self.rodar(outra, arquivos=("SINAPI_2026_01.xlsx",))
        self.assertEqual(dentro, [1])


class PlanilhaTest(unittest.TestCase):
    def test_hiperlink(self):
        self.assertEqual(comum.extrair_codigo_hiperlink('=HYPERLINK("#"&CELL("address",A1),105003)'), 105003)
        self.assertEqual(comum.extrair_codigo_hiperlink('=HIPERLIGAÇÃO("#"&CÉL("address";A1);103370) '), 103370)
        self.assertIsNone(comum.extrair_codigo_hiperlink("=SOMA(A1)"))
        self.assertIsNone(comum.extrair_codigo_hiperlink(None))

    def test_codigo_inteiro(self):
        self.assertEqual([comum.codigo_inteiro(v) for v in (88316.0, "88316", " 7 ")], [88316, 88316, 7])
        for ruim in (None, float("nan"), "<NA>", "abc", 0, 1.5, float("inf")):
            self.assertIsNone(comum.codigo_inteiro(ruim))

    def test_cabecalho_nao_inventa_data(self):
        self.assertEqual(comum.validar_cabecalho("09/2026", "09/10/2026"), ("09/2026", "2026-10-09"))
        for mes, emissao in (("set/26", "09/10/2026"), ("09/2026", "ontem"), ("09/2026", None), (None, "09/10/2026")):
            with self.assertRaises(ValueError):
                comum.validar_cabecalho(mes, emissao)

    def test_preco_de_composicao_vazio_e_descartado(self):
        m = script("preco-composicao-scraping")
        sem = pd.DataFrame([{"Codigo da Composicao": 1, "MA_Custo": 10.5, "MA_AC": 0, "PI_Custo": "-", "PI_AC": 0}])
        com = pd.DataFrame([{"Codigo da Composicao": 1, "MA_Custo": "9,5", "MA_AC": 1, "PI_Custo": None, "PI_AC": 0}])
        precos, chaves, descartes = m.processar_precos(sem, com, ["MA", "PI"], "09/2026", "2026-10-09")
        self.assertEqual(chaves, ["1|MA|09/2026"])
        self.assertEqual((precos[0]["custoSemDesoneracao"], precos[0]["acSemDesoneracao"],
                          precos[0]["custoComDesoneracao"]), (10.5, None, 9.5))
        self.assertEqual(descartes["preços vazios"], 1)

    def test_preco_de_insumo(self):
        m = script("preco-insumo-scraping")
        sem = pd.DataFrame([{"Codigo do Insumo": 1, "Origem de Preco": None, "MA": 2.0, "PI": 0.0},
                            {"Codigo do Insumo": None, "Origem de Preco": None, "MA": 2.0, "PI": 1.0}])
        precos, chaves, descartes = m.processar_precos(sem, None, ["MA", "PI"], "09/2026", "2026-10-09")
        self.assertEqual(chaves, ["1|MA|09/2026"])
        self.assertEqual((precos[0]["origemPreco"], precos[0]["coeficienteComDesoneracao"]), ("CR", None))
        self.assertEqual(sum(descartes.values()), 2)

    def test_itens(self):
        m = script("itens-composicao-scraping")
        base = {"Descricao": "d", "Unidade": "H", "Situacao": None}
        itens, chaves, descartes = m.processar_itens(pd.DataFrame([
            {**base, "Codigo da Composicao": 10, "Tipo Item": None, "Codigo do Item": None, "Coeficiente": None},
            {**base, "Codigo da Composicao": 10, "Tipo Item": "COMPOSICAO", "Codigo do Item": 88316.0, "Coeficiente": "1,5"},
            {**base, "Codigo da Composicao": 10, "Tipo Item": "OUTRO", "Codigo do Item": 1, "Coeficiente": 1}]))
        self.assertEqual(chaves, ["10|COMPOSICAO|88316"])
        self.assertEqual((itens[0]["coeficiente"], itens[0]["situacao"]), (1.5, "COM CUSTO"))
        self.assertEqual(sum(descartes.values()), 1)


if __name__ == "__main__":
    unittest.main()
