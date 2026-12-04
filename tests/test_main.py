import argparse
import io
import tempfile
import unittest
from contextlib import redirect_stderr, redirect_stdout
from pathlib import Path
from unittest.mock import MagicMock, patch

from openpyxl import Workbook

from main import (
    BloqueioIpError,
    ClienteSvrs,
    DOWNLOAD_URL,
    DownloadError,
    PORTAL_HOST,
    _localizar_navegador,
    calcular_dv,
    carregar_chaves,
    executar,
    validar_chave,
    validar_xml,
)


def montar_chave(cnpj: str, modelo: str = "65") -> str:
    base = "43" + "2610" + cnpj + modelo + "001" + "000000001" + "1" + "00000001"
    return base + str(calcular_dv(base))


class ChaveTests(unittest.TestCase):
    def test_valida_e_extrai_cnpj(self):
        chave = montar_chave("12345678000190")
        nota = validar_chave(chave)
        self.assertEqual("12345678000190", nota.cnpj)
        self.assertEqual("65", nota.modelo)

    def test_rejeita_modelo_diferente(self):
        with self.assertRaisesRegex(ValueError, "modelo 55"):
            validar_chave(montar_chave("12345678000190", "55"))

    def test_carrega_sem_duplicar_e_reporta_invalida(self):
        valida = montar_chave("12345678000190")
        invalida = valida[:-1] + str((int(valida[-1]) + 1) % 10)
        with tempfile.TemporaryDirectory() as diretorio:
            arquivo = Path(diretorio) / "chaves.csv"
            arquivo.write_text(f"chave\n{valida}\n{valida}\n{invalida}\n", encoding="utf-8")
            notas, erros = carregar_chaves(arquivo)
        self.assertEqual([valida], [nota.chave for nota in notas])
        self.assertEqual(1, len(erros))

    def test_carrega_coluna_chave_fiscal_de_todas_as_abas_xlsx(self):
        chave_a = montar_chave("12345678000190")
        chave_b = montar_chave("98765432000110")
        with tempfile.TemporaryDirectory() as diretorio:
            arquivo = Path(diretorio) / "ausentes.xlsx"
            workbook = Workbook()
            primeira = workbook.active
            primeira.title = "Aprovados"
            primeira.append(["Tipo", "Chave fiscal", "Status"])
            primeira.append(["Cupom (NFC-e)", chave_a, "Ausente"])
            segunda = workbook.create_sheet("Diversos")
            segunda.append(["Tipo", "Chave Fiscal", "Status"])
            segunda.append(["Cupom (NFC-e)", chave_b, "Ausente"])
            workbook.save(arquivo)
            notas, erros = carregar_chaves(arquivo)
        self.assertFalse(erros)
        self.assertEqual([chave_a, chave_b], [nota.chave for nota in notas])


class ExecutarTests(unittest.TestCase):
    def _args(self, diretorio: Path, chaves: list[str]) -> argparse.Namespace:
        arquivo = diretorio / "chaves.txt"
        arquivo.write_text("\n".join(chaves), encoding="utf-8")
        return argparse.Namespace(
            chaves=arquivo,
            saida=diretorio / "xml",
            intervalo=15.0,
            timeout=10.0,
            tentativas=1,
            sobrescrever=False,
            reiniciar_navegador=False,
        )

    def _executar(self, args: argparse.Namespace) -> tuple[int, str]:
        saida = io.StringIO()
        with redirect_stdout(saida), redirect_stderr(io.StringIO()):
            codigo = executar(args)
        return codigo, saida.getvalue()

    @patch("main.ClienteSvrs", side_effect=DownloadError("navegador ausente"))
    def test_falha_ao_abrir_navegador_conta_cada_chave_uma_vez(self, _cliente):
        chaves = [montar_chave("12345678000190"), montar_chave("98765432000110")]
        with tempfile.TemporaryDirectory() as diretorio:
            codigo, saida = self._executar(self._args(Path(diretorio), chaves))
        self.assertEqual(1, codigo)
        self.assertIn("Resumo: 0 concluída(s), 2 falha(s).", saida)

    @patch("main.time.sleep")
    @patch("main.ClienteSvrs")
    def test_espera_somente_entre_consultas(self, cliente_cls, sleep):
        chaves = [montar_chave("12345678000190"), montar_chave("98765432000110")]
        cliente_cls.return_value.avisos = []
        cliente_cls.return_value.baixar.return_value = b"<NFe />"
        with tempfile.TemporaryDirectory() as diretorio:
            codigo, saida = self._executar(self._args(Path(diretorio), chaves))
        self.assertEqual(0, codigo)
        self.assertIn("Resumo: 2 concluída(s), 0 falha(s).", saida)
        sleep.assert_called_once_with(15.0)
        cliente_cls.return_value.close.assert_called_once_with()


class XmlTests(unittest.TestCase):
    def test_monitora_seletor_antes_da_navegacao_e_encerra_em_falha(self):
        cliente = object.__new__(ClienteSvrs)
        cliente.tentativas = 1
        cliente.reiniciar_navegador = False
        cliente.renovar_aba = False
        cliente.page = object()
        eventos = []
        monitor = object()

        def iniciar_monitor():
            eventos.append("iniciar")
            return monitor

        def falhar_navegacao(_):
            eventos.append("navegar")
            raise DownloadError("falha")

        cliente._iniciar_monitor_certificado = iniciar_monitor
        cliente._baixar_uma_vez = falhar_navegacao
        cliente._parar_monitor_certificado = lambda processo: eventos.append(("parar", processo))

        with self.assertRaisesRegex(DownloadError, "falha"):
            cliente.baixar(validar_chave(montar_chave("12345678000190")))
        self.assertEqual(["iniciar", "navegar", ("parar", monitor)], eventos)

    def test_localiza_chromium_em_caminho_configurado(self):
        with tempfile.TemporaryDirectory() as diretorio:
            navegador = Path(diretorio) / "chrome.exe"
            navegador.touch()
            with patch.dict("main.os.environ", {"NFE_BROWSER_PATH": str(navegador)}):
                self.assertEqual(navegador, _localizar_navegador())

    def test_localiza_chromium_no_path_linux(self):
        with tempfile.TemporaryDirectory() as diretorio:
            navegador = Path(diretorio) / "chromium"
            navegador.touch()
            with patch.dict("main.os.environ", {}, clear=True), patch(
                "main.shutil.which",
                side_effect=lambda nome: str(navegador) if nome == "chromium" else None,
            ):
                self.assertEqual(navegador, _localizar_navegador())

    def test_localiza_chromium_do_webtop_sem_path(self):
        with patch.dict("main.os.environ", {}, clear=True), patch(
            "main.Path.is_file", autospec=True,
            side_effect=lambda caminho: caminho.as_posix().endswith("/usr/bin/chromium"),
        ):
            self.assertEqual(Path("/usr/bin/chromium"), _localizar_navegador())

    @patch("main.time.sleep")
    def test_renova_aba_em_retry_sem_encerrar_browser(self, _sleep):
        from main import DownloadError

        cliente = object.__new__(ClienteSvrs)
        cliente.timeout = 10
        cliente.tentativas = 2
        cliente.reiniciar_navegador = False
        cliente.renovar_aba = True
        cliente._diretorio_download = Path("downloads")
        cliente.avisos = []
        cliente._aba_base = MagicMock()
        cliente.page = cliente._aba_base
        cliente.browser = MagicMock()
        primeira, segunda = MagicMock(), MagicMock()
        cliente.browser.new_tab.side_effect = [primeira, segunda]
        cliente._baixar_uma_vez = MagicMock(side_effect=[DownloadError("temporário"), b"xml"])

        self.assertEqual(b"xml", cliente.baixar(validar_chave(montar_chave("12345678000190"))))
        self.assertEqual(2, cliente.browser.new_tab.call_count)
        for chamada in cliente.browser.new_tab.call_args_list:
            self.assertEqual({"new_context": False}, chamada.kwargs)
        primeira.close.assert_called_once_with()
        segunda.close.assert_called_once_with()
        cliente._aba_base.close.assert_not_called()
        cliente.browser.quit.assert_not_called()
        self.assertIs(cliente.page, cliente._aba_base)

    def test_detecta_bloqueio_por_multiplas_consultas(self):
        class Corpo:
            text = "IP não autorizado devido múltiplas consultas"

        class Pagina:
            def ele(self, locator, timeout):
                return Corpo() if locator == "tag:body" else None

        cliente = object.__new__(ClienteSvrs)
        cliente.page = Pagina()
        with self.assertRaises(BloqueioIpError):
            cliente._verificar_bloqueio_ip()

    def test_valida_nfe_proc(self):
        chave = montar_chave("12345678000190")
        xml = (
            '<nfeProc xmlns="http://www.portalfiscal.inf.br/nfe">'
            f'<NFe><infNFe Id="NFe{chave}" /></NFe><protNFe><infProt>'
            f"<chNFe>{chave}</chNFe>"
            "</infProt></protNFe></nfeProc>"
        ).encode()
        validar_xml(xml, chave)

    def test_rejeita_xml_de_outra_chave(self):
        solicitada = montar_chave("12345678000190")
        recebida = montar_chave("98765432000110")
        xml = f'<NFe><infNFe Id="NFe{recebida}" /></NFe>'.encode()
        with self.assertRaisesRegex(RuntimeError, "diferente"):
            validar_xml(xml, solicitada)

    def test_cliente_controla_pagina_e_valida_download(self):
        chave = montar_chave("12345678000190")
        xml = (
            '<nfeProc xmlns="http://www.portalfiscal.inf.br/nfe">'
            f'<NFe><infNFe Id="NFe{chave}" /></NFe></nfeProc>'
        ).encode()

        with tempfile.TemporaryDirectory() as diretorio:
            arquivo = Path(diretorio) / f"{chave}-procNFe.xml"
            arquivo.write_bytes(xml)
            eventos = []

            class ElementoFalso:
                def __init__(self, nome):
                    self.nome = nome
                    self.text = ""
                    self.click = CliqueFalso(nome)

                def input(self, valor, clear=False):
                    eventos.append(("input", self.nome, valor, clear))

            class CliqueFalso:
                def __init__(self, nome):
                    self.nome = nome

                def __call__(self):
                    eventos.append(("click", self.nome))

                def to_download(self, timeout):
                    eventos.append(("download", self.nome, timeout))
                    return MissaoFalsa()

            class ConfiguracaoFalsa:
                def download_file_name(self, nome):
                    eventos.append(("nome", nome))

            class MissaoFalsa:
                state = "completed"
                final_path = str(arquivo)

            class EsperaFalsa:
                def download_begin(self, timeout):
                    return MissaoFalsa()

                def downloads_done(self, timeout, cancel_if_timeout):
                    return True

            class PaginaFalsa:
                url = DOWNLOAD_URL
                title = "Portal SVRS"
                set = ConfiguracaoFalsa()
                wait = EsperaFalsa()

                def get(self, url, timeout):
                    eventos.append(("get", url))
                    return True

                def ele(self, locator, timeout):
                    if locator == "#ChaveAcessoDfe":
                        return ElementoFalso("chave")
                    if locator.startswith("xpath:"):
                        return ElementoFalso("consultar")
                    if locator == "#btnExportar":
                        return ElementoFalso("exportar")
                    return None

            cliente = object.__new__(ClienteSvrs)
            cliente.timeout = 10
            cliente.tentativas = 1
            cliente.avisos = []
            cliente.page = PaginaFalsa()
            self.assertEqual(xml, cliente.baixar(validar_chave(chave)))

        self.assertIn(("input", "chave", chave, True), eventos)
        self.assertIn(("click", "consultar"), eventos)
        self.assertIn(("download", "exportar", 10), eventos)

    def test_cliente_reinicia_navegador_a_cada_download(self):
        chave = montar_chave("12345678000190")
        chamadas = []

        cliente = object.__new__(ClienteSvrs)
        cliente.timeout = 10
        cliente.tentativas = 1
        cliente.reiniciar_navegador = True
        cliente._navegador = Path("chrome.exe")
        cliente.browser = None
        cliente.page = None

        def abrir():
            chamadas.append("abrir")
            cliente.browser = object()
            cliente.page = object()

        def fechar():
            chamadas.append("fechar")
            cliente.browser = None
            cliente.page = None

        def baixar_uma_vez(_nota):
            chamadas.append("baixar")
            return b"<xml />"

        cliente._abrir_navegador = abrir
        cliente._fechar_navegador = fechar
        cliente._baixar_uma_vez = baixar_uma_vez

        resultado = cliente.baixar(validar_chave(chave))
        self.assertEqual(b"<xml />", resultado)
        self.assertEqual(["abrir", "baixar", "fechar"], chamadas)

    def test_cliente_mantem_mesma_sessao_entre_downloads(self):
        chave_1 = montar_chave("12345678000190")
        chave_2 = montar_chave("98765432000110")
        chamadas = []

        cliente = object.__new__(ClienteSvrs)
        cliente.timeout = 10
        cliente.tentativas = 1
        cliente.reiniciar_navegador = False
        cliente._navegador = Path("chrome.exe")
        cliente.browser = object()
        cliente.page = object()

        def baixar_uma_vez(nota):
            chamadas.append(f"baixar:{nota.chave}")
            return b"<xml />"

        def fechar():
            chamadas.append("fechar")

        cliente._fechar_navegador = fechar
        cliente._baixar_uma_vez = baixar_uma_vez

        cliente.baixar(validar_chave(chave_1))
        cliente.baixar(validar_chave(chave_2))

        # Não deve fechar o navegador entre downloads
        self.assertNotIn("fechar", chamadas)
        self.assertEqual([f"baixar:{chave_1}", f"baixar:{chave_2}"], chamadas)

    @patch("main.Chromium")
    @patch("main.ChromiumOptions")
    def test_abrir_navegador_configura_porta_sem_bloquear(self, mock_options_cls, mock_chromium_cls):
        mock_options = mock_options_cls.return_value
        mock_browser = mock_chromium_cls.return_value
        mock_page = MagicMock()
        mock_browser.latest_tab = mock_page

        cliente = object.__new__(ClienteSvrs)
        cliente.browser = None
        cliente.page = None
        cliente.PORTA_PADRAO = 9555
        cliente._navegador = Path("chrome.exe")
        cliente._diretorio_download = Path("downloads")
        cliente._perfil = Path("perfil-teste")
        cliente._cookies_sessao = []
        cliente.timeout = 30

        cliente._abrir_navegador()
        mock_options.set_local_port.assert_called_with(9555)
        mock_options.set_user_data_path.assert_called_with("perfil-teste")
        self.assertIsNotNone(cliente.browser)
        self.assertIsNotNone(cliente.page)

    @patch("main.Chromium")
    @patch("main.ChromiumOptions")
    def test_preserva_cookies_svrs_ao_fechar_e_reabrir(self, _opcoes, chromium):
        cookie = {"name": "sessao", "value": "teste", "domain": PORTAL_HOST, "path": "/"}
        antigo = MagicMock()
        antigo.latest_tab.cookies.return_value = [
            cookie,
            {"name": "outro", "value": "ignorar", "domain": "example.com"},
        ]
        cliente = object.__new__(ClienteSvrs)
        cliente.browser = antigo
        cliente.page = antigo.latest_tab
        cliente.avisos = []
        cliente._perfil = Path("perfil-teste")
        cliente._navegador = Path("chrome.exe")
        cliente._diretorio_download = Path("downloads")
        cliente.timeout = 30

        cliente._fechar_navegador()
        antigo.quit.assert_called_once_with(timeout=5, force=False)
        self.assertIsNone(cliente.browser)
        cliente._abrir_navegador()
        chromium.return_value.latest_tab.set.cookies.assert_called_once_with([cookie])


if __name__ == "__main__":
    unittest.main()
