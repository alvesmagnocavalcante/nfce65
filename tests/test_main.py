import tempfile
import threading
import unittest
from pathlib import Path
from unittest.mock import MagicMock, patch

from openpyxl import Workbook

from main import (
    BloqueioIpError,
    ClienteSvrs,
    DOWNLOAD_URL,
    DownloadError,
    PORTAL_HOST,
    _confirmar_dialogo_certificado,
    _clicar_ok_com_mouse,
    _powershell,
    _configurar_politica_certificado,
    Solicitacao,
    agrupar_solicitacoes,
    calcular_dv,
    carregar_chaves,
    indexar_certificados,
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
        self.assertEqual([valida], [solicitacao.nota.chave for solicitacao in notas])
        self.assertEqual(1, len(erros))

    def test_le_cnpj_do_certificado_na_mesma_linha(self):
        chave = montar_chave("12345678000190")
        with tempfile.TemporaryDirectory() as diretorio:
            arquivo = Path(diretorio) / "chaves.csv"
            arquivo.write_text(
                f"chave;cnpj_certificado\n{chave};98765432000110\n", encoding="utf-8"
            )
            solicitacoes, erros = carregar_chaves(arquivo)
        self.assertFalse(erros)
        self.assertEqual("98765432000110", solicitacoes[0].certificado_cnpj)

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
            solicitacoes, erros = carregar_chaves(arquivo)
        self.assertFalse(erros)
        self.assertEqual([chave_a, chave_b], [s.nota.chave for s in solicitacoes])


class CertificadoTests(unittest.TestCase):
    @patch("main._clicar_ok_com_mouse")
    @patch("main._ativar_janela_certificado")
    def test_dialogo_xaml_sem_controles_acessiveis(self, ativar, clicar):
        janela = MagicMock(handle=123)
        janela.window_text.return_value = "Segurança do Windows"
        janela.class_name.return_value = "Credential Dialog Xaml Host"
        janela.descendants.return_value = []
        janela.wait_not.return_value = True
        desktop = MagicMock()
        desktop.windows.return_value = [janela]
        self.assertTrue(_confirmar_dialogo_certificado(
            "", threading.Event(), 1, desktop_factory=lambda: desktop
        ))
        ativar.assert_called_once_with(janela)
        clicar.assert_called_once_with(janela)

    def test_mouse_clica_no_centro_do_botao_somente_com_foco(self):
        janela = MagicMock(handle=100)
        botao = MagicMock()
        botao.rectangle.return_value = MagicMock(left=200, right=400, top=500, bottom=550)
        with (
            patch("win32gui.GetForegroundWindow", return_value=100) as foco,
            patch("win32gui.WindowFromPoint", return_value=101),
            patch("win32gui.GetAncestor", return_value=100),
            patch("main._mover_mouse_certificado") as mover,
            patch("pyautogui.click") as mouse,
            patch("main.time.sleep"),
        ):
            _clicar_ok_com_mouse(janela, botao)
            mover.assert_called_once_with((300, 525))
            mouse.assert_called_once_with()
            mouse.reset_mock()
            foco.return_value = 999
            with self.assertRaisesRegex(RuntimeError, "primeiro plano"):
                _clicar_ok_com_mouse(janela, botao)
            mouse.assert_not_called()

    def test_nao_confirma_janela_apenas_pelo_titulo(self):
        teclas = []

        class Janela:
            def window_text(self):
                return "Segurança do Windows"

            def descendants(self):
                return []

            def set_focus(self):
                pass

            def type_keys(self, valor):
                teclas.append(valor)

        class DesktopFalso:
            def windows(self, visible_only):
                return [Janela()]

        confirmou = _confirmar_dialogo_certificado(
            "EMPRESA TESTE",
            threading.Event(),
            timeout=1,
            desktop_factory=DesktopFalso,
        )
        self.assertFalse(confirmou)
        self.assertEqual([], teclas)

    @patch("main._clicar_ok_com_mouse")
    @patch("main._ativar_janela_certificado")
    def test_confirma_somente_dialogo_do_portal_e_certificado_esperado(self, ativar, clicar):
        cliques = []

        class Info:
            control_type = "ListItem"

        class Controle:
            element_info = Info()

            def __init__(self, texto):
                self.texto = texto

            def window_text(self):
                return self.texto

            def parent(self):
                return self

            def click_input(self):
                cliques.append(self.texto)

        class Botao(Controle):
            def exists(self, timeout):
                return True

            def is_enabled(self):
                return True

        class Janela:
            certificado = Controle("EMPRESA TESTE:12345678000190")
            servidor = Controle(PORTAL_HOST)
            botao = Botao("OK")

            def window_text(self):
                return "Segurança do Windows"

            def descendants(self):
                return [self.servidor, self.certificado]

            def child_window(self, title, control_type):
                return self.botao

            def set_focus(self):
                pass

            def type_keys(self, valor, pause):
                cliques.append(valor)

            def wait_not(self, estado, timeout):
                return True

        class DesktopFalso:
            def windows(self, visible_only):
                return [Janela()]

        confirmou = _confirmar_dialogo_certificado(
            "EMPRESA TESTE:12345678000190",
            threading.Event(),
            timeout=1,
            desktop_factory=DesktopFalso,
        )
        self.assertTrue(confirmou)
        ativar.assert_called_once()
        clicar.assert_called_once()
        self.assertEqual(["EMPRESA TESTE:12345678000190"], cliques)

    @patch("main.PoliticaCertificadoNavegador", side_effect=PermissionError(5, "negado"))
    def test_politica_bloqueada_permite_selecao_manual(self, _politica):
        politica, aviso = _configurar_politica_certificado("chrome", "EMPRESA")
        self.assertIsNone(politica)
        self.assertIn("manualmente", aviso)

    def test_powershell_recebe_argumento_sem_executa_lo(self):
        resultado = _powershell("Write-Output ('valor=' + $args[0])", "ABC123")
        self.assertEqual("valor=ABC123", resultado)

    def test_indexa_pelo_cnpj_no_nome(self):
        with tempfile.TemporaryDirectory() as diretorio:
            raiz = Path(diretorio)
            certificado = raiz / "EMPRESA_12345678000190.pfx"
            certificado.touch()
            self.assertEqual(certificado, indexar_certificados(raiz)["12345678000190"])

    def test_agrupa_pelo_cnpj_emitente_quando_certificado_corresponde(self):
        nota = validar_chave(montar_chave("12345678000190"))
        certificados = {"12345678000190": Path("empresa.pfx")}
        agrupadas = agrupar_solicitacoes([Solicitacao(nota, None)], certificados)
        self.assertEqual([nota], agrupadas["12345678000190"])


class XmlTests(unittest.TestCase):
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

    @patch("main._confirmar_dialogo_certificado", return_value=False)
    def test_cliente_controla_pagina_e_valida_download(self, _confirmador):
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

                def input(self, valor, clear=False):
                    eventos.append(("input", self.nome, valor, clear))

                def click(self):
                    eventos.append(("click", self.nome))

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
            cliente._common_name = "EMPRESA"
            cliente.avisos = []
            cliente.page = PaginaFalsa()
            self.assertEqual(xml, cliente.baixar(validar_chave(chave)))
            _confirmador.assert_not_called()

        self.assertIn(("input", "chave", chave, True), eventos)
        self.assertIn(("click", "consultar"), eventos)
        self.assertIn(("click", "exportar"), eventos)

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
