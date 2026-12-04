import subprocess
import unittest
from unittest.mock import MagicMock, call, patch

from certificado_linux import confirmar, confirmar_com_teclado


class CertificadoLinuxTests(unittest.TestCase):
    def test_seleciona_celula_do_unico_certificado_svrs(self):
        class No:
            def __init__(self, nome="", tipo="", filhos=(), pid=0):
                self.nome, self.tipo, self.filhos, self.pid = nome, tipo, filhos, pid

            def get_name(self):
                return self.nome

            def get_role_name(self):
                return self.tipo

            def get_process_id(self):
                return self.pid

            def get_child_count(self):
                return len(self.filhos)

            def get_child_at_index(self, indice):
                return self.filhos[indice]

        cabecalho = No("Certificado", "table cell")
        certificado = No("Certificado A1", "table cell")
        linhas = [No(tipo="table row", filhos=[cabecalho]),
                  No(tipo="table row", filhos=[certificado])]
        dialogo = No("Escolher certificado", "dialog", [
            No("dfe-portal.svrs.rs.gov.br"), *linhas, No("OK", "button")
        ])
        app = No("Chromium", filhos=[dialogo], pid=42)
        desktop = No(filhos=[app])
        atspi = MagicMock()
        atspi.get_desktop.return_value = desktop
        with patch("certificado_linux.confirmar_com_teclado", return_value=True) as teclado:
            self.assertTrue(confirmar(42, atspi)["confirmou"])
        teclado.assert_called_once_with(42, [linhas[1], certificado])

    def test_envia_tres_tabs_apenas_na_janela_do_chromium(self):
        celula = MagicMock()
        celula.get_role_name.return_value = "table cell"
        celula.get_component_iface.return_value.grab_focus.return_value = True
        resultados = [
            subprocess.CompletedProcess([], 0, stdout="123\n"),
            subprocess.CompletedProcess([], 0),
            subprocess.CompletedProcess([], 0, stdout="123\n"),
            subprocess.CompletedProcess([], 0),
        ]
        with patch("certificado_linux.shutil.which", return_value="/usr/bin/xdotool"), patch(
            "certificado_linux.subprocess.run", side_effect=resultados
        ) as executar:
            self.assertTrue(confirmar_com_teclado(42, [celula]))

        self.assertEqual(
            call(["/usr/bin/xdotool", "key", "--clearmodifiers", "--delay", "150",
                  "Tab", "Tab", "Tab", "Return"], check=True, timeout=5),
            executar.call_args_list[-1],
        )

    def test_nao_envia_teclas_se_foco_mudou(self):
        celula = MagicMock()
        celula.get_role_name.return_value = "table cell"
        celula.get_component_iface.return_value.grab_focus.return_value = True
        resultados = [
            subprocess.CompletedProcess([], 0, stdout="123\n"),
            subprocess.CompletedProcess([], 0),
            subprocess.CompletedProcess([], 0, stdout="999\n"),
        ]
        with patch("certificado_linux.shutil.which", return_value="/usr/bin/xdotool"), patch(
            "certificado_linux.subprocess.run", side_effect=resultados
        ) as executar:
            self.assertFalse(confirmar_com_teclado(42, [celula]))

        self.assertEqual(3, executar.call_count)


if __name__ == "__main__":
    unittest.main()
