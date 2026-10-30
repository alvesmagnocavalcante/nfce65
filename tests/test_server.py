import io
import unittest

from fastapi.testclient import TestClient
from openpyxl import Workbook

from unittest.mock import patch
from main import InfoCertificado, calcular_dv
from server import app


def montar_chave(cnpj: str) -> str:
    base = "43" + "2610" + cnpj + "65" + "001" + "000000001" + "1" + "00000001"
    return base + str(calcular_dv(base))


def montar_planilha(chave: str) -> bytes:
    workbook = Workbook()
    sheet = workbook.active
    sheet.append(["Tipo", "Chave fiscal", "Status"])
    sheet.append(["Cupom (NFC-e)", chave, "Ausente"])
    buffer = io.BytesIO()
    workbook.save(buffer)
    return buffer.getvalue()


class ServerTests(unittest.TestCase):
    def test_analisa_planilha_e_inicia_job(self):
        cnpj = "12345678000190"
        with patch("server._executar_job") as mock_exec:
            with TestClient(app) as client:
                resposta = client.post(
                    "/api/analisar",
                    files=[
                        (
                            "planilha",
                            ("ausentes.xlsx", montar_planilha(montar_chave(cnpj)), "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"),
                        ),
                    ],
                )
                self.assertEqual(200, resposta.status_code, resposta.text)
                dados = resposta.json()
                self.assertEqual(1, dados["total"])

                res_iniciar = client.post(
                    f"/api/jobs/{dados['id']}/iniciar",
                    json={"intervalo": 15.0, "tentativas": 1},
                )
                self.assertEqual(202, res_iniciar.status_code, res_iniciar.text)
                self.assertTrue(mock_exec.called)
                self.assertEqual(204, client.delete(f"/api/jobs/{dados['id']}").status_code)


if __name__ == "__main__":
    unittest.main()
