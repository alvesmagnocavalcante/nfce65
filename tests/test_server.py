import io
import tempfile
import time
import unittest
from pathlib import Path
from unittest.mock import MagicMock, patch

from fastapi.testclient import TestClient
from openpyxl import Workbook

import server
from main import DownloadError, calcular_dv, validar_chave
from server import Job, _executar_job, app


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


def montar_xml(chave: str) -> bytes:
    return f'<NFe><infNFe Id="NFe{chave}" /></NFe>'.encode()


def criar_job(chaves: list[str]) -> Job:
    temporario = tempfile.TemporaryDirectory(prefix="nfce-teste-")
    return Job(
        id="teste",
        temporario=temporario,
        raiz=Path(temporario.name),
        notas=[validar_chave(chave) for chave in chaves],
        invalidas=[],
        status="running",
    )


class ServerTests(unittest.TestCase):
    def enviar_planilha(self, client: TestClient) -> dict:
        resposta = client.post(
            "/api/analisar",
            files=[
                (
                    "planilha",
                    ("ausentes.xlsx", montar_planilha(montar_chave("12345678000190")), "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"),
                ),
            ],
        )
        self.assertEqual(200, resposta.status_code, resposta.text)
        return resposta.json()

    def test_analisa_planilha_e_inicia_job(self):
        with patch("server._executar_job") as mock_exec:
            with TestClient(app) as client:
                dados = self.enviar_planilha(client)
                self.assertEqual(1, dados["total"])

                res_iniciar = client.post(
                    f"/api/jobs/{dados['id']}/iniciar",
                    json={"intervalo": 15.0, "tentativas": 1},
                )
                self.assertEqual(202, res_iniciar.status_code, res_iniciar.text)
                self.assertTrue(mock_exec.called)
                self.assertEqual(204, client.delete(f"/api/jobs/{dados['id']}").status_code)

    def test_recusa_segundo_job_simultaneo(self):
        with patch("server._executar_job"):
            with TestClient(app) as client:
                primeiro = self.enviar_planilha(client)
                segundo = self.enviar_planilha(client)
                corpo = {"intervalo": 15.0, "tentativas": 1}
                self.assertEqual(202, client.post(f"/api/jobs/{primeiro['id']}/iniciar", json=corpo).status_code)
                resposta = client.post(f"/api/jobs/{segundo['id']}/iniciar", json=corpo)
                self.assertEqual(409, resposta.status_code)
                self.assertIn("Outro processamento", resposta.json()["detail"])

    def test_remove_jobs_finalizados_expirados(self):
        with TestClient(app) as client:
            antigo = self.enviar_planilha(client)
            job = server.jobs[antigo["id"]]
            job.status = "completed"
            job.atualizado_em = time.monotonic() - server.JOB_TTL_SEGUNDOS - 1
            raiz = job.raiz

            self.enviar_planilha(client)
            self.assertNotIn(antigo["id"], server.jobs)
            self.assertFalse(raiz.exists())


class ExecutarJobTests(unittest.TestCase):
    @patch("server.ClienteSvrs", side_effect=DownloadError("navegador ausente"))
    def test_falha_ao_abrir_navegador_marca_job_como_falho(self, _cliente):
        job = criar_job([montar_chave("12345678000190"), montar_chave("98765432000110")])
        try:
            _executar_job(job, intervalo=15, tentativas=1)
            self.assertEqual("failed", job.status)
            self.assertEqual(2, job.falhas)
            self.assertEqual(0, job.concluidas)
        finally:
            job.cleanup()

    @patch("server.ClienteSvrs")
    def test_espera_somente_entre_consultas(self, cliente_cls):
        chaves = [montar_chave("12345678000190"), montar_chave("98765432000110")]
        cliente_cls.return_value.avisos = []
        cliente_cls.return_value.baixar.side_effect = lambda nota: montar_xml(nota.chave)
        job = criar_job(chaves)
        job.cancelar = MagicMock()
        job.cancelar.is_set.return_value = False
        job.cancelar.wait.return_value = False
        try:
            _executar_job(job, intervalo=15, tentativas=1)
            self.assertEqual("completed", job.status)
            self.assertEqual(2, job.concluidas)
            job.cancelar.wait.assert_called_once_with(15)
            self.assertTrue(job.zip_path.is_file())
        finally:
            job.temporario.cleanup()


if __name__ == "__main__":
    unittest.main()
