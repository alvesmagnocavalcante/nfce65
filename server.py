from __future__ import annotations

import socket
import tempfile
import threading
import uuid
import webbrowser
import zipfile
from collections import deque
from contextlib import asynccontextmanager
from dataclasses import dataclass, field
from pathlib import Path

import uvicorn
from fastapi import FastAPI, File, HTTPException, UploadFile
from fastapi.responses import FileResponse
from fastapi.staticfiles import StaticFiles
from pydantic import BaseModel, Field

from main import (
    BloqueioIpError,
    ClienteSvrs,
    DownloadError,
    InfoCertificado,
    Nota,
    agrupar_solicitacoes,
    carregar_chaves,
    indexar_certificados,
    listar_certificados_windows,
    resolver_certificados,
    salvar_atomico,
)


BASE_DIR = Path(__file__).resolve().parent
STATIC_DIR = BASE_DIR / "static"
MAX_PLANILHA_BYTES = 20 * 1024 * 1024
MAX_CERTIFICADO_BYTES = 2 * 1024 * 1024


@dataclass
class Job:
    id: str
    temporario: tempfile.TemporaryDirectory[str]
    raiz: Path
    notas: list[Nota]
    invalidas: list[str]
    status: str = "ready"
    concluidas: int = 0
    falhas: int = 0
    atual: str | None = None
    zip_path: Path | None = None
    logs: deque[dict[str, str]] = field(default_factory=lambda: deque(maxlen=100))
    cancelar: threading.Event = field(default_factory=threading.Event)
    lock: threading.RLock = field(default_factory=threading.RLock)

    @property
    def total(self) -> int:
        return len(self.notas)

    def log(self, nivel: str, mensagem: str) -> None:
        with self.lock:
            self.logs.append({"nivel": nivel, "mensagem": mensagem})

    def cleanup(self) -> None:
        self.cancelar.set()
        self.temporario.cleanup()


class StartRequest(BaseModel):
    intervalo: float = Field(default=15.0, ge=5, le=300)
    tentativas: int = Field(default=3, ge=1, le=10)


jobs: dict[str, Job] = {}
jobs_lock = threading.RLock()


@asynccontextmanager
async def lifespan(_: FastAPI):
    yield
    with jobs_lock:
        ativos = list(jobs.values())
        jobs.clear()
    for job in ativos:
        job.cleanup()


app = FastAPI(title="NFC-e SVRS", docs_url=None, redoc_url=None, lifespan=lifespan)
app.mount("/assets", StaticFiles(directory=STATIC_DIR), name="assets")


def _nome_seguro(nome: str) -> str:
    return Path(nome).name.replace("\x00", "")


async def _salvar_upload(upload: UploadFile, destino: Path, limite: int) -> None:
    conteudo = await upload.read(limite + 1)
    if not conteudo:
        raise HTTPException(400, f"Arquivo vazio: {upload.filename}")
    if len(conteudo) > limite:
        raise HTTPException(413, f"Arquivo excede o limite permitido: {upload.filename}")
    destino.write_bytes(conteudo)


def _obter_job(job_id: str) -> Job:
    with jobs_lock:
        job = jobs.get(job_id)
    if job is None:
        raise HTTPException(404, "Processamento não encontrado ou expirado")
    return job


def _resumo_job(job: Job) -> dict:
    with job.lock:
        return {
            "id": job.id,
            "status": job.status,
            "total": job.total,
            "concluidas": job.concluidas,
            "falhas": job.falhas,
            "atual": job.atual,
            "logs": list(job.logs),
            "download_disponivel": bool(job.zip_path and job.zip_path.is_file()),
        }


@app.get("/", include_in_schema=False)
def index() -> FileResponse:
    return FileResponse(STATIC_DIR / "index.html")


@app.post("/api/analisar")
async def analisar(planilha: UploadFile = File(...)) -> dict:
    extensao = Path(planilha.filename or "").suffix.lower()
    if extensao not in {".xlsx", ".csv", ".txt"}:
        raise HTTPException(400, "A planilha deve ser XLSX, CSV ou TXT")

    temporario = tempfile.TemporaryDirectory(prefix="nfce-web-")
    raiz = Path(temporario.name)
    try:
        caminho_planilha = raiz / f"planilha{extensao}"
        await _salvar_upload(planilha, caminho_planilha, MAX_PLANILHA_BYTES)
        solicitacoes, invalidas = carregar_chaves(caminho_planilha)
        notas = [s.nota for s in solicitacoes]
        if not notas:
            raise ValueError("Nenhuma chave válida de NFC-e encontrada na planilha")

        job_id = uuid.uuid4().hex
        job = Job(
            id=job_id,
            temporario=temporario,
            raiz=raiz,
            notas=notas,
            invalidas=invalidas,
        )
        job.log("info", f"Planilha carregada: {job.total} chave(s) encontrada(s).")
        with jobs_lock:
            jobs[job_id] = job
        return _resumo_job(job)
    except HTTPException:
        temporario.cleanup()
        raise
    except (OSError, ValueError) as exc:
        temporario.cleanup()
        raise HTTPException(400, str(exc)) from exc


@app.post("/api/jobs/{job_id}/iniciar", status_code=202)
def iniciar(job_id: str, request: StartRequest) -> dict:
    job = _obter_job(job_id)
    with job.lock:
        if job.status == "running":
            raise HTTPException(409, "O processamento já está em execução")
        job.status = "running"
        job.concluidas = 0
        job.falhas = 0
        job.atual = None
        job.zip_path = None
        job.logs.clear()
        job.cancelar.clear()

    thread = threading.Thread(
        target=_executar_job,
        args=(job, request.intervalo, request.tentativas),
        daemon=True,
        name=f"nfce-{job.id[:8]}",
    )
    thread.start()
    return _resumo_job(job)


def _executar_job(job: Job, intervalo: float, tentativas: int) -> None:
    pasta_saida = job.raiz / "xml"
    pasta_saida.mkdir(exist_ok=True)
    bloqueado_por_ip = False
    cliente = None
    avisos_registrados = 0
    try:
        job.log("info", "Iniciando processamento com o certificado local.")
        cliente = ClienteSvrs(
            diretorio_download=job.raiz / "downloads",
            timeout=60,
            tentativas=tentativas,
            reiniciar_navegador=False,
        )
        job.log("info", "Chrome mantido aberto; cada consulta usa uma nova aba. Confirme o certificado na primeira consulta, se solicitado.")
        for aviso in cliente.avisos:
            job.log("info", aviso)
        avisos_registrados = len(cliente.avisos)
        for indice, nota in enumerate(job.notas):
            if job.cancelar.is_set():
                break
            with job.lock:
                job.atual = nota.chave
            try:
                job.log("info", f"{nota.chave}: consultando no portal")
                conteudo = cliente.baixar(nota)
                salvar_atomico(pasta_saida / f"{nota.chave}-procNFe.xml", conteudo)
                with job.lock:
                    job.concluidas += 1
                job.log("sucesso", f"{nota.chave}: XML validado e salvo")
            except BloqueioIpError as exc:
                restantes = len(job.notas) - indice
                with job.lock:
                    job.falhas += restantes
                job.log("erro", f"{nota.chave}: {exc}")
                job.log(
                    "info",
                    f"{restantes} chave(s) não processada(s) devido ao bloqueio do portal.",
                )
                bloqueado_por_ip = True
                break
            except DownloadError as exc:
                with job.lock:
                    job.falhas += 1
                job.log("erro", f"{nota.chave}: {exc}")
            if job.cancelar.wait(intervalo):
                break
    except (ValueError, DownloadError) as exc:
        with job.lock:
            job.falhas += len(job.notas)
        job.log("erro", f"Navegador: {exc}")
    except Exception as exc:
        job.log("erro", f"Erro inesperado: {exc}")
        with job.lock:
            job.atual = None
            job.status = "failed"
    finally:
        if cliente is not None:
            cliente.close()
            for aviso in cliente.avisos[avisos_registrados:]:
                job.log("info", aviso)

    if bloqueado_por_ip:
        with job.lock:
            job.falhas = job.total - job.concluidas
    arquivos = sorted(pasta_saida.glob("*.xml"))
    if arquivos:
        zip_path = job.raiz / "xmls_nfce.zip"
        with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as arquivo_zip:
            for arquivo in arquivos:
                arquivo_zip.write(arquivo, arquivo.name)
        with job.lock:
            job.zip_path = zip_path
    with job.lock:
        job.atual = None
        if job.cancelar.is_set():
            job.status = "cancelled"
        elif bloqueado_por_ip:
            job.status = "failed"
        elif job.status != "failed":
            job.status = "completed"


@app.get("/api/jobs/{job_id}")
def consultar(job_id: str) -> dict:
    return _resumo_job(_obter_job(job_id))


@app.post("/api/jobs/{job_id}/cancelar")
def cancelar(job_id: str) -> dict:
    job = _obter_job(job_id)
    job.cancelar.set()
    job.log("info", "Cancelamento solicitado; aguardando a requisição atual.")
    return _resumo_job(job)


@app.get("/api/jobs/{job_id}/download")
def download(job_id: str) -> FileResponse:
    job = _obter_job(job_id)
    if not job.zip_path or not job.zip_path.is_file():
        raise HTTPException(404, "Nenhum XML disponível para download")
    return FileResponse(job.zip_path, filename="xmls_nfce.zip", media_type="application/zip")


@app.delete("/api/jobs/{job_id}", status_code=204)
def excluir(job_id: str) -> None:
    with jobs_lock:
        job = jobs.pop(job_id, None)
    if job:
        job.cleanup()


def encontrar_porta(inicial: int = 8560, tentativas: int = 20) -> int:
    for porta in range(inicial, inicial + tentativas):
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as sock:
            try:
                sock.bind(("127.0.0.1", porta))
            except OSError:
                continue
            return porta
    raise RuntimeError("nenhuma porta local disponível entre 8560 e 8579")


def main() -> None:
    porta = encontrar_porta()
    url = f"http://127.0.0.1:{porta}"
    print(f"NFC-e disponível em {url}")
    threading.Timer(0.8, webbrowser.open, args=(url,)).start()
    uvicorn.run(app, host="127.0.0.1", port=porta, log_level="warning")


if __name__ == "__main__":
    main()
