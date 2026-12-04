from __future__ import annotations

import argparse
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import time
import unicodedata
from dataclasses import dataclass
from pathlib import Path
from typing import Iterable
from xml.etree import ElementTree

from DrissionPage import Chromium, ChromiumOptions
from openpyxl import load_workbook


DOWNLOAD_URL = "https://dfe-portal.svrs.rs.gov.br/NFCESSL/DownloadXMLDFe"
PORTAL_HOST = "dfe-portal.svrs.rs.gov.br"
CHAVE_PATTERN = re.compile(r"(?<!\d)(\d{44})(?!\d)")


class DownloadError(RuntimeError):
    pass


class BloqueioIpError(DownloadError):
    pass


@dataclass(frozen=True)
class Nota:
    chave: str

    @property
    def cnpj(self) -> str:
        return self.chave[6:20]

    @property
    def modelo(self) -> str:
        return self.chave[20:22]


def calcular_dv(chave_sem_dv: str) -> int:
    peso = 2
    total = 0
    for caractere in reversed(chave_sem_dv):
        total += int(caractere) * peso
        peso = 2 if peso == 9 else peso + 1
    resto = total % 11
    return 0 if resto in (0, 1) else 11 - resto


def validar_chave(chave: str) -> Nota:
    if not re.fullmatch(r"\d{44}", chave):
        raise ValueError("a chave deve conter exatamente 44 dígitos")
    if chave[20:22] != "65":
        raise ValueError(f"modelo {chave[20:22]} não é NFC-e (modelo 65)")
    if calcular_dv(chave[:43]) != int(chave[43]):
        raise ValueError("dígito verificador inválido")
    return Nota(chave)


def normalizar_cabecalho(valor: object) -> str:
    texto = unicodedata.normalize("NFKD", str(valor or ""))
    return " ".join(
        "".join(caractere for caractere in texto if not unicodedata.combining(caractere))
        .casefold()
        .split()
    )


def carregar_chaves_texto(arquivo: Path) -> tuple[list[Nota], list[str]]:
    chaves = CHAVE_PATTERN.findall(arquivo.read_text(encoding="utf-8-sig"))
    if not chaves:
        raise ValueError(f"nenhuma chave de 44 dígitos encontrada em {arquivo}")

    notas: list[Nota] = []
    erros: list[str] = []
    vistas: set[str] = set()
    for chave in chaves:
        if chave in vistas:
            continue
        vistas.add(chave)
        try:
            notas.append(validar_chave(chave))
        except ValueError as exc:
            erros.append(f"{chave}: {exc}")
    return notas, erros


def carregar_chaves_xlsx(arquivo: Path) -> tuple[list[Nota], list[str]]:
    workbook = load_workbook(arquivo, read_only=True, data_only=True)
    notas: list[Nota] = []
    erros: list[str] = []
    vistas: set[str] = set()
    abas_com_chave = 0
    try:
        for sheet in workbook.worksheets:
            linhas = sheet.iter_rows(values_only=True)
            try:
                cabecalhos = next(linhas)
            except StopIteration:
                continue

            normalizados = [normalizar_cabecalho(valor) for valor in cabecalhos]
            try:
                indice_chave = normalizados.index("chave fiscal")
            except ValueError:
                continue
            abas_com_chave += 1

            for numero_linha, valores in enumerate(linhas, start=2):
                valor_chave = valores[indice_chave] if indice_chave < len(valores) else None
                if valor_chave is None or str(valor_chave).strip() == "":
                    continue
                chave = re.sub(r"\D", "", str(valor_chave))
                if chave in vistas:
                    continue
                vistas.add(chave)
                try:
                    notas.append(validar_chave(chave))
                except ValueError as exc:
                    erros.append(f"{sheet.title}!linha {numero_linha}: {valor_chave}: {exc}")
    finally:
        workbook.close()

    if abas_com_chave == 0:
        raise ValueError("nenhuma aba possui a coluna 'Chave fiscal' no cabeçalho da primeira linha")
    if not notas and not erros:
        raise ValueError("nenhuma chave encontrada na coluna 'Chave fiscal'")
    return notas, erros


def carregar_chaves(arquivo: Path) -> tuple[list[Nota], list[str]]:
    if arquivo.suffix.lower() == ".xlsx":
        return carregar_chaves_xlsx(arquivo)
    return carregar_chaves_texto(arquivo)


def validar_xml(conteudo: bytes, chave: str) -> None:
    try:
        raiz = ElementTree.fromstring(conteudo)
    except ElementTree.ParseError as exc:
        amostra = conteudo[:200].decode("utf-8", errors="replace").replace("\n", " ")
        raise DownloadError(f"resposta não é um XML válido: {amostra}") from exc

    tags = {elemento.tag.rsplit("}", 1)[-1]: elemento for elemento in raiz.iter()}
    if "NFe" not in tags and raiz.tag.rsplit("}", 1)[-1] != "NFe":
        motivo = tags.get("xMotivo")
        detalhe = motivo.text if motivo is not None else "XML retornado não contém uma NFC-e"
        raise DownloadError(detalhe)

    chaves_xml = {
        (elemento.text or "").strip()
        for elemento in raiz.iter()
        if elemento.tag.rsplit("}", 1)[-1] == "chNFe"
    }
    ids = {
        elemento.attrib["Id"].removeprefix("NFe")
        for elemento in raiz.iter()
        if elemento.tag.rsplit("}", 1)[-1] == "infNFe" and "Id" in elemento.attrib
    }
    if chave not in chaves_xml | ids:
        raise DownloadError("a chave do XML retornado é diferente da chave solicitada")


def _localizar_navegador() -> Path:
    candidatos: list[Path] = []
    caminho_configurado = os.environ.get("NFE_BROWSER_PATH")
    if caminho_configurado:
        navegador = Path(caminho_configurado).expanduser()
        if not navegador.is_file():
            raise DownloadError(f"navegador não encontrado em NFE_BROWSER_PATH: {navegador}")
        return navegador
    candidatos.extend((Path("/usr/bin/chromium"), Path("/usr/bin/chromium-browser")))
    for variavel, relativo in (
        ("PROGRAMFILES", "Chromium/Application/chrome.exe"),
        ("PROGRAMFILES(X86)", "Chromium/Application/chrome.exe"),
        ("LOCALAPPDATA", "Chromium/Application/chrome.exe"),
        ("PROGRAMFILES", "Google/Chrome/Application/chrome.exe"),
        ("PROGRAMFILES(X86)", "Google/Chrome/Application/chrome.exe"),
        ("LOCALAPPDATA", "Google/Chrome/Application/chrome.exe"),
        ("PROGRAMFILES", "Microsoft/Edge/Application/msedge.exe"),
        ("PROGRAMFILES(X86)", "Microsoft/Edge/Application/msedge.exe"),
    ):
        base = os.environ.get(variavel)
        if base:
            candidatos.append(Path(base) / relativo)
    for executavel in (
        "chromium", "chromium-browser", "google-chrome", "google-chrome-stable",
        "microsoft-edge", "chromium.exe", "chrome.exe", "msedge.exe",
    ):
        localizado = shutil.which(executavel)
        if localizado:
            candidatos.append(Path(localizado))
    for caminho in candidatos:
        if caminho.is_file():
            return caminho
    raise DownloadError(
        "Chromium, Google Chrome ou Microsoft Edge não encontrado; "
        "configure NFE_BROWSER_PATH com o caminho do executável no ambiente do servidor"
    )


class ClienteSvrs:
    PORTA_PADRAO = 9555

    def __init__(
        self,
        diretorio_download: Path,
        timeout: float = 60.0,
        tentativas: int = 3,
        reiniciar_navegador: bool = False,
    ):
        self.timeout = timeout
        self.tentativas = tentativas
        self.reiniciar_navegador = reiniciar_navegador
        self.manter_sessao = not reiniciar_navegador
        self.browser = None
        self.page = None
        self._aba_base = None
        self.renovar_aba = True
        self.avisos: list[str] = []
        self._cookies_sessao: list[dict] = []
        self._perfil = Path(tempfile.gettempdir()) / "DrissionPage" / "userData" / str(self.PORTA_PADRAO)
        try:
            self._navegador = _localizar_navegador()
            diretorio_download.mkdir(parents=True, exist_ok=True)
            self._diretorio_download = diretorio_download.resolve()
            self._abrir_navegador()
        except Exception:
            self.close()
            raise

    def _abrir_navegador(self) -> None:
        if self.browser is not None and self.page is not None:
            return

        opcoes = ChromiumOptions(read_file=False)
        opcoes.set_browser_path(str(self._navegador))
        opcoes.set_local_port(self.PORTA_PADRAO)
        opcoes.set_user_data_path(str(self._perfil))
        opcoes.set_download_path(str(self._diretorio_download))
        opcoes.set_timeouts(
            base=self.timeout, page_load=self.timeout, script=self.timeout
        )
        opcoes.set_argument("--disable-notifications")
        if sys.platform.startswith("linux"):
            opcoes.set_argument("--force-renderer-accessibility")
        try:
            self.browser = Chromium(opcoes)
        except Exception as exc:
            raise DownloadError(f"falha ao iniciar o navegador: {exc}") from exc
        self.page = self.browser.latest_tab
        self._aba_base = self.page
        self.page.set.download_path(str(self._diretorio_download))
        self.page.set.when_download_file_exists("overwrite")
        if self._cookies_sessao:
            self.page.set.cookies(self._cookies_sessao)

    def _abrir_aba_consulta(self) -> None:
        self.page = self.browser.new_tab(new_context=False)
        self.page.set.download_path(str(self._diretorio_download))
        self.page.set.when_download_file_exists("overwrite")

    def _fechar_aba_consulta(self) -> None:
        if self.page is not None and self.page is not self._aba_base:
            try:
                self.page.close()
            except Exception as exc:
                self.avisos.append(f"não foi possível fechar a aba da consulta: {exc}")
            finally:
                self.page = self._aba_base

    def _iniciar_monitor_certificado(self) -> subprocess.Popen[str] | None:
        if not sys.platform.startswith("linux"):
            return None
        pid = self.browser.process_id
        if not pid:
            self.avisos.append("PID do Chromium indisponível; confirme o certificado manualmente.")
            return None
        if not shutil.which("xdotool"):
            self.avisos.append("xdotool ausente no Webtop; confirme o certificado manualmente.")
            return None
        python = os.environ.get("NFE_CERT_PYTHON") or (
            "/usr/bin/python3" if Path("/usr/bin/python3").is_file() else sys.executable
        )
        try:
            return subprocess.Popen(
                [python, str(Path(__file__).with_name("certificado_linux.py")),
                 "--pid", str(pid), "--monitor", "--timeout", str(self.timeout + 10)],
                stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True,
            )
        except OSError as exc:
            self.avisos.append(f"Monitor do certificado não iniciou: {exc}")
            return None

    def _parar_monitor_certificado(self, monitor: subprocess.Popen[str] | None) -> None:
        if monitor is None:
            return
        if monitor.poll() is None:
            monitor.terminate()
        try:
            saida, erros = monitor.communicate(timeout=3)
        except subprocess.TimeoutExpired:
            monitor.kill()
            saida, erros = monitor.communicate()
        for linha in saida.splitlines():
            try:
                if json.loads(linha).get("confirmou"):
                    self.avisos.append("Seletor de certificado SVRS confirmado no Chromium.")
            except (ValueError, AttributeError):
                continue
        if monitor.returncode not in (0, -15):
            self.avisos.append(
                f"Monitor do certificado falhou: {erros.strip()[-300:] or monitor.returncode}"
            )

    def _fechar_navegador(self) -> None:
        if self.browser is not None:
            try:
                if self.page is not None:
                    self._cookies_sessao = [
                        cookie
                        for cookie in self.page.cookies(all_domains=True, all_info=True)
                        if cookie.get("domain", "").lstrip(".") == PORTAL_HOST
                    ]
            except Exception as exc:
                self.avisos.append(f"não foi possível preservar cookies da sessão: {exc}")
            try:
                self.browser.quit(timeout=5, force=False)
            except OSError as exc:
                self.avisos.append(f"não foi possível encerrar o navegador: {exc}")
            finally:
                self.browser = None
                self.page = None

    def close(self) -> None:
        if self.renovar_aba:
            self._fechar_aba_consulta()
        if self.manter_sessao:
            # O navegador continua aberto na porta padrão para reaproveitar a autenticação.
            self.browser = None
            self.page = None
        else:
            self._fechar_navegador()

    def _mensagem_pagina(self) -> str:
        for seletor in (
            ".validation-summary-errors",
            ".alert-danger",
            ".alert-warning",
            ".text-danger",
            "[role='alert']",
            ".field-validation-error",
        ):
            elemento = self.page.ele(f"css:{seletor}", timeout=0.2)
            if elemento:
                mensagem = " ".join(elemento.text.split())
                if mensagem:
                    return mensagem[:500]
        corpo = self.page.ele("tag:body", timeout=0.2)
        if corpo:
            mensagem = " ".join(corpo.text.split())
            if mensagem:
                return mensagem[:500]
        return f"{self.page.title or 'Portal SVRS'} (URL final: {self.page.url})"

    def _verificar_bloqueio_ip(self) -> None:
        corpo = self.page.ele("tag:body", timeout=0.2)
        texto = " ".join(corpo.text.split()) if corpo else ""
        normalizado = normalizar_cabecalho(texto)
        if "ip nao autorizado devido multiplas consultas" in normalizado:
            raise BloqueioIpError(
                "o portal bloqueou temporariamente este IP por múltiplas consultas; "
                "o lote foi interrompido para não prolongar o bloqueio"
            )

    def _baixar_uma_vez(self, nota: Nota) -> bytes:
        url_atual = self.page.url or ""
        precisa_navegar = DOWNLOAD_URL not in url_atual or not self.page.ele("#ChaveAcessoDfe", timeout=0.5)

        if precisa_navegar:
            if not self.page.get(DOWNLOAD_URL, timeout=self.timeout):
                raise DownloadError("timeout ao abrir o portal SVRS")
            if "/Erro/Forbidden" in self.page.url:
                raise DownloadError("certificado recusado pelo portal")
            self._verificar_bloqueio_ip()

        campo = self.page.ele("#ChaveAcessoDfe", timeout=self.timeout)
        if not campo:
            raise DownloadError("campo da chave não encontrado: " + self._mensagem_pagina())
        campo.input(nota.chave, clear=True)

        # Procura o botão pelo texto; a posição no formulário fica como alternativa.
        botao_consultar = self.page.ele(
            'xpath://*[@id="frmDownloadXmlDfe"]//button[contains(normalize-space(.), "Consultar")]',
            timeout=2,
        ) or self.page.ele(
            'xpath://*[@id="frmDownloadXmlDfe"]/button[1]', timeout=self.timeout
        )
        if not botao_consultar:
            raise DownloadError("botão de consulta não encontrado")
        botao_consultar.click()
        self._verificar_bloqueio_ip()

        botao_exportar = self.page.ele("#btnExportar", timeout=self.timeout)
        if not botao_exportar:
            self._verificar_bloqueio_ip()
            raise DownloadError("consulta recusada pelo portal: " + self._mensagem_pagina())

        self.page.set.download_file_name(f"{nota.chave}-procNFe.xml")
        missao = botao_exportar.click.to_download(timeout=self.timeout)
        if not missao:
            raise DownloadError("o portal não iniciou o download do XML")
        if not self.page.wait.downloads_done(
            timeout=self.timeout, cancel_if_timeout=True
        ):
            raise DownloadError("timeout durante o download do XML")
        if missao.state != "completed" or not missao.final_path:
            raise DownloadError(f"download não concluído ({missao.state})")
        conteudo = Path(missao.final_path).read_bytes()
        validar_xml(conteudo, nota.chave)
        return conteudo

    def baixar(self, nota: Nota) -> bytes:
        reiniciar = getattr(self, "reiniciar_navegador", False)
        renovar_aba = not reiniciar and getattr(self, "renovar_aba", False)
        ultimo_erro: Exception | None = None
        for tentativa in range(1, self.tentativas + 1):
            try:
                if self.page is None and hasattr(self, "_navegador"):
                    self._abrir_navegador()
                if renovar_aba:
                    self._abrir_aba_consulta()
                monitor = self._iniciar_monitor_certificado()
                try:
                    return self._baixar_uma_vez(nota)
                finally:
                    self._parar_monitor_certificado(monitor)
            except BloqueioIpError:
                raise
            except Exception as exc:
                ultimo_erro = (
                    exc
                    if isinstance(exc, DownloadError)
                    else DownloadError(f"falha na automação do navegador: {exc}")
                )
                if tentativa < self.tentativas:
                    time.sleep(min(2 ** (tentativa - 1), 8))
            finally:
                if renovar_aba:
                    self._fechar_aba_consulta()
                if reiniciar and self.browser is not None:
                    self._fechar_navegador()
        raise DownloadError(str(ultimo_erro)) from ultimo_erro


def salvar_atomico(destino: Path, conteudo: bytes) -> None:
    temporario = destino.with_suffix(".xml.tmp")
    temporario.write_bytes(conteudo)
    temporario.replace(destino)


def executar(args: argparse.Namespace) -> int:
    notas, chaves_invalidas = carregar_chaves(args.chaves)
    args.saida.mkdir(parents=True, exist_ok=True)

    for erro in chaves_invalidas:
        print(f"[INVÁLIDA] {erro}", file=sys.stderr)

    if not notas:
        print("Nenhuma chave válida para baixar.", file=sys.stderr)
        return 1

    sucesso = 0
    falhas = len(chaves_invalidas)
    cliente = None
    avisos_registrados = 0
    with tempfile.TemporaryDirectory(
        prefix="nfce-downloads-", ignore_cleanup_errors=True
    ) as downloads:
        try:
            cliente = ClienteSvrs(
                diretorio_download=Path(downloads),
                timeout=args.timeout,
                tentativas=args.tentativas,
                reiniciar_navegador=getattr(args, "reiniciar_navegador", False),
            )
            for aviso in cliente.avisos:
                print(f"[AVISO] {aviso}", file=sys.stderr)
            avisos_registrados = len(cliente.avisos)
            for indice, nota in enumerate(notas):
                destino = args.saida / f"{nota.chave}-procNFe.xml"
                if destino.exists() and not args.sobrescrever:
                    print(f"[EXISTE] {destino.name}")
                    sucesso += 1
                    continue
                try:
                    conteudo = cliente.baixar(nota)
                    salvar_atomico(destino, conteudo)
                    print(f"[OK] {destino.name}")
                    sucesso += 1
                except BloqueioIpError as exc:
                    falhas += len(notas) - indice
                    print(f"[BLOQUEIO] {nota.chave}: {exc}", file=sys.stderr)
                    break
                except DownloadError as exc:
                    falhas += 1
                    print(f"[ERRO] {nota.chave}: {exc}", file=sys.stderr)
                if indice < len(notas) - 1:
                    time.sleep(args.intervalo)
        except (ValueError, DownloadError) as exc:
            falhas = len(chaves_invalidas) + len(notas) - sucesso
            print(f"[ERRO] {exc}", file=sys.stderr)
        finally:
            if cliente is not None:
                cliente.close()
                for aviso in cliente.avisos[avisos_registrados:]:
                    print(f"[AVISO] {aviso}", file=sys.stderr)

    print(f"Resumo: {sucesso} concluída(s), {falhas} falha(s).")
    return 0 if falhas == 0 else 1


def criar_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="Baixa XMLs de NFC-e (modelo 65) no portal SVRS usando o certificado instalado no computador."
    )
    parser.add_argument(
        "--chaves", type=Path, required=True, help="arquivo XLSX, CSV ou TXT com as chaves"
    )
    parser.add_argument("--saida", type=Path, default=Path("xml"), help="pasta de saída")
    parser.add_argument("--intervalo", type=float, default=15.0, help="segundos entre consultas")
    parser.add_argument("--timeout", type=float, default=60.0, help="timeout de leitura em segundos")
    parser.add_argument("--tentativas", type=int, default=3, help="tentativas por chave")
    parser.add_argument("--sobrescrever", action="store_true", help="substitui XMLs existentes")
    parser.add_argument(
        "--reiniciar-navegador",
        action="store_true",
        help="reinicia a janela do navegador a cada consulta",
    )
    return parser


def main(argv: Iterable[str] | None = None) -> int:
    parser = criar_parser()
    args = parser.parse_args(argv)
    if args.intervalo < 5 or args.timeout <= 0 or args.tentativas <= 0:
        parser.error("intervalo deve ser >= 5; timeout e tentativas devem ser > 0")
    if not args.chaves.is_file():
        parser.error(f"arquivo de chaves não encontrado: {args.chaves}")
    try:
        return executar(args)
    except (OSError, ValueError) as exc:
        print(f"Erro: {exc}", file=sys.stderr)
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
