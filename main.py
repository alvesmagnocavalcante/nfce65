from __future__ import annotations

import argparse
import getpass
import json
import os
import re
import shutil
import subprocess
import sys
import time
import threading
import tempfile
import unicodedata
from dataclasses import dataclass
from pathlib import Path
from typing import Iterable
from xml.etree import ElementTree

from DrissionPage import Chromium, ChromiumOptions
from cryptography.hazmat.primitives import hashes
from cryptography.hazmat.primitives.serialization import pkcs12
from cryptography.x509.oid import NameOID
from openpyxl import load_workbook

if sys.platform == "win32":
    import winreg


DOWNLOAD_URL = "https://dfe-portal.svrs.rs.gov.br/NFCESSL/DownloadXMLDFe"
PORTAL_HOST = "dfe-portal.svrs.rs.gov.br"
CALIBRACAO_MOUSE = Path(__file__).resolve().parent / ".local" / "certificado_mouse.json"
CHAVE_PATTERN = re.compile(r"(?<!\d)(\d{44})(?!\d)")
CERTIFICATE_SUFFIXES = {".pfx", ".p12"}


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


@dataclass(frozen=True)
class Solicitacao:
    nota: Nota
    certificado_cnpj: str | None


@dataclass(frozen=True)
class InfoCertificado:
    cnpj: str
    nome: str
    origem: str = "arquivo"  # "arquivo" ou "windows"
    caminho: Path | None = None
    thumbprint: str | None = None
    validade: str | None = None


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


def carregar_chaves_texto(arquivo: Path) -> tuple[list[Solicitacao], list[str]]:
    linhas = arquivo.read_text(encoding="utf-8-sig").splitlines()
    if not CHAVE_PATTERN.search("\n".join(linhas)):
        raise ValueError(f"nenhuma chave de 44 dígitos encontrada em {arquivo}")

    solicitacoes: list[Solicitacao] = []
    erros: list[str] = []
    vistas: set[str] = set()
    for linha in linhas:
        for chave in CHAVE_PATTERN.findall(linha):
            if chave in vistas:
                continue
            vistas.add(chave)
            restante = linha.replace(chave, " ")
            cnpjs = re.findall(r"(?<!\d)\d{14}(?!\d)", restante)
            if len(set(cnpjs)) > 1:
                erros.append(f"{chave}: mais de um CNPJ de certificado informado na linha")
                continue
            try:
                nota = validar_chave(chave)
                solicitacoes.append(Solicitacao(nota, cnpjs[0] if cnpjs else None))
            except ValueError as exc:
                erros.append(f"{chave}: {exc}")
    return solicitacoes, erros


def carregar_chaves_xlsx(arquivo: Path) -> tuple[list[Solicitacao], list[str]]:
    workbook = load_workbook(arquivo, read_only=True, data_only=True)
    solicitacoes: list[Solicitacao] = []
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

            indice_cnpj = next(
                (
                    indice
                    for indice, cabecalho in enumerate(normalizados)
                    if cabecalho in {"cnpj certificado", "cnpj do certificado"}
                ),
                None,
            )
            for numero_linha, valores in enumerate(linhas, start=2):
                valor_chave = valores[indice_chave] if indice_chave < len(valores) else None
                if valor_chave is None or str(valor_chave).strip() == "":
                    continue
                chave = re.sub(r"\D", "", str(valor_chave))
                if chave in vistas:
                    continue
                vistas.add(chave)

                cnpj: str | None = None
                if indice_cnpj is not None and indice_cnpj < len(valores):
                    valor_cnpj = valores[indice_cnpj]
                    if valor_cnpj is not None:
                        digitos = re.sub(r"\D", "", str(valor_cnpj))
                        cnpj = digitos or None
                        if cnpj is not None and len(cnpj) != 14:
                            erros.append(
                                f"{sheet.title}!linha {numero_linha}: CNPJ do certificado inválido"
                            )
                            continue
                try:
                    solicitacoes.append(Solicitacao(validar_chave(chave), cnpj))
                except ValueError as exc:
                    erros.append(f"{sheet.title}!linha {numero_linha}: {valor_chave}: {exc}")
    finally:
        workbook.close()

    if abas_com_chave == 0:
        raise ValueError("nenhuma aba possui a coluna 'Chave fiscal' no cabeçalho da primeira linha")
    if not solicitacoes and not erros:
        raise ValueError("nenhuma chave encontrada na coluna 'Chave fiscal'")
    return solicitacoes, erros


def carregar_chaves(arquivo: Path) -> tuple[list[Solicitacao], list[str]]:
    if arquivo.suffix.lower() == ".xlsx":
        return carregar_chaves_xlsx(arquivo)
    return carregar_chaves_texto(arquivo)


def indexar_certificados(diretorio: Path) -> dict[str, Path]:
    encontrados: dict[str, Path] = {}
    conflitos: dict[str, list[Path]] = {}

    for caminho in sorted(diretorio.iterdir()):
        if not caminho.is_file() or caminho.suffix.lower() not in CERTIFICATE_SUFFIXES:
            continue
        cnpjs = re.findall(r"(?<!\d)\d{14}(?!\d)", caminho.stem)
        for cnpj in cnpjs:
            if cnpj in encontrados:
                conflitos.setdefault(cnpj, [encontrados[cnpj]]).append(caminho)
            else:
                encontrados[cnpj] = caminho

    if conflitos:
        detalhes = "; ".join(
            f"{cnpj}: {', '.join(str(p.name) for p in caminhos)}"
            for cnpj, caminhos in conflitos.items()
        )
        raise ValueError(f"mais de um certificado para o mesmo CNPJ: {detalhes}")
    if not encontrados:
        raise ValueError(
            "nenhum .pfx/.p12 encontrado; mantenha os 14 dígitos do CNPJ no nome do arquivo"
        )
    return encontrados


def listar_certificados_windows() -> dict[str, InfoCertificado]:
    certificados: dict[str, InfoCertificado] = {}
    if sys.platform != "win32":
        return certificados
    import ssl
    if not hasattr(ssl, "enum_certificates"):
        return certificados

    from cryptography import x509
    from cryptography.hazmat.primitives import hashes
    from cryptography.x509.oid import NameOID

    try:
        itens = ssl.enum_certificates("MY")
    except Exception:
        return certificados

    for cert_der, _, _ in itens:
        try:
            cert = x509.load_der_x509_certificate(cert_der)
            cn_attrs = cert.subject.get_attributes_for_oid(NameOID.COMMON_NAME)
            common_name = cn_attrs[0].value if cn_attrs else ""
            cnpjs = re.findall(r"(?<!\d)\d{14}(?!\d)", common_name)
            if not cnpjs:
                cnpjs = re.findall(r"(?<!\d)\d{14}(?!\d)", cert.subject.rfc4514_string())
            thumbprint = cert.fingerprint(hashes.SHA1()).hex().upper()
            try:
                validade = cert.not_valid_after_utc.strftime("%d/%m/%Y")
            except Exception:
                validade = None
            for cnpj in cnpjs:
                if cnpj not in certificados:
                    certificados[cnpj] = InfoCertificado(
                        cnpj=cnpj,
                        nome=common_name or cnpj,
                        origem="windows",
                        thumbprint=thumbprint,
                        validade=validade,
                    )
        except Exception:
            continue
    return certificados


def resolver_certificados(
    diretorio: Path | None = None,
    usar_windows: bool = True,
) -> dict[str, InfoCertificado]:
    resultado: dict[str, InfoCertificado] = {}
    if usar_windows:
        resultado.update(listar_certificados_windows())
    if diretorio is not None and diretorio.is_dir():
        try:
            arquivos = indexar_certificados(diretorio)
            for cnpj, caminho in arquivos.items():
                resultado[cnpj] = InfoCertificado(
                    cnpj=cnpj,
                    nome=caminho.name,
                    origem="arquivo",
                    caminho=caminho,
                )
        except ValueError:
            pass
    return resultado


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


def _carregar_pfx(certificado_pfx: Path, senha: str):
    try:
        chave, certificado, cadeia = pkcs12.load_key_and_certificates(
            certificado_pfx.read_bytes(), senha.encode()
        )
    except (ValueError, TypeError) as exc:
        raise ValueError("senha inválida ou certificado PFX/P12 corrompido") from exc
    if chave is None or certificado is None:
        raise ValueError("o arquivo não contém certificado e chave privada")
    return chave, certificado, cadeia


def _powershell(script: str, *argumentos: str, entrada: str | None = None) -> str:
    ambiente = os.environ.copy()
    for indice, argumento in enumerate(argumentos):
        ambiente[f"NFCE_AUTOMACAO_ARG_{indice}"] = argumento
    carregar_argumentos = (
        "$args=@(); for($i=0;;$i++){"
        "$v=[Environment]::GetEnvironmentVariable(('NFCE_AUTOMACAO_ARG_'+$i));"
        "if($null -eq $v){break}; $args+=$v}; "
    )
    script = (
        "$ErrorActionPreference='Stop'; "
        "[Console]::OutputEncoding=[System.Text.UTF8Encoding]::new(); "
        + carregar_argumentos
        + script
    )
    processo = subprocess.run(
        ["powershell.exe", "-NoProfile", "-NonInteractive", "-Command", script],
        input=entrada,
        text=True,
        encoding="utf-8",
        errors="replace",
        capture_output=True,
        timeout=30,
        check=False,
        env=ambiente,
    )
    if processo.returncode != 0:
        detalhe = (processo.stderr or processo.stdout).strip()
        raise DownloadError(f"falha ao acessar certificados do Windows: {detalhe[:500]}")
    return processo.stdout.strip()


class CertificadoTemporarioWindows:
    def __init__(self, arquivo: Path, senha: str):
        if sys.platform != "win32":
            raise DownloadError("a automação com certificado no navegador requer Windows")
        if "\n" in senha or "\r" in senha:
            raise ValueError("a senha do certificado contém caractere inválido")

        _, certificado, _ = _carregar_pfx(arquivo, senha)
        self.thumbprint = certificado.fingerprint(hashes.SHA1()).hex().upper()
        atributos_cn = certificado.subject.get_attributes_for_oid(NameOID.COMMON_NAME)
        self.common_name = atributos_cn[0].value if atributos_cn else ""
        self._importado = False

        estado = _powershell(
            "$c=Get-Item -LiteralPath ('Cert:\\CurrentUser\\My\\'+$args[0]) "
            "-ErrorAction SilentlyContinue; "
            "if(!$c){'ausente'}elseif($c.HasPrivateKey){'com-chave'}else{'sem-chave'}",
            self.thumbprint,
        )
        if estado == "sem-chave":
            raise DownloadError(
                "o certificado já existe no Windows, mas está sem a chave privada"
            )
        if estado == "ausente":
            saida = _powershell(
                "$p=[Console]::In.ReadLine()|ConvertTo-SecureString -AsPlainText -Force; "
                "$c=Import-PfxCertificate -FilePath $args[0] "
                "-CertStoreLocation Cert:\\CurrentUser\\My -Password $p; $c.Thumbprint",
                str(arquivo.resolve()),
                entrada=senha + "\n",
            )
            if self.thumbprint not in saida.replace(" ", "").upper():
                _powershell(
                    "Remove-Item -LiteralPath ('Cert:\\CurrentUser\\My\\'+$args[0]) "
                    "-Force -ErrorAction SilentlyContinue",
                    self.thumbprint,
                )
                raise DownloadError("o Windows não confirmou a importação do certificado")
            self._importado = True

    def close(self) -> None:
        if self._importado:
            _powershell(
                "Remove-Item -LiteralPath ('Cert:\\CurrentUser\\My\\'+$args[0]) "
                "-Force -ErrorAction SilentlyContinue",
                self.thumbprint,
            )
            self._importado = False


def _localizar_navegador() -> tuple[Path, str]:
    candidatos: list[tuple[Path, str]] = []
    for variavel, relativo, tipo in (
        ("PROGRAMFILES", "Google/Chrome/Application/chrome.exe", "chrome"),
        ("PROGRAMFILES(X86)", "Google/Chrome/Application/chrome.exe", "chrome"),
        ("LOCALAPPDATA", "Google/Chrome/Application/chrome.exe", "chrome"),
        ("PROGRAMFILES", "Microsoft/Edge/Application/msedge.exe", "edge"),
        ("PROGRAMFILES(X86)", "Microsoft/Edge/Application/msedge.exe", "edge"),
    ):
        base = os.environ.get(variavel)
        if base:
            candidatos.append((Path(base) / relativo, tipo))
    for executavel, tipo in (("chrome.exe", "chrome"), ("msedge.exe", "edge")):
        localizado = shutil.which(executavel)
        if localizado:
            candidatos.append((Path(localizado), tipo))
    for caminho, tipo in candidatos:
        if caminho.is_file():
            return caminho, tipo
    raise DownloadError("Google Chrome ou Microsoft Edge não encontrado")


class PoliticaCertificadoNavegador:
    NOME_VALOR = "9999"

    def __init__(self, navegador: str, common_name: str):
        fornecedor = "Google\\Chrome" if navegador == "chrome" else "Microsoft\\Edge"
        self.caminho = rf"Software\Policies\{fornecedor}\AutoSelectCertificateForUrls"
        self._anterior: tuple[object, int] | None = None
        chave = winreg.CreateKeyEx(
            winreg.HKEY_CURRENT_USER,
            self.caminho,
            access=winreg.KEY_WRITE | winreg.KEY_READ,
        )
        try:
            try:
                self._anterior = winreg.QueryValueEx(chave, self.NOME_VALOR)
            except FileNotFoundError:
                pass
            filtro = {"pattern": "https://dfe-portal.svrs.rs.gov.br/*", "filter": {}}
            if common_name:
                filtro["filter"] = {"SUBJECT": {"CN": common_name}}
            winreg.SetValueEx(
                chave, self.NOME_VALOR, 0, winreg.REG_SZ, json.dumps(filtro)
            )
        finally:
            winreg.CloseKey(chave)

    def close(self) -> None:
        chave = winreg.OpenKey(
            winreg.HKEY_CURRENT_USER, self.caminho, access=winreg.KEY_WRITE
        )
        try:
            if self._anterior is None:
                try:
                    winreg.DeleteValue(chave, self.NOME_VALOR)
                except FileNotFoundError:
                    pass
            else:
                valor, tipo = self._anterior
                winreg.SetValueEx(chave, self.NOME_VALOR, 0, tipo, valor)
        finally:
            winreg.CloseKey(chave)


def _configurar_politica_certificado(
    navegador: str, common_name: str
) -> tuple[PoliticaCertificadoNavegador | None, str | None]:
    try:
        return PoliticaCertificadoNavegador(navegador, common_name), None
    except PermissionError:
        return (
            None,
            "O Windows bloqueou a seleção automática do certificado. "
            "Selecione o certificado manualmente quando o navegador solicitar.",
        )


def _ativar_janela_certificado(janela) -> None:
    import pyautogui
    import win32api
    import win32con
    import win32gui
    import win32process

    hwnd = janela.handle
    if win32gui.GetForegroundWindow() == hwnd:
        return
    try:
        janela.set_focus()
    except Exception:
        pass
    if win32gui.GetForegroundWindow() == hwnd:
        return
    retangulo = janela.rectangle()
    titulo = ((retangulo.left + retangulo.right) // 2, retangulo.top + 20)
    alvo = win32gui.WindowFromPoint(titulo)
    if win32gui.GetAncestor(alvo, win32con.GA_ROOT) == hwnd:
        _mover_mouse_certificado(titulo)
        pyautogui.click()
        time.sleep(0.15)
        if win32gui.GetForegroundWindow() == hwnd:
            return
    atual = win32api.GetCurrentThreadId()
    frente = win32gui.GetForegroundWindow()
    threads = {
        win32process.GetWindowThreadProcessId(hwnd)[0],
        win32process.GetWindowThreadProcessId(frente)[0] if frente else atual,
    } - {atual}
    conectadas = []
    try:
        for thread_id in threads:
            win32process.AttachThreadInput(atual, thread_id, True)
            conectadas.append(thread_id)
        win32gui.ShowWindow(hwnd, win32con.SW_RESTORE)
        win32gui.BringWindowToTop(hwnd)
        win32gui.SetForegroundWindow(hwnd)
        win32gui.SetFocus(hwnd)
        if win32gui.GetForegroundWindow() != hwnd:
            raise RuntimeError("o Windows não permitiu ativar a janela do certificado")
    finally:
        for thread_id in reversed(conectadas):
            win32process.AttachThreadInput(atual, thread_id, False)


def _mover_mouse_certificado(ponto: tuple[int, int]) -> None:
    import pyautogui

    pyautogui.moveTo(*ponto, duration=0.25)
    posicao = pyautogui.position()
    if abs(posicao.x - ponto[0]) > 2 or abs(posicao.y - ponto[1]) > 2:
        raise RuntimeError(
            "o cursor não chegou ao destino: "
            f"solicitado=({ponto[0]}, {ponto[1]}), atual=({posicao.x}, {posicao.y}). "
            "Execute diagnostico_certificado.py no mesmo terminal do servidor "
            "para verificar o desktop de entrada e as permissões"
        )


def _clicar_ok_com_mouse(janela, botao=None) -> None:
    import pyautogui
    import win32con
    import win32gui

    if win32gui.GetForegroundWindow() != janela.handle:
        raise RuntimeError("a janela do certificado não está em primeiro plano")
    if botao is not None:
        retangulo = botao.rectangle()
        ponto = (
            (retangulo.left + retangulo.right) // 2,
            (retangulo.top + retangulo.bottom) // 2,
        )
    else:
        if normalizar_cabecalho(janela.window_text()) not in {
            "seguranca do windows", "windows security"
        }:
            raise RuntimeError("layout da janela de certificado não reconhecido")
        retangulo = janela.rectangle()
        x_relativo, y_relativo = 0.275, 0.885
        if CALIBRACAO_MOUSE.is_file():
            dados = json.loads(CALIBRACAO_MOUSE.read_text(encoding="utf-8"))
            x_relativo = float(dados["x_relativo"])
            y_relativo = float(dados["y_relativo"])
            if not 0 < x_relativo < 1 or not 0 < y_relativo < 1:
                raise RuntimeError("calibração do mouse inválida; capture novamente")
            if dados["classe"] != janela.class_name():
                raise RuntimeError("a calibração corresponde a outro tipo de janela")
        ponto = (
            retangulo.left + round(retangulo.width() * x_relativo),
            retangulo.top + round(retangulo.height() * y_relativo),
        )
    alvo = win32gui.WindowFromPoint(ponto)
    if win32gui.GetAncestor(alvo, win32con.GA_ROOT) != janela.handle:
        raise RuntimeError("outro elemento está cobrindo o botão do certificado")
    _mover_mouse_certificado(ponto)
    if win32gui.GetForegroundWindow() != janela.handle:
        raise RuntimeError("a janela perdeu o foco antes do clique")
    alvo = win32gui.WindowFromPoint(ponto)
    if win32gui.GetAncestor(alvo, win32con.GA_ROOT) != janela.handle:
        raise RuntimeError("outra janela cobriu o botão antes do clique")
    pyautogui.click()


def _confirmar_dialogo_certificado(
    common_name: str,
    parar: threading.Event,
    timeout: float,
    desktop_factory=None,
    avisos: list[str] | None = None,
) -> bool:
    if sys.platform != "win32":
        return False
    import pythoncom

    pythoncom.CoInitialize()
    try:
        return _confirmar_dialogo_certificado_interno(
            common_name, parar, timeout, desktop_factory, avisos
        )
    except Exception as exc:
        if avisos is not None:
            avisos.append(f"falha no confirmador de certificado: {exc}")
        return False
    finally:
        pythoncom.CoUninitialize()


def _confirmar_dialogo_certificado_interno(
    common_name: str,
    parar: threading.Event,
    timeout: float,
    desktop_factory=None,
    avisos: list[str] | None = None,
) -> bool:
    if sys.platform != "win32":
        return False
    if desktop_factory is None:
        from pywinauto import Desktop

        desktop_factories = (
            lambda: Desktop(backend="uia"),
            lambda: Desktop(backend="win32"),
        )
    else:
        desktop_factories = (desktop_factory,)

    limite = time.monotonic() + timeout
    while not parar.is_set() and time.monotonic() < limite:
        janelas = []
        for criar_desktop in desktop_factories:
            try:
                janelas.extend(criar_desktop().windows(visible_only=True))
            except Exception:
                continue

        for janela in janelas:
            try:
                controles = janela.descendants()
                textos = [janela.window_text(), *(c.window_text() for c in controles)]
                texto_completo = " ".join(textos)
                portal_correto = PORTAL_HOST.casefold() in texto_completo.casefold()
                certificado_correto = (
                    not common_name or common_name.casefold() in texto_completo.casefold()
                )
                if not portal_correto or not certificado_correto:
                    if (
                        not controles
                        and normalizar_cabecalho(janela.window_text())
                        in {"seguranca do windows", "windows security"}
                        and janela.class_name() == "Credential Dialog Xaml Host"
                    ):
                        candidatos = {
                            j.handle for j in janelas
                            if normalizar_cabecalho(j.window_text())
                            in {"seguranca do windows", "windows security"}
                            and j.class_name() == "Credential Dialog Xaml Host"
                        }
                        if len(candidatos) == 1:
                            _ativar_janela_certificado(janela)
                            _clicar_ok_com_mouse(janela)
                            if janela.wait_not("visible", timeout=2):
                                return True
                    continue
                _ativar_janela_certificado(janela)
                if portal_correto and certificado_correto:
                    if common_name:
                        alvo = next(
                            c
                            for c in controles
                            if common_name.casefold() in c.window_text().casefold()
                        )
                        selecionavel = alvo
                        for _ in range(4):
                            if selecionavel.element_info.control_type in {
                                "ListItem",
                                "DataItem",
                            }:
                                break
                            pai = selecionavel.parent()
                            if pai == selecionavel:
                                break
                            selecionavel = pai
                        selecionavel.click_input()

                    botao = janela.child_window(title="OK", control_type="Button")
                    if botao.exists(timeout=0.2) and botao.is_enabled():
                        _clicar_ok_com_mouse(janela, botao)
                    else:
                        _clicar_ok_com_mouse(janela)
                    if janela.wait_not("visible", timeout=2):
                        return True
            except Exception as exc:
                mensagem = f"falha ao ativar/confirmar o diálogo do certificado: {exc}"
                if avisos is not None and mensagem not in avisos:
                    avisos.append(mensagem)
                continue

        parar.wait(0.2)
    if avisos is not None and not parar.is_set():
        avisos.append(
            "O confirmador não conseguiu confirmar a janela do certificado. "
            "Verifique se o servidor e o Chrome estão na mesma sessão do Windows."
        )
    return False


class ClienteSvrs:
    def __init__(
        self,
        diretorio_ou_pfx: Path | str | None = None,
        senha: str | None = None,
        diretorio_download: Path | None = None,
        timeout: float = 60.0,
        tentativas: int = 3,
        reiniciar_navegador: bool = False,
        common_name: str | None = None,
        certificado_pfx: Path | None = None,
    ):
        if diretorio_download is not None:
            caminho_dir = Path(diretorio_download)
            pfx = certificado_pfx or (Path(diretorio_ou_pfx) if diretorio_ou_pfx and Path(diretorio_ou_pfx).is_file() else None)
        elif diretorio_ou_pfx is not None:
            candidato = Path(diretorio_ou_pfx)
            if candidato.is_file():
                pfx = candidato
                caminho_dir = Path(diretorio_download or "downloads")
            else:
                pfx = certificado_pfx
                caminho_dir = candidato
        else:
            pfx = certificado_pfx
            caminho_dir = Path("downloads")

        self.timeout = timeout
        self.tentativas = tentativas
        self.reiniciar_navegador = reiniciar_navegador
        self.manter_sessao = not reiniciar_navegador
        self._certificado: CertificadoTemporarioWindows | None = None
        self._politica: PoliticaCertificadoNavegador | None = None
        self.browser = None
        self.page = None
        self._aba_base = None
        self.renovar_aba = True
        self.avisos: list[str] = []
        self._cookies_sessao: list[dict] = []
        self._perfil = Path(tempfile.gettempdir()) / "DrissionPage" / "userData" / str(self.PORTA_PADRAO)
        try:
            if pfx is not None and pfx.is_file():
                self._certificado = CertificadoTemporarioWindows(pfx, senha or "")
                self._common_name = self._certificado.common_name
            else:
                self._certificado = None
                self._common_name = common_name or ""

            navegador, tipo = _localizar_navegador()
            if self._common_name:
                self._politica, aviso = _configurar_politica_certificado(
                    tipo, self._common_name
                )
                if aviso:
                    self.avisos.append(aviso)
            caminho_dir.mkdir(parents=True, exist_ok=True)
            self._navegador = navegador
            self._diretorio_download = caminho_dir.resolve()
            self._abrir_navegador()
        except Exception:
            self.close()
            raise

    PORTA_PADRAO = 9555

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
        if getattr(self, "renovar_aba", False):
            self._fechar_aba_consulta()
        if not getattr(self, "manter_sessao", False):
            self._fechar_navegador()
        else:
            self.browser = None
            self.page = None
        if self._politica is not None:
            try:
                self._politica.close()
            except OSError as exc:
                self.avisos.append(
                    f"não foi possível restaurar a política do navegador: {exc}"
                )
            finally:
                self._politica = None
        if self._certificado is not None:
            try:
                self._certificado.close()
            except (OSError, DownloadError) as exc:
                self.avisos.append(
                    f"não foi possível remover o certificado temporário: {exc}"
                )
            finally:
                self._certificado = None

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

        botao_consultar = self.page.ele(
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
        botao_exportar.click()
        missao = self.page.wait.download_begin(timeout=self.timeout)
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
                return self._baixar_uma_vez(nota)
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


def agrupar_solicitacoes(
    solicitacoes: Iterable[Solicitacao],
    certificados: dict[str, Path],
    cnpj_padrao: str | None = None,
) -> dict[str, list[Nota]]:
    solicitacoes = list(solicitacoes)
    if cnpj_padrao is not None and not re.fullmatch(r"\d{14}", cnpj_padrao):
        raise ValueError("o CNPJ padrão deve conter exatamente 14 dígitos")
    if cnpj_padrao is None and len(certificados) == 1:
        cnpj_padrao = next(iter(certificados))

    def resolver_cnpj(solicitacao: Solicitacao) -> str | None:
        if solicitacao.certificado_cnpj:
            return solicitacao.certificado_cnpj
        if cnpj_padrao:
            return cnpj_padrao
        if solicitacao.nota.cnpj in certificados:
            return solicitacao.nota.cnpj
        return None

    sem_associacao = [s.nota.chave for s in solicitacoes if resolver_cnpj(s) is None]
    if sem_associacao:
        raise ValueError(
            "há vários certificados e chaves sem associação; use uma coluna "
            "'CNPJ certificado' ou selecione um único certificado"
        )

    por_cnpj: dict[str, list[Nota]] = {}
    for solicitacao in solicitacoes:
        cnpj = resolver_cnpj(solicitacao)
        assert cnpj is not None
        por_cnpj.setdefault(cnpj, []).append(solicitacao.nota)
    return por_cnpj


def executar(args: argparse.Namespace) -> int:
    solicitacoes, chaves_invalidas = carregar_chaves(args.chaves)
    args.saida.mkdir(parents=True, exist_ok=True)

    for erro in chaves_invalidas:
        print(f"[INVÁLIDA] {erro}", file=sys.stderr)

    notas = [s.nota for s in solicitacoes]
    if not notas:
        print("Nenhuma chave válida para baixar.", file=sys.stderr)
        return 1

    sucesso = 0
    falhas = len(chaves_invalidas)
    bloqueado_por_ip = False
    cliente = None
    avisos_registrados = 0
    try:
        cliente = ClienteSvrs(
            diretorio_download=args.saida / ".downloads",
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
                bloqueado_por_ip = True
                print(f"[BLOQUEIO] {nota.chave}: {exc}", file=sys.stderr)
                break
            except DownloadError as exc:
                falhas += 1
                print(f"[ERRO] {nota.chave}: {exc}", file=sys.stderr)
            time.sleep(args.intervalo)
    except (ValueError, DownloadError) as exc:
        falhas += len(notas)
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
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
