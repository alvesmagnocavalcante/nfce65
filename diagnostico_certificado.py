"""Inspeciona acesso ao diálogo do certificado, sem clicar ou autenticar."""

import ctypes
import argparse
import json
import os
import threading
import time

import psutil
import pythoncom
import win32gui
import win32process
from pywinauto import Desktop


def diagnosticar_desktop():
    from ctypes import wintypes

    user32 = ctypes.WinDLL("user32", use_last_error=True)
    user32.GetThreadDesktop.argtypes = [wintypes.DWORD]
    user32.GetThreadDesktop.restype = wintypes.HANDLE
    user32.OpenInputDesktop.argtypes = [wintypes.DWORD, wintypes.BOOL, wintypes.DWORD]
    user32.OpenInputDesktop.restype = wintypes.HANDLE
    user32.CloseDesktop.argtypes = [wintypes.HANDLE]
    user32.GetUserObjectInformationW.argtypes = [
        wintypes.HANDLE, ctypes.c_int, ctypes.c_void_p,
        wintypes.DWORD, ctypes.POINTER(wintypes.DWORD),
    ]

    def nome(handle):
        buffer = ctypes.create_unicode_buffer(256)
        tamanho = wintypes.DWORD()
        if not user32.GetUserObjectInformationW(handle, 2, buffer, ctypes.sizeof(buffer), ctypes.byref(tamanho)):
            return {"erro": ctypes.get_last_error()}
        return buffer.value

    thread_id = ctypes.windll.kernel32.GetCurrentThreadId()
    dados = {
        "desktop_processo": nome(user32.GetThreadDesktop(thread_id)),
        "administrador": bool(ctypes.windll.shell32.IsUserAnAdmin()),
    }
    entrada = user32.OpenInputDesktop(0, False, 1)
    if entrada:
        try:
            dados["desktop_entrada"] = nome(entrada)
        finally:
            user32.CloseDesktop(entrada)
    else:
        dados["desktop_entrada"] = {"erro": ctypes.get_last_error()}
    return dados


def capturar_mouse():
    import pyautogui
    from main import CALIBRACAO_MOUSE, normalizar_cabecalho

    print("Você tem 8 segundos para colocar o mouse no centro do OK. Não clique.", flush=True)
    for restante in range(8, 0, -1):
        print(restante, flush=True)
        time.sleep(1)
    x, y = pyautogui.position()
    hwnd = win32gui.GetAncestor(win32gui.WindowFromPoint((x, y)), 2)
    if (
        normalizar_cabecalho(win32gui.GetWindowText(hwnd))
        not in {"seguranca do windows", "windows security"}
        or win32gui.GetClassName(hwnd) != "Credential Dialog Xaml Host"
    ):
        raise RuntimeError("o cursor não está sobre a janela de certificado; tente novamente")
    esquerda, topo, direita, base = win32gui.GetWindowRect(hwnd)
    dados = {
        "x": x, "y": y,
        "x_relativo": (x - esquerda) / (direita - esquerda),
        "y_relativo": (y - topo) / (base - topo),
        "classe": win32gui.GetClassName(hwnd),
    }
    CALIBRACAO_MOUSE.parent.mkdir(parents=True, exist_ok=True)
    CALIBRACAO_MOUSE.write_text(json.dumps(dados, indent=2), encoding="utf-8")
    print(f"Capturado: X={x}, Y={y}. Calibração salva em {CALIBRACAO_MOUSE}")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--confirmar", action="store_true", help="testa a confirmação do diálogo de certificado aberto")
    parser.add_argument("--capturar-mouse", action="store_true", help="captura a posição do OK após 8 segundos, sem clicar")
    parser.add_argument("--testar-portal", action="store_true", help="testa o portal no Chrome da automação sem consultar chaves")
    args = parser.parse_args()
    if args.testar_portal:
        from main import ClienteSvrs, DOWNLOAD_URL, CALIBRACAO_MOUSE

        cliente = ClienteSvrs(diretorio_download=CALIBRACAO_MOUSE.parent / "downloads", timeout=15)
        try:
            cliente.page.get("chrome://policy", timeout=15)
            politicas = cliente.page.run_js("""
                const linhas = [];
                function visitar(root) {
                    for (const e of root.querySelectorAll('*')) {
                        if (e.tagName === 'POLICY-ROW') {
                            const t = e.shadowRoot ? e.shadowRoot.textContent : e.textContent;
                            if (/AutoSelectCertificateForUrls|PromptOnMultipleMatchingCertificates/.test(t)) linhas.push(t.trim());
                        }
                        if (e.shadowRoot) visitar(e.shadowRoot);
                    }
                }
                visitar(document);
                return linhas;
            """)
            print(json.dumps({"politicas_chrome_automacao": politicas}, ensure_ascii=True), flush=True)
            abriu = cliente.page.get(DOWNLOAD_URL, timeout=15)
            print(json.dumps({"abriu": abriu, "url": cliente.page.url,
                              "campo_chave": bool(cliente.page.ele("#ChaveAcessoDfe", timeout=1))}, ensure_ascii=True), flush=True)
        finally:
            cliente.close()
        return
    if args.capturar_mouse:
        capturar_mouse()
        return
    if args.confirmar:
        from main import _confirmar_dialogo_certificado

        avisos = []
        confirmou = _confirmar_dialogo_certificado("", threading.Event(), 10, avisos=avisos)
        print(json.dumps({"confirmou": confirmou, "avisos": avisos}, ensure_ascii=True, indent=2))
        return
    sessao = ctypes.c_ulong()
    ctypes.windll.kernel32.ProcessIdToSessionId(os.getpid(), ctypes.byref(sessao))
    resultado = {"sessao_python": sessao.value, "entrada": diagnosticar_desktop(), "navegadores": [], "desktops": {}}
    for processo in psutil.process_iter(["pid", "name"]):
        if (processo.info["name"] or "").lower() not in {"chrome.exe", "msedge.exe"}:
            continue
        numero = ctypes.c_ulong()
        ctypes.windll.kernel32.ProcessIdToSessionId(processo.pid, ctypes.byref(numero))
        resultado["navegadores"].append({"pid": processo.pid, "sessao": numero.value})

    pythoncom.CoInitialize()
    try:
        for backend in ("uia", "win32"):
            dados = {"total_janelas": 0, "dialogos": []}
            try:
                janelas = Desktop(backend=backend).windows(visible_only=True)
                dados["total_janelas"] = len(janelas)
                for janela in janelas:
                    titulo = janela.window_text().casefold()
                    if "segurança do windows" not in titulo and "windows security" not in titulo:
                        continue
                    controles = janela.descendants()
                    if not controles and backend == "win32":
                        controles = Desktop(backend="uia").window(handle=janela.handle).descendants()
                    textos = " ".join(c.window_text() for c in controles).casefold()
                    dados["dialogos"].append({
                        "hwnd": janela.handle,
                        "classe": janela.class_name(),
                        "pid": win32process.GetWindowThreadProcessId(janela.handle)[1],
                        "owner": win32gui.GetWindow(janela.handle, 4),
                        "servidor_svrs_identificado": "dfe-portal.svrs.rs.gov.br" in textos,
                        "controles": [
                            {
                                "tipo": getattr(c.element_info, "control_type", ""),
                                "classe": c.class_name(),
                                "automation_id": getattr(c.element_info, "automation_id", ""),
                                "botao_ok": c.window_text().strip().casefold() == "ok",
                            }
                            for c in controles
                        ],
                    })
            except Exception as exc:
                dados["erro"] = str(exc)
            resultado["desktops"][backend] = dados
    finally:
        pythoncom.CoUninitialize()
    print(json.dumps(resultado, ensure_ascii=True, indent=2))


if __name__ == "__main__":
    main()
