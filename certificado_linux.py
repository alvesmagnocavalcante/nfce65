"""Confirma exclusivamente o seletor de certificado SVRS via acessibilidade Linux."""

import argparse
import json
import shutil
import subprocess
import time

def confirmar_com_teclado(pid, controles):
    xdotool = shutil.which("xdotool")
    if not xdotool:
        return False
    resultado = subprocess.run(
        [xdotool, "search", "--onlyvisible", "--pid", str(pid), "--class", "[Cc]hrom"],
        capture_output=True, text=True, timeout=3, check=False,
    )
    janelas = set(resultado.stdout.split())
    if resultado.returncode != 0 or not janelas:
        return False
    if len(janelas) == 1:
        janela = janelas.pop()
    else:
        ativa = subprocess.run([xdotool, "getactivewindow"], capture_output=True, text=True, check=True, timeout=3)
        janela = ativa.stdout.strip()
        if janela not in janelas:
            return False
    subprocess.run([xdotool, "windowactivate", "--sync", janela], check=True, timeout=3)
    # Parte da célula do certificado: Tab -> informações -> Cancelar -> OK.
    celula = next((c for c in controles if c.get_role_name() == "table cell"), None)
    if celula is None or not celula.get_component_iface().grab_focus():
        return False
    ativa = subprocess.run([xdotool, "getactivewindow"], capture_output=True, text=True, check=True, timeout=3)
    if ativa.stdout.strip() != janela:
        return False
    subprocess.run(
        [xdotool, "key", "--clearmodifiers", "--delay", "150", "Tab", "Tab", "Tab", "Return"],
        check=True, timeout=5,
    )
    return True


def percorrer(raiz, limite=3000):
    pendentes = [raiz]
    for _ in range(limite):
        if not pendentes:
            return
        item = pendentes.pop()
        yield item
        try:
            pendentes.extend(
                item.get_child_at_index(i)
                for i in reversed(range(item.get_child_count()))
            )
        except Exception:
            continue


def confirmar(pid, atspi, inspecionar=False):
    desktop = atspi.get_desktop(0)
    if hasattr(desktop, "clear_cache"):
        desktop.clear_cache()
    aplicativos = [desktop.get_child_at_index(i) for i in range(desktop.get_child_count())]
    resumo = []
    for app in aplicativos:
        if pid and app.get_process_id() != pid:
            continue
        if "chrom" not in app.get_name().casefold():
            continue
        resumo.append({"aplicativo": app.get_name(), "pid": app.get_process_id()})
        for item in percorrer(app):
            try:
                nome = item.get_name().casefold()
                if item.get_role_name() not in {"dialog", "alert"}:
                    continue
                if "certificate" not in nome and "certificado" not in nome:
                    continue
                controles = list(percorrer(item, limite=500))
                textos = " ".join(c.get_name() for c in controles).casefold()
                if "dfe-portal.svrs.rs.gov.br" not in textos:
                    continue
                if inspecionar:
                    resumo.append({"dialogo_svrs": True, "controles": [
                        {"tipo": c.get_role_name(), "nome": c.get_name()}
                        for c in controles
                    ]})
                    continue
                linhas = [c for c in controles if c.get_role_name() == "table row"]
                if len(linhas) != 2:
                    # Cabeçalho + um certificado; múltiplas opções exigem seleção manual.
                    resumo.append({"dialogo_svrs": True, "linhas": len(linhas)})
                    continue
                for controle in controles:
                    if controle.get_role_name() in {"button", "push button"} and controle.get_name().strip().casefold() == "ok":
                        if confirmar_com_teclado(pid, list(percorrer(linhas[1], limite=50))):
                            return {"confirmou": True}
            except Exception:
                continue
    return {"confirmou": False, "inspecao": resumo}


def main():
    import gi

    gi.require_version("Atspi", "2.0")
    from gi.repository import Atspi, GLib

    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--pid", type=int)
    parser.add_argument("--inspecionar", action="store_true")
    parser.add_argument("--timeout", type=float, default=1)
    parser.add_argument("--monitor", action="store_true", help="continua confirmando solicitações durante a navegação")
    args = parser.parse_args()
    if not args.inspecionar and not args.pid:
        parser.error("informe o PID do Chrome para confirmar o certificado")
    limite = time.monotonic() + args.timeout
    confirmacoes = 0
    contexto = GLib.MainContext.default()
    while True:
        for _ in range(100):
            if not contexto.pending():
                break
            contexto.iteration(False)
        resultado = confirmar(args.pid, Atspi, args.inspecionar)
        if resultado["confirmou"]:
            confirmacoes += 1
            resultado["confirmacoes"] = confirmacoes
            print(json.dumps(resultado, ensure_ascii=True), flush=True)
            return
        if args.inspecionar or time.monotonic() >= limite:
            if not resultado["confirmou"]:
                print(json.dumps(resultado, ensure_ascii=True), flush=True)
            return
        time.sleep(0.25)


if __name__ == "__main__":
    main()
