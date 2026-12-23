"""Registra (ou remove) o solidworks-mcp-br no aplicativo Claude para computador.

Uso normal: pelo INSTALAR.bat e pelo DESINSTALAR.bat.
    python registrar.py                    registra e pergunta sobre a execução livre
    python registrar.py --remover          retira o registro
    python registrar.py --execucao-livre s|n --sim    sem perguntas

Só mexe na entrada "solidworks" do arquivo de configuração. Antes de gravar, faz uma cópia datada.
"""

import argparse
import datetime
import glob
import json
import os
import shutil
import sys

AQUI = os.path.dirname(os.path.abspath(__file__))
ARQ = "claude_desktop_config.json"
NOME = "solidworks"


def pastas_claude(raiz=None):
    """Pastas onde o Claude guarda a configuração (muda conforme a instalação)."""
    if raiz:
        return [raiz]
    local, roaming = os.environ.get("LOCALAPPDATA", ""), os.environ.get("APPDATA", "")
    achadas = (glob.glob(os.path.join(local, "Claude-Data", "claude_*"))
               + glob.glob(os.path.join(local, "Packages", "Claude_*", "LocalCache", "Roaming", "Claude"))
               + [os.path.join(roaming, "Claude")])
    return [p for p in achadas if os.path.isdir(p)]


def claude_aberto():
    import psutil
    for p in psutil.process_iter(["name", "exe"]):
        exe = (p.info.get("exe") or "").lower()
        if (p.info.get("name") or "").lower() == "claude.exe" and (
                "anthropicclaude" in exe or "windowsapps" in exe):
            return True
    return False


def ler(caminho):
    if not os.path.exists(caminho):
        return {}
    with open(caminho, encoding="utf-8-sig") as fh:
        texto = fh.read()
    cfg = json.loads(texto) if texto.strip() else {}
    if not isinstance(cfg, dict) or not isinstance(cfg.get("mcpServers", {}), dict):
        raise ValueError("formato inesperado")
    return cfg


def gravar(caminho, cfg):
    if os.path.exists(caminho):
        copia = f"{caminho}.{datetime.datetime.now():%Y%m%d_%H%M%S}.bak"
        shutil.copy2(caminho, copia)
        print(f"  Cópia de segurança: {copia}")
    tmp = caminho + ".tmp"
    with open(tmp, "w", encoding="utf-8") as fh:
        json.dump(cfg, fh, ensure_ascii=False, indent=2)
    os.replace(tmp, caminho)


def sim(pergunta):
    return input(pergunta + " [s/N] ").strip().lower() in ("s", "sim")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--remover", action="store_true")
    ap.add_argument("--execucao-livre", choices=("s", "n"))
    ap.add_argument("--sim", action="store_true", help="não faz perguntas")
    ap.add_argument("--pasta", help="pasta de configuração específica (para testes)")
    a = ap.parse_args()

    pastas = pastas_claude(a.pasta)
    if not pastas:
        print("Não encontrei o aplicativo do Claude neste computador.")
        print("Instale em https://claude.ai/download, abra uma vez e rode este instalador de novo.")
        return 1

    if not a.pasta:
        while claude_aberto():
            print("\nO Claude está aberto. Clique com o botão direito no ícone dele, perto do relógio,")
            print("e escolha Sair. Se você não fechar, a configuração pode se perder.")
            if a.sim:
                return 1
            input("Depois de sair, tecle Enter para continuar... ")

    # Lê tudo antes de gravar: se algum arquivo estiver com erro, nada é alterado.
    cfgs = []
    for p in pastas:
        arq = os.path.join(p, ARQ)
        try:
            cfgs.append((arq, ler(arq)))
        except (ValueError, OSError) as e:
            print(f"\nNão consegui ler este arquivo, e por isso não alterei nada:\n  {arq}\n  ({e})")
            return 1

    if a.remover:
        n = 0
        for arq, cfg in cfgs:
            if cfg.get("mcpServers", {}).pop(NOME, None) is not None:
                gravar(arq, cfg)
                n += 1
        print("Registro removido." if n else "Não havia registro para remover.")
        return 0

    servidor = os.path.join(AQUI, "server.py")
    outros = {" ".join(v.get("args") or []) for _, c in cfgs
              for v in [c.get("mcpServers", {}).get(NOME)] if isinstance(v, dict)} - {servidor}
    if outros and not a.sim:
        print("\nJá existe outra conexão com o nome 'solidworks':")
        for o in outros:
            print("  " + o)
        if not sim("Trocar por esta?"):
            print("Nada foi alterado.")
            return 1

    livre = a.execucao_livre
    if livre is None:
        if a.sim:
            livre = "n"
        else:
            print("\nEXECUÇÃO LIVRE (opcional)")
            print("Deixa o Claude escrever e rodar código Python no seu computador, com as suas permissões.")
            print("Dá acesso à API inteira do SolidWorks, mas esse código também pode mexer em arquivos.")
            print("Para as aulas iniciais, não é necessária. Na dúvida, tecle Enter.")
            livre = "s" if sim("Ligar a execução livre?") else "n"

    entrada = {"command": sys.executable, "args": [servidor],
               "env": {"SW_MCP_EXECUCAO_LIVRE": "1" if livre == "s" else "0"}}
    for arq, cfg in cfgs:
        cfg.setdefault("mcpServers", {})[NOME] = entrada
        gravar(arq, cfg)
        print(f"  Registrado em: {arq}")
    print(f"\nExecução livre: {'LIGADA' if livre == 's' else 'desligada'}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
