"""
swapidocs — busca na documentação OFICIAL da API instalada com o SolidWorks (sldworksapi.chm).

Na primeira vez extrai o CHM (≈2,5 min, ≈17 mil páginas, ≈2.900 exemplos) para
%LOCALAPPDATA%\\solidworks-mcp\\apidocs e monta um índice. Depois, buscas levam milissegundos.
Não usa a API COM: funciona mesmo com o SolidWorks ocupado. Nada sai do computador.
Ideia: swapi-pilot e ladla90077-web/solidworks-mcp; implementação própria.
"""

import glob
import html
import json
import os
import re
import shutil
import subprocess
import threading

CACHE = os.path.join(os.environ.get("LOCALAPPDATA", os.path.expanduser("~")), "solidworks-mcp", "apidocs")
HTML_DIR = os.path.join(CACHE, "sldworksapi")
INDICE = os.path.join(CACHE, "indice.json")
_LOCK = threading.Lock()
_MEM = {}

_PREF_LING = {"VB": 0, "VBNET": 1, "VB.NET": 1, "CSharp": 2, "COM": 3, "VB6": 4}
_ROTULO_LING = {"VB": "VBA", "VBNET": "VB.NET", "VB.NET": "VB.NET", "CSharp": "C#", "COM": "C++", "VB6": "VB6"}


def _limpo(raw, preservar_linhas=False):
    t = re.sub(r"(?is)<(script|style|head).*?</\1>", " ", raw)
    if preservar_linhas:
        t = re.sub(r"(?i)<br\s*/?>|</p>|</div>|</tr>|</pre>", "\n", t)
    t = re.sub(r"<[^>]+>", " " if not preservar_linhas else "", t)
    t = html.unescape(t).replace("\xa0", " ").replace("\ufeff", "")
    if preservar_linhas:
        t = re.sub(r"[ \t]+\n", "\n", t)
        t = re.sub(r"\n{3,}", "\n\n", t)
        return t.strip()
    return re.sub(r"\s+", " ", t).strip()


def preparar(pasta_sw):
    """Extrai o CHM (uma vez) e monta o índice. Devolve o resumo."""
    with _LOCK:
        if os.path.exists(INDICE):
            return {"pronto": True, "cache": CACHE}
        chm = os.path.join(pasta_sw, "api", "sldworksapi.chm")
        if not os.path.exists(chm):
            raise RuntimeError(f"Documentação não encontrada: {chm}")
        os.makedirs(HTML_DIR, exist_ok=True)
        if len(os.listdir(HTML_DIR)) < 10000:
            subprocess.run(["hh.exe", "-decompile", HTML_DIR, chm], timeout=900,
                           stdin=subprocess.DEVNULL)
        paginas = []
        for f in os.listdir(HTML_DIR):
            if not f.lower().endswith((".htm", ".html")):
                continue
            try:
                with open(os.path.join(HTML_DIR, f), encoding="utf-8", errors="ignore") as fh:
                    cab = fh.read(3000)
                m = re.search(r"(?is)<title>(.*?)</title>", cab)
                titulo = html.unescape(m.group(1)).strip() if m else f
            except Exception:
                titulo = f
            paginas.append([f, titulo])
        with open(INDICE, "w", encoding="utf-8") as fh:
            json.dump(paginas, fh, ensure_ascii=False)
        return {"pronto": True, "cache": CACHE, "paginas": len(paginas)}


def _indice():
    if "indice" not in _MEM:
        if not os.path.exists(INDICE):
            raise RuntimeError("Documentação ainda não preparada: chame api_lookup uma vez "
                               "(a primeira extração leva ~2,5 min).")
        with open(INDICE, encoding="utf-8") as fh:
            _MEM["indice"] = json.load(fh)
    return _MEM["indice"]


def _membro(arquivo):
    """'SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IFeatureManager~HoleWizard5.html'
    -> ('IFeatureManager', 'HoleWizard5')."""
    if "~" not in arquivo:
        return None, None
    partes = os.path.splitext(arquivo)[0].split("~")
    interface = partes[1].split(".")[-1] if len(partes) > 1 else None
    membro = partes[2] if len(partes) > 2 else None
    return interface, membro


def buscar(consulta, n=12, so_exemplos=False):
    """Busca páginas por nome de método/interface/palavras. Devolve [{arquivo, titulo, tipo}]."""
    termos = [t for t in re.split(r"[\s.:~/]+", consulta.strip().lower()) if t]
    if not termos:
        return []
    res = []
    for arq, tit in _indice():
        eh_ex = "_Example_" in arq
        if so_exemplos and not eh_ex:
            continue
        alvo = (arq + " " + tit).lower()
        if not all(t in alvo for t in termos):
            continue
        interface, membro = _membro(arq)
        score = 0
        if membro and membro.lower() == termos[-1]:
            score += 50
            if len(termos) > 1 and interface and interface.lower() == termos[0]:
                score += 50
        if interface and interface.lower() in termos and not membro:
            score += 30
        if eh_ex:
            ling = arq.rsplit("_", 1)[-1].split(".")[0]
            score += 5 - _PREF_LING.get(ling, 5)
            tipo = f"exemplo {_ROTULO_LING.get(ling, ling)}"
        elif membro:
            tipo = "membro"
        elif interface:
            tipo = "interface"
        else:
            tipo = "tópico"
        score -= len(tit) / 200
        res.append((score, {"arquivo": arq, "titulo": tit, "tipo": tipo}))
    res.sort(key=lambda x: -x[0])
    return [r for _, r in res[:n]]


def pagina(arquivo, max_chars=7000):
    """Texto de uma página de método/propriedade: descrição, sintaxe VB, parâmetros,
    retorno, observações e exemplos relacionados."""
    caminho = os.path.join(HTML_DIR, os.path.basename(arquivo))
    if not os.path.exists(caminho):
        raise RuntimeError(f"Página não encontrada: {arquivo}")
    with open(caminho, encoding="utf-8", errors="ignore") as fh:
        raw = fh.read()
    exemplos = sorted(set(l for l in re.findall(r'href="([^"#]+_Example_[^"#]+)"', raw)))
    if "_Example_" in arquivo:
        txt = _limpo(raw, preservar_linhas=True)
        i = txt.find("SOLIDWORKS API Help")
        txt = txt[i + len("SOLIDWORKS API Help"):].strip() if i >= 0 else txt
        return {"arquivo": arquivo, "texto": txt[:max_chars * 2],
                "truncado": len(txt) > max_chars * 2}
    def secao(ident):
        m = re.search(rf'<div id="{ident}"[^>]*>', raw)
        if not m:
            return ""
        fim = re.search(r'<h1 class="heading"|<div id="\w+Section"', raw[m.end():])
        return raw[m.end(): m.end() + fim.start()] if fim else raw[m.end():]

    out = {"arquivo": arquivo}
    m = re.search(r'<div id="\w+Section"', raw)
    desc = _limpo(raw[: m.start()] if m else raw[:4000])
    desc = re.sub(r"^.*?Send comments on this topic\.", "", desc).strip()
    out["descricao"] = re.sub(r"See Also.*$", "", desc).replace("Collapse All Expand All", "").strip()[-1200:]
    sint = secao("syntaxSection")
    if sint:
        partes = re.split(r"<h4[^>]*>\s*", sint)
        cab = _limpo(partes[0], preservar_linhas=True)
        vb = re.search(r"Visual Basic \(Declaration\)(.*?)(?:Visual Basic \(Usage\)|C#|$)", cab, re.S)
        if vb:
            out["sintaxe_vb"] = vb.group(1).strip()[:1500]
        for p in partes[1:]:
            txt = _limpo(p)
            if txt.startswith("Parameters"):
                out["parametros"] = txt[len("Parameters"):].strip()[:3500]
            elif txt.startswith("Return Value"):
                out["retorno"] = txt[len("Return Value"):].strip()[:800]
            elif txt.startswith("Property Value"):
                out["valor_propriedade"] = txt[len("Property Value"):].strip()[:800]
    for ident, chave, lim in (("remarksSection", "observacoes", 3500), ("exampleSection", "exemplo", 1500),
                              ("availabilitySection", "disponibilidade", 200)):
        t = _limpo(secao(ident))
        if t:
            out[chave] = t[:lim]
    out["exemplos"] = exemplos[:15]
    return out


def consultar(consulta, pasta_sw=None, n=12):
    """Consulta inteligente: se houver página exata do membro, devolve a página;
    senão, lista resultados. Exemplos: 'IFeatureManager.HoleWizard5', 'FeatureCut4',
    'linear pattern example', 'Hole_Wizard_Example_VB.htm'."""
    if pasta_sw and not os.path.exists(INDICE):
        preparar(pasta_sw)
    c = consulta.strip()
    if c.lower().endswith((".htm", ".html")):
        return pagina(c)
    achados = buscar(c, n=n)
    if achados and achados[0]["tipo"] == "membro":
        interface, membro = _membro(achados[0]["arquivo"])
        termos = [t for t in re.split(r"[\s.:~/]+", c.lower()) if t]
        if membro and membro.lower() == termos[-1]:
            p = pagina(achados[0]["arquivo"])
            outros = [a for a in achados[1:] if a["tipo"] == "membro"][:6]
            if outros:
                p["outros_resultados"] = outros
            return p
    return {"resultados": achados,
            "dica": "Peça a página com o nome exato (ex.: 'IFeatureManager.FeatureCut4') ou o arquivo .htm."}


def limpar_cache():
    shutil.rmtree(CACHE, ignore_errors=True)
    _MEM.clear()
