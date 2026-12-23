"""
solidworks-mcp-br — servidor MCP para SolidWorks (API COM via pywin32).

Ferramentas prontas para o dia a dia + modelar (lista de passos da biblioteca swh).
run_python e run_macro só existem com a execução livre ligada (SW_MCP_EXECUCAO_LIVRE=1).

Todo o acesso COM roda em UMA thread dedicada (STA), como o SolidWorks exige.
Nada deve ser impresso em stdout fora dessa lógica: o stdout é o canal MCP.
"""

import asyncio
import contextlib
import datetime
import inspect
import io
import json
import logging
import math
import os
import sys
import tempfile
import threading
import traceback
from concurrent.futures import ThreadPoolExecutor
from functools import partial

import psutil
import pythoncom
import win32com.client
from win32com.client import VARIANT
from mcp.server.fastmcp import FastMCP, Image

BASE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, BASE)
os.chdir(BASE)  # caminhos relativos nunca vão parar em C:\Windows\system32

import swh  # noqa: E402
import swdialogs  # noqa: E402
import swapidocs  # noqa: E402
from swh import C, call, mm, deg, byref_int, byref_bool, byref_str, NOTHING  # noqa: E402

logging.basicConfig(stream=sys.stderr, level=logging.INFO,
                    format="%(asctime)s [sw-mcp] %(message)s")
log = logging.getLogger("sw-mcp")

HISTORICO = os.path.join(BASE, "historico")
TIMEOUT_PADRAO = 300  # s

DOC_PART, DOC_ASSEMBLY, DOC_DRAWING = 1, 2, 3
DOC_EXT = {".sldprt": DOC_PART, ".sldasm": DOC_ASSEMBLY, ".slddrw": DOC_DRAWING}
DOC_NAME = {DOC_PART: "Peça", DOC_ASSEMBLY: "Montagem", DOC_DRAWING: "Desenho"}
TEMPLATE_PREF = {DOC_PART: 8, DOC_ASSEMBLY: 9, DOC_DRAWING: 10}  # swDefaultTemplate*

EXECUCAO_LIVRE = os.environ.get("SW_MCP_EXECUCAO_LIVRE", "0").strip() == "1"

INSTRUCTIONS = """\
Servidor MCP conectado ao SolidWorks do usuário. Responda no idioma do usuário.

Regras de trabalho:
- Ferramentas recebem milímetros e graus.
- Para criar ou alterar geometria, use a ferramenta modelar (lista de passos). Trabalhe em etapas
  curtas e confira a caixa, o volume e os erros devolvidos antes de seguir.
- Antes de fechar um esboço, use definir_esboco. Nunca diga que um esboço está totalmente definido
  sem que a ferramenta tenha devolvido isso.
- Se faltarem medidas, material ou o que encaixa na peça, pergunte ou diga o que está supondo.
- Antes de alterar um arquivo existente, confirme com o usuário e use backup_document.
- Depois de modelar, confira com capture_view e check_rebuild.
- Planos: 'frontal', 'superior', 'direito' (funciona em qualquer idioma do SolidWorks).
  Coordenadas do esboço no plano superior: x = X do modelo, y = -Z do modelo.
  No plano direito: x = -Z do modelo, y = Y do modelo.
- Janela aberta no SolidWorks: as ferramentas avisam com DIALOGO_ABERTO. Use dialog_list, conte ao
  usuário o que a janela diz e só responda (dialog_respond) com o ok dele.
- Desenhos: verifique o 1º diedro; não coloque cotas sobre a peça nem sobre linhas de contorno;
  use corte total ou parcial para mostrar furos.
"""
if EXECUCAO_LIVRE:
    INSTRUCTIONS += """
Execução livre LIGADA (run_python e run_macro). Prefira modelar; use run_python só para o que ela não faz.
- Namespace: sw, model(), swh, C, call, mm, deg, byref_int, byref_bool, byref_str, nothing, math, json,
  os, store. Defina 'result' para devolver um valor. Resumo: print(swh.AJUDA).
- A API usa METROS e RADIANOS: use mm() e deg().
- Late binding: membro SEM argumento já vem avaliado: call(m, "FirstFeature"), nunca m.FirstFeature().
- Consulte api_lookup antes de usar um método de que não tem certeza.
"""

mcp = FastMCP("solidworks", instructions=INSTRUCTIONS)

# --------------------------------------------------------------------------
# Thread COM única + controle de ocupado/tempo-limite
# --------------------------------------------------------------------------
_EXEC = ThreadPoolExecutor(max_workers=1, initializer=pythoncom.CoInitialize,
                           thread_name_prefix="sw-com")
_SW = None
_STORE: dict = {}
_BUSY = {"desde": None, "oque": ""}
_LOCK = threading.Lock()


def _ocupado_msg():
    seg = (datetime.datetime.now() - _BUSY["desde"]).total_seconds()
    try:
        dl = swdialogs.listar()
    except Exception:
        dl = []
    if dl:
        return (f"SolidWorks esperando resposta numa janela (operação '{_BUSY['oque']}', há {seg:.0f} s): "
                f"{json.dumps(dl, ensure_ascii=False)}. Use dialog_respond.")
    return (f"SolidWorks ainda ocupado com '{_BUSY['oque']}' há {seg:.0f} s (laço longo ou janela "
            "não detectada). Verifique a tela do SolidWorks; se travou de vez, reinicie o app Claude.")


async def com(fn, *args, oque="", timeout=TIMEOUT_PADRAO, **kwargs):
    """Executa fn na thread COM, com tempo-limite. Não enfileira atrás de uma tarefa travada."""
    with _LOCK:
        if _BUSY["desde"] is not None:
            raise RuntimeError(_ocupado_msg())
        _BUSY["desde"], _BUSY["oque"] = datetime.datetime.now(), oque or fn.__name__

    def _libera(_):
        with _LOCK:
            _BUSY["desde"] = None

    loop = asyncio.get_running_loop()
    fut = _EXEC.submit(partial(fn, *args, **kwargs))
    fut.add_done_callback(_libera)
    fa = asyncio.wrap_future(fut, loop=loop)
    inicio = loop.time()
    com_dialogo = 0
    while True:
        feito, _ = await asyncio.wait({fa}, timeout=2.0)
        if feito:
            return fa.result()
        if loop.time() - inicio > timeout:
            raise RuntimeError(f"Tempo-limite de {timeout} s. A execução continua em segundo plano; "
                               + _ocupado_msg())
        try:
            dl = await asyncio.to_thread(swdialogs.listar)
        except Exception:
            dl = []
        com_dialogo = com_dialogo + 1 if dl else 0
        if com_dialogo >= 2:  # diálogo aberto há ~4 s: devolve já, sem esperar o tempo-limite
            raise RuntimeError("DIALOGO_ABERTO: o SolidWorks abriu uma janela e espera resposta. "
                               "A operação continua pendente até ela ser respondida. "
                               f"Diálogos: {json.dumps(dl, ensure_ascii=False)}. "
                               "Conte ao usuário o que a janela diz e use dialog_respond.")


def sw():
    """Conecta (ou reconecta) ao SolidWorks em execução."""
    global _SW
    if _SW is not None:
        try:
            call(_SW, "RevisionNumber")
            return _SW
        except Exception:
            _SW = None
    try:
        _SW = win32com.client.dynamic.Dispatch(
            pythoncom.GetActiveObject("SldWorks.Application").QueryInterface(pythoncom.IID_IDispatch))
    except Exception:
        _SW = win32com.client.dynamic.Dispatch("SldWorks.Application")  # abre o SolidWorks
    try:
        _SW.Visible = True
    except Exception:
        pass
    swh.init(sw, lambda: active_model(required=False))
    return _SW


def active_model(required=True):
    m = sw().ActiveDoc
    if m is None and required:
        raise RuntimeError("Nenhum documento aberto no SolidWorks.")
    return m


def doc_info(m):
    t = call(m, "GetType")
    cfg = ""
    try:
        cfg = call(call(m, "ConfigurationManager"), "ActiveConfiguration").Name
    except Exception:
        pass
    return {"titulo": call(m, "GetTitle"), "tipo": DOC_NAME.get(t, t),
            "caminho": call(m, "GetPathName") or "(não salvo)", "configuracao": cfg,
            "alterado_nao_salvo": bool(call(m, "GetSaveFlag"))}


def find_doc(nome):
    """Documento aberto pelo título ou caminho (sem diferenciar maiúsculas)."""
    alvo = nome.lower()
    for d in call(sw(), "GetDocuments") or []:
        tit = call(d, "GetTitle").lower()
        path = (call(d, "GetPathName") or "").lower()
        if alvo in (tit, path, os.path.splitext(tit)[0], os.path.basename(path)):
            return d
    raise RuntimeError(f"Documento não está aberto: {nome}")


def _props(m, cfg=""):
    cpm = m.Extension.CustomPropertyManager(cfg)
    out = {}
    for n in list(call(cpm, "GetNames") or []):
        vo, rv = byref_str(), byref_str()
        cpm.Get6(n, False, vo, rv, byref_bool(), byref_bool())
        out[n] = rv.value if vo.value == rv.value else {"expressao": vo.value, "valor": rv.value}
    return out


# --------------------------------------------------------------------------
# Documentos
# --------------------------------------------------------------------------
@mcp.tool()
async def sw_status() -> dict:
    """Verifica a conexão com o SolidWorks: versão, documento ativo e se o servidor está ocupado."""
    if _BUSY["desde"] is not None:
        return {"conectado": True, "ocupado": _ocupado_msg()}

    def _f():
        m = active_model(required=False)
        return {"conectado": True, "versao": call(sw(), "RevisionNumber"),
                "documento_ativo": doc_info(m) if m else None, "constantes": len(C)}
    return await com(_f, oque="sw_status", timeout=30)


@mcp.tool()
async def list_open_documents() -> list:
    """Lista os documentos abertos no SolidWorks."""
    def _f():
        out = []
        for d in call(sw(), "GetDocuments") or []:
            try:
                out.append(doc_info(d))
            except Exception:
                pass
        return out
    return await com(_f, oque="list_open_documents")


@mcp.tool()
async def open_document(path: str, activate: bool = True, configuracao: str = "",
                        somente_leitura: bool = False) -> dict:
    """Abre peça, montagem ou desenho pelo caminho completo (opcional: configuração, somente leitura)."""
    def _f():
        ext = os.path.splitext(path)[1].lower()
        if ext not in DOC_EXT:
            raise ValueError("Extensão deve ser .SLDPRT, .SLDASM ou .SLDDRW")
        opts = C.swOpenDocOptions_Silent | (C.swOpenDocOptions_ReadOnly if somente_leitura else 0)
        errs, warns = byref_int(), byref_int()
        m = sw().OpenDoc6(path, DOC_EXT[ext], opts, configuracao, errs, warns)
        if m is None:
            raise RuntimeError(f"Falha ao abrir (erro {errs.value}, aviso {warns.value})")
        if activate:
            sw().ActivateDoc3(call(m, "GetTitle"), False, 0, byref_int())
        return doc_info(m)
    return await com(_f, oque="open_document", timeout=600)


@mcp.tool()
async def activate_document(nome: str) -> dict:
    """Ativa um documento já aberto, pelo título (ex.: 'placa.SLDPRT') ou caminho."""
    def _f():
        d = find_doc(nome)
        sw().ActivateDoc3(call(d, "GetTitle"), False, 0, byref_int())
        return doc_info(d)
    return await com(_f, oque="activate_document")


@mcp.tool()
async def close_document(nome: str = "", salvar: bool = False,
                         descartar_alteracoes: bool = False) -> dict:
    """Fecha um documento (vazio = ativo). Com alterações não salvas, exige salvar=True ou
    descartar_alteracoes=True (confirme com o usuário antes de descartar)."""
    def _f():
        d = find_doc(nome) if nome else active_model()
        info = doc_info(d)
        if info["alterado_nao_salvo"]:
            if salvar:
                e, w = byref_int(), byref_int()
                if not d.Save3(C.swSaveAsOptions_Silent, e, w):
                    raise RuntimeError(f"Falha ao salvar (erro {e.value})")
            elif not descartar_alteracoes:
                raise RuntimeError("Documento tem alterações não salvas: use salvar=True "
                                   "ou descartar_alteracoes=True.")
        sw().CloseDoc(call(d, "GetTitle"))
        return {"fechado": info["titulo"], "salvo": bool(salvar)}
    return await com(_f, oque="close_document")


@mcp.tool()
async def new_document(doc_type: str = "peca", template: str = "") -> dict:
    """Cria documento novo. doc_type: 'peca', 'montagem' ou 'desenho'.
    template vazio = template padrão do SolidWorks (desenho: verificado/corrigido para 1º diedro)."""
    def _f():
        t = {"peca": DOC_PART, "montagem": DOC_ASSEMBLY, "desenho": DOC_DRAWING}[doc_type.lower()]
        tpl = template or call(sw(), "GetUserPreferenceStringValue", TEMPLATE_PREF[t])
        m = sw().NewDocument(tpl, 0, 0, 0)
        if m is None:
            raise RuntimeError(f"Falha ao criar documento com o template: {tpl}")
        out = {**doc_info(m), "template": tpl}
        if t == DOC_DRAWING:
            out["folhas"] = swh.checar_diedro(m, corrigir=True)
        return out
    return await com(_f, oque="new_document")


@mcp.tool()
async def save_document(path: str = "", sobrescrever: bool = False, copia: bool = False) -> dict:
    """Salva o documento ativo. Com 'path': salvar como (.SLDPRT/.SLDASM/.SLDDRW).
    Não sobrescreve arquivo existente sem sobrescrever=True. copia=True salva uma cópia e
    mantém o documento aberto apontando para o arquivo original (montagens não são redirecionadas)."""
    def _f():
        m = active_model()
        errs, warns = byref_int(), byref_int()
        if path:
            full = os.path.abspath(path)
            if os.path.exists(full) and not sobrescrever:
                raise RuntimeError(f"Já existe: {full}. Use sobrescrever=True se for intencional.")
            os.makedirs(os.path.dirname(full), exist_ok=True)
            opts = C.swSaveAsOptions_Silent | (C.swSaveAsOptions_Copy if copia else 0)
            ok = m.Extension.SaveAs(full, 0, opts, NOTHING, errs, warns)
        else:
            ok = m.Save3(C.swSaveAsOptions_Silent, errs, warns)
        return {"ok": bool(ok), "erro": errs.value, "aviso": warns.value, **doc_info(m)}
    return await com(_f, oque="save_document", timeout=600)


@mcp.tool()
async def backup_document() -> dict:
    """Copia o arquivo do documento ativo (versão salva em disco) para a subpasta .backup
    com data e hora. Use antes de alterar modelos existentes."""
    def _f():
        dst = swh.backup(active_model())
        if not dst:
            raise RuntimeError("Documento ainda não foi salvo em disco.")
        return {"backup": dst}
    return await com(_f, oque="backup_document")


# --------------------------------------------------------------------------
# Exportação
# --------------------------------------------------------------------------
def _tem_chapa(m):
    return any(call(f, "GetTypeName2") == "SheetMetal" for f in swh.features(m))


@mcp.tool()
async def export_document(formats: list[str], output_folder: str = "",
                          pastas: dict[str, str] | None = None) -> dict:
    """Exporta o documento ativo. formats: pdf, dwg, dxf, step, iges, stl, x_t, png.
    - PDF de desenho exporta todas as folhas.
    - DXF/DWG de PEÇA de chapa metálica = planificado (geometria + linhas de dobra).
    - pastas: pasta por formato, ex. {"pdf": "...\\Pdf", "dwg": "...\\Desenhos 2D"}.
    Sem pasta, usa output_folder ou a pasta do documento."""
    def _f():
        m = active_model()
        t = call(m, "GetType")
        src = call(m, "GetPathName")
        if not src and not output_folder and not pastas:
            raise RuntimeError("Documento não salvo: informe output_folder.")
        base = os.path.splitext(os.path.basename(src or call(m, "GetTitle")))[0]
        base = base.split(" - ")[0] if t == DOC_DRAWING and not src else base
        ext_map = {"pdf": ".PDF", "dwg": ".DWG", "dxf": ".DXF", "step": ".STEP",
                   "iges": ".IGS", "stl": ".STL", "x_t": ".x_t", "png": ".png"}
        results = {}
        for f in formats:
            f = f.lower().lstrip(".")
            if f == "stp":
                f = "step"
            if f not in ext_map:
                results[f] = "formato não suportado"
                continue
            folder = (pastas or {}).get(f) or output_folder or os.path.dirname(src)
            os.makedirs(folder, exist_ok=True)
            out = os.path.join(folder, base + ext_map[f])
            errs, warns = byref_int(), byref_int()
            try:
                if f in ("dxf", "dwg") and t == DOC_PART:
                    if not _tem_chapa(m):
                        results[f] = ("peça não é chapa metálica: DXF/DWG de peça só para planificado; "
                                      "para vistas, exporte o desenho (.SLDDRW)")
                        continue
                    ok = m.ExportToDWG2(out, src, C.swExportToDWG_ExportSheetMetal, True, NOTHING,
                                        False, False, 1 | 4, NOTHING)  # geometria + linhas de dobra
                else:
                    data = NOTHING
                    if f == "pdf" and t == DOC_DRAWING:
                        data = call(sw(), "GetExportFileData", C.swExportPdfData)
                        data.SetSheets(C.swExportData_ExportAllSheets, NOTHING)
                    ok = m.Extension.SaveAs(out, 0, C.swSaveAsOptions_Silent | C.swSaveAsOptions_Copy,
                                            data, errs, warns)
                results[f] = out if ok and os.path.exists(out) else f"falhou (erro {errs.value})"
            except Exception as e:
                results[f] = f"falhou: {e}"
        return results
    return await com(_f, oque="export_document", timeout=900)


def _rotular(path, pts, bb, amostras):
    """Desenha F# nas faces visíveis. Calibra a posição casando as arestas projetadas do modelo
    com as linhas escuras da imagem (correlação via FFT); cai para a silhueta se não casar."""
    import numpy as np
    from PIL import Image as PILImage, ImageDraw
    im = PILImage.open(path).convert("RGB")
    W, H = im.size
    g = np.asarray(im.convert("L"), dtype=np.float32)
    esc = (g < 140).astype(np.float32)
    d = esc.copy()
    d[1:, :] = np.maximum(d[1:, :], esc[:-1, :])
    d[:-1, :] = np.maximum(d[:-1, :], esc[1:, :])
    d2 = d.copy()
    d2[:, 1:] = np.maximum(d2[:, 1:], d[:, :-1])
    d2[:, :-1] = np.maximum(d2[:, :-1], d[:, 1:])
    calib, offx, offy, kx, ky, x_ref, y_ref = "aproximada (silhueta)", 0.0, 0.0, 1.0, 1.0, 0.0, 0.0
    a = np.array(amostras or [], dtype=np.float64)
    feito = False
    if len(a) >= 20:
        x0, y0 = a[:, 0].min(), a[:, 1].min()
        rel = np.unique(np.round(a - [x0, y0]).astype(int), axis=0)
        w, h = rel[:, 0].max() + 1, rel[:, 1].max() + 1
        if w < W and h < H:
            P = np.zeros((H, W), np.float32)
            P[rel[:, 1], rel[:, 0]] = 1
            corr = np.fft.irfft2(np.fft.rfft2(d2) * np.conj(np.fft.rfft2(P)), s=(H, W))
            corr[H - h + 1:, :] = -1
            corr[:, W - w + 1:] = -1
            dy, dx = np.unravel_index(int(np.argmax(corr)), corr.shape)
            taxa = float(corr[dy, dx]) / len(rel)
            if taxa > 0.5:
                feito = True
                offx, offy = dx - x0, dy - y0
                calib = f"arestas ({taxa:.0%} dos pontos casados)"
    if not feito:
        ys, xs = np.nonzero(esc[::2, ::2])
        if len(xs):
            sx0, sy0, sx1, sy1 = xs.min() * 2, ys.min() * 2, xs.max() * 2, ys.max() * 2
            kx = (sx1 - sx0) / max(bb[2] - bb[0], 1e-6)
            ky = (sy1 - sy0) / max(bb[3] - bb[1], 1e-6)
            x_ref, y_ref, offx, offy = bb[0], bb[1], sx0, sy0
    dr = ImageDraw.Draw(im)
    usados, tabela = [], []
    for p in sorted(pts, key=lambda q: -q["z"]):  # do fundo para a frente
        if feito:
            X, Y = p["x"] + offx, p["y"] + offy
        else:
            X, Y = offx + (p["x"] - x_ref) * kx, offy + (p["y"] - y_ref) * ky
        if not (0 <= X < W and 0 <= Y < H):
            continue
        if any(abs(X - u) < 14 and abs(Y - v) < 10 for u, v in usados):
            Y += 12
        usados.append((X, Y))
        rot = p["face"]
        tw = 7 * len(rot) + 6
        dr.ellipse([X - 3, Y - 3, X + 3, Y + 3], fill=(220, 0, 0))
        dr.rectangle([X + 4, Y - 8, X + 4 + tw, Y + 6], fill=(255, 255, 210), outline=(220, 0, 0))
        dr.text((X + 7, Y - 7), rot, fill=(150, 0, 0))
        tabela.append(p["info"])
    return im, tabela, calib


@mcp.tool()
async def capture_view(view: str = "isometrica", largura: int = 1280, rotular_faces: bool = False) -> list:
    """Imagem do modelo/desenho ativo para conferência visual.
    view: isometrica, trimetrica, dimetrica, frontal, posterior, superior, inferior, direita,
    esquerda, atual. A vista do usuário é restaurada depois da captura. largura: px (JPEG).
    rotular_faces=True (peças): numera as faces visíveis (F0, F1...) na imagem e devolve a tabela
    com tipo, área, ponto e feature de cada uma — o usuário pode dizer "faz o furo na F7"."""
    def _f():
        m = active_model()
        is_drw = call(m, "GetType") == DOC_DRAWING
        estado = None
        if view.lower() != "atual" and not is_drw:
            if view.lower() not in swh.VISTAS:
                raise ValueError(f"view deve ser uma de: {', '.join(swh.VISTAS)} ou atual")
            estado = swh.salvar_vista(m)
            swh.orientar(view.lower(), m)
        elif is_drw:
            call(m, "ViewZoomtofit2")
        out = os.path.join(tempfile.gettempdir(), "sw_mcp_view.png")
        if os.path.exists(out):
            os.remove(out)
        pts = bb = am = None
        try:
            if rotular_faces and call(m, "GetType") == DOC_PART:
                pts, bb, am = swh._pontos_tela(m)
            m.SaveAs3(out, 0, C.swSaveAsOptions_Copy)
        finally:
            if estado:
                swh.restaurar_vista(estado, m)
        if not os.path.exists(out):
            raise RuntimeError("Não foi possível gerar a imagem.")
        return out, pts, bb, am
    path, pts, bb, am = await com(_f, oque="capture_view")
    try:
        from PIL import Image as PILImage
    except ImportError:
        return [Image(path=path)]
    tabela = calib = None
    if pts is not None:
        im, tabela, calib = await asyncio.to_thread(_rotular, path, pts, bb, am)
    else:
        im = PILImage.open(path).convert("RGB")
    if im.width > largura:
        im = im.resize((largura, round(im.height * largura / im.width)), PILImage.LANCZOS)
    buf = io.BytesIO()
    im.save(buf, "JPEG", quality=85)
    saida = [Image(data=buf.getvalue(), format="jpeg")]
    if tabela is not None:
        saida.append(json.dumps({"faces_rotuladas": tabela, "calibracao": calib,
                                 "obs": "Faces voltadas para a câmera; uma face escondida atrás de outra "
                                        "também pode receber rótulo."}, ensure_ascii=False))
    return saida


# --------------------------------------------------------------------------
# Diálogos e documentação (não usam a thread COM: funcionam com o SolidWorks ocupado)
# --------------------------------------------------------------------------
@mcp.tool()
async def dialog_list() -> list:
    """Janelas de diálogo abertas no SolidWorks: título, textos, botões e caixas de marcação.
    Funciona mesmo com o SolidWorks travado esperando a resposta."""
    return await asyncio.to_thread(swdialogs.listar)


@mcp.tool()
async def dialog_respond(botao: str, dialogo_id: int | None = None,
                         marcar_caixa: str = "", marcada: bool = True) -> dict:
    """Clica num botão de um diálogo do SolidWorks (texto do botão, ex.: 'Sim', 'Não', 'OK').
    Opcional: marcar_caixa = texto de uma caixa de seleção a marcar/desmarcar antes.
    Responda só com o ok do usuário, exceto confirmações óbvias sem perda de dados."""
    def _f():
        if marcar_caixa:
            swdialogs.marcar(marcar_caixa, marcada, dialogo_id)
        return swdialogs.responder(botao, dialogo_id)
    return await asyncio.to_thread(_f)


def _pasta_sw():
    for p in psutil.process_iter(["name", "exe"]):
        if (p.info.get("name") or "").lower() == "sldworks.exe" and p.info.get("exe"):
            return os.path.dirname(p.info["exe"])
    raise RuntimeError("SolidWorks não está aberto (preciso dele só na primeira preparação da documentação).")


@mcp.tool()
async def api_lookup(consulta: str, n: int = 12) -> dict:
    """Documentação OFICIAL da API do SolidWorks instalada no PC (17 mil páginas, ~2.900 exemplos).
    consulta: 'IFeatureManager.FeatureCut4' (página do método: sintaxe, parâmetros, observações,
    exemplos), palavras ('linear pattern example'), um arquivo de exemplo ('..._Example_VB.htm')
    ou uma enumeração/constante ('swEndConditions_e', 'swEndCondBlind')."""
    c = consulta.strip()
    if c.startswith("sw") and " " not in c:
        if c in C:
            return {"constante": c, "valor": C[c]}
        if c.endswith("_e") or c in swh.ENUMS:
            return {"enumeracao": c, "membros": swh.enum(c)}

    def _f():
        pasta = None if os.path.exists(swapidocs.INDICE) else _pasta_sw()
        return swapidocs.consultar(c, pasta, n)
    return await asyncio.to_thread(_f)


# --------------------------------------------------------------------------
# Informações e verificações
# --------------------------------------------------------------------------
@mcp.tool()
async def get_model_info(include_features: bool = True) -> dict:
    """Informações do documento ativo: propriedades (valor resolvido), configurações, massa,
    caixa delimitadora, equações, features com estado/erros (peça), componentes (montagem)
    ou folhas/vistas (desenho)."""
    def _f():
        m = active_model()
        info = doc_info(m)
        t = call(m, "GetType")
        try:
            info["propriedades"] = _props(m)
        except Exception as e:
            info["propriedades"] = {"_erro": str(e)}
        if t in (DOC_PART, DOC_ASSEMBLY):
            cfgs = list(call(m, "GetConfigurationNames") or [])
            info["configuracoes"] = cfgs
            try:
                p_cfg = _props(m, info["configuracao"])
                if p_cfg:
                    info["propriedades_configuracao"] = p_cfg
            except Exception:
                pass
            try:
                mp = call(m.Extension, "CreateMassProperty")
                info["massa_kg"] = round(mp.Mass, 4)
                info["volume_cm3"] = round(mp.Volume * 1e6, 3)
                info["centro_massa_mm"] = [round(v * 1000, 2) for v in mp.CenterOfMass]
            except Exception as e:
                info["massa_erro"] = str(e)
            try:
                info["caixa_mm"] = swh.caixa(m)
            except Exception:
                pass
            try:
                eqs = swh.equacoes(m)
                if eqs:
                    info["equacoes"] = eqs
            except Exception:
                pass
        if t == DOC_PART:
            try:
                info["material"] = m.GetMaterialPropertyName2(info["configuracao"], byref_str()) or None
            except Exception:
                pass
        if include_features and t == DOC_PART:
            ocultas = {"HistoryFolder", "SensorFolder", "DocsFolder", "DetailCabinet", "SurfaceBodyFolder",
                       "SolidBodyFolder", "EnvFolder", "InkMarkupFolder", "EqnFolder", "MaterialFolder",
                       "CommentsFolder", "FavoriteFolder", "SelectionSetFolder", "OriginProfileFeature",
                       "BlockFolder", "MateReferenceGroupFolder", "LiveSectionFolder"}
            feats = []
            for f in swh.features(m):
                tipo = call(f, "GetTypeName2")
                if tipo in ocultas:
                    continue
                item = {"nome": f.Name, "tipo": tipo}
                try:
                    if f.IsSuppressed2(C.swThisConfiguration, NOTHING)[0]:
                        item["suprimida"] = True
                except Exception:
                    pass
                w = byref_bool()
                try:
                    code = f.GetErrorCode2(w)
                    if code:
                        item["erro"] = code
                        item["aviso"] = bool(w.value)
                except Exception:
                    pass
                feats.append(item)
                if len(feats) >= 400:
                    break
            info["features"] = feats
        if t == DOC_ASSEMBLY:
            info["componentes_topo"] = swh.componentes(m)
        if t == DOC_DRAWING:
            info["folhas"] = swh.checar_diedro(m, corrigir=False)
            vistas = []
            v = call(call(m, "GetFirstView"), "GetNextView")  # a primeira "vista" é a própria folha
            while v is not None:
                item = {"nome": v.Name, "posicao_mm": [round(x * 1000, 1) for x in v.Position]}
                try:
                    item["modelo"] = call(v, "GetReferencedModelName")
                    item["escala"] = list(v.ScaleRatio)
                except Exception:
                    pass
                vistas.append(item)
                v = call(v, "GetNextView")
            info["vistas"] = vistas
        return info
    return await com(_f, oque="get_model_info")


@mcp.tool()
async def get_selection() -> list:
    """O que o usuário selecionou na tela: faces (área, normal, feature), arestas (comprimento,
    raio), componentes, planos... Use para 'essa face aqui', 'este componente'."""
    return await com(lambda: swh.selecao(active_model()), oque="get_selection")


@mcp.tool()
async def check_rebuild() -> dict:
    """Reconstrói o documento ativo e lista features com erro/aviso (vermelho/amarelo na árvore)."""
    def _f():
        m = active_model()
        ok = m.ForceRebuild3(False)
        return {"reconstrucao_ok": bool(ok), "problemas": swh.erros_reconstrucao(m)}
    return await com(_f, oque="check_rebuild", timeout=600)


# --------------------------------------------------------------------------
# Parâmetros: propriedades, cotas, variáveis, configurações
# --------------------------------------------------------------------------
@mcp.tool()
async def set_custom_property(name: str, value: str, configuration: str = "") -> dict:
    """Cria ou altera propriedade personalizada (configuration vazio = do arquivo).
    Aceita expressões, ex.: '"SW-Mass@peca.SLDPRT"'. Devolve também o valor resolvido."""
    def _f():
        m = active_model()
        cpm = m.Extension.CustomPropertyManager(configuration)
        r = cpm.Add3(name, C.swCustomInfoText, value, C.swCustomPropertyReplaceValue)
        vo, rv = byref_str(), byref_str()
        cpm.Get6(name, False, vo, rv, byref_bool(), byref_bool())
        return {"ok": r in (C.swCustomInfoAddResult_AddedOrChanged, 0), "nome": name,
                "valor": vo.value, "valor_resolvido": rv.value}
    return await com(_f, oque="set_custom_property")


@mcp.tool()
async def get_dimension(full_name: str) -> dict:
    """Lê uma cota pelo nome completo ('D1@Esboço1', 'D1@Ressalto-extrusão1').
    Devolve mm (linear) ou graus (angular)."""
    return await com(lambda: {"cota": full_name, **swh.cota(full_name, active_model())},
                     oque="get_dimension")


@mcp.tool()
async def set_dimension(full_name: str, valor: float, configuracoes: str = "todas") -> dict:
    """Altera uma cota (mm se linear, graus se angular) e reconstrói.
    configuracoes: 'todas' ou 'atual'. Devolve erros de reconstrução, se houver."""
    return await com(lambda: {"cota": full_name,
                              **swh.definir_cota(full_name, valor, configuracoes, active_model())},
                     oque="set_dimension")


@mcp.tool()
async def get_equations() -> list:
    """Lista variáveis globais e equações do documento ativo."""
    return await com(lambda: swh.equacoes(active_model()), oque="get_equations")


@mcp.tool()
async def set_global_variable(nome: str, valor: str) -> dict:
    """Cria ou altera variável global (ex.: nome='Curso', valor='150' ou '"Largura" / 2').
    Alterar não quebra as cotas que dependem dela."""
    return await com(lambda: {"variavel": nome, "valor": swh.variavel(nome, valor, active_model()),
                              "erros_reconstrucao": swh.erros_reconstrucao(active_model())},
                     oque="set_global_variable")


@mcp.tool()
async def activate_configuration(nome: str) -> dict:
    """Ativa uma configuração do documento ativo (peça ou montagem)."""
    def _f():
        m = active_model()
        if not m.ShowConfiguration2(nome):
            raise RuntimeError(f"Configuração não encontrada: {nome}. "
                               f"Existentes: {list(call(m, 'GetConfigurationNames'))}")
        return doc_info(m)
    return await com(_f, oque="activate_configuration", timeout=600)


# --------------------------------------------------------------------------
# Modelagem por passos (só funções da lista; não executa código)
# --------------------------------------------------------------------------
PASSOS = {n: getattr(swh, n) for n in (
    "esboco esboco_na_face fechar_esboco linha linha_centro polilinha retangulo_centro retangulo circulo "
    "arco poligono oblongo definir_esboco status_esboco extrudar cortar revolucionar filete chanfro "
    "chapa_base casca furo padrao_linear padrao_circular espelhar material variavel equacao cota "
    "definir_cota faces_info achar_face erros_reconstrucao caixa orientar inserir_componente componentes "
    "mate_planos mate_faces interferencias criar_desenho checar_diedro formato_folha vista_corte "
    "lista_materiais baloes").split()}


def _assinatura_passo(nome):
    ps = [p for p in inspect.signature(PASSOS[nome]).parameters.values() if p.name not in ("m", "drw")]
    return f"{nome}({', '.join(p.name if p.default is p.empty else f'{p.name}={p.default!r}' for p in ps)})"


_DOC_MODELAR = """Cria e altera geometria no documento ativo, em mm e graus, com uma lista de passos executados em ordem.
Cada passo: {"funcao": "nome", "args": {...}}. Para no primeiro erro; passos anteriores são mantidos e a
feature com erro é desfeita. Devolve o resultado de cada passo, a caixa, o volume e os erros da árvore.
Crie o documento antes, com new_document. Exemplo (bloco 50 x 30 x 20, esboço totalmente definido):
[{"funcao":"esboco","args":{"plano":"superior"}},
 {"funcao":"retangulo_centro","args":{"cx":0,"cy":0,"largura":50,"altura":30}},
 {"funcao":"definir_esboco"},{"funcao":"extrudar","args":{"profundidade":20}}]
cortar sem profundidade = passante. filete e chanfro recebem pontos_arestas [[x,y,z],...] sobre as arestas.
Funções:
""" + "\n".join(_assinatura_passo(n) for n in PASSOS)


def _simples(v):
    """Só devolve o que cabe em JSON (objetos do SolidWorks viram 'ok')."""
    try:
        json.dumps(v)
        return v
    except Exception:
        return "ok"


@mcp.tool(description=_DOC_MODELAR)
async def modelar(passos: list[dict]) -> dict:
    def _f():
        m = active_model()
        feitos, erro = [], None
        for k, p in enumerate(passos, 1):
            nome, args = p.get("funcao", ""), dict(p.get("args") or {})
            try:
                if nome not in PASSOS:
                    raise ValueError(f"Função desconhecida: {nome}. Use: {', '.join(PASSOS)}")
                if "m" in args or "drw" in args:
                    raise ValueError("O passo age sempre no documento ativo: retire 'm'/'drw'.")
                feitos.append({"passo": k, "funcao": nome, "resultado": _simples(PASSOS[nome](**args))})
            except Exception as e:
                erro = {"passo": k, "funcao": nome, "erro": str(e)}
                break
        m = active_model()
        out = {"ok": erro is None, "passos": feitos}
        if erro:
            out["parou_em"] = erro
        t = call(m, "GetType")
        if t in (DOC_PART, DOC_ASSEMBLY):
            try:
                out["caixa_mm"] = swh.caixa(m)["dimensoes"]
                out["volume_cm3"] = round(call(m.Extension, "CreateMassProperty").Volume * 1e6, 4)
            except Exception:
                pass
        out["erros_arvore"] = swh.erros_reconstrucao(m)
        aberto = call(m.SketchManager, "ActiveSketch")
        if aberto is not None:
            out["esboco_aberto"] = {"nome": aberto.Name, "situacao": swh.status_esboco(m)}
        return out
    return await com(_f, oque="modelar", timeout=900)


# --------------------------------------------------------------------------
# Execução livre (só com SW_MCP_EXECUCAO_LIVRE=1)
# --------------------------------------------------------------------------
if_livre = mcp.tool() if EXECUCAO_LIVRE else (lambda f: f)


@if_livre
async def run_macro(path: str, module: str, procedure: str = "main") -> dict:
    """Executa uma macro VBA (.swp) existente."""
    def _f():
        err = byref_int()
        ok = sw().RunMacro2(path, module, procedure, 0, err)
        return {"ok": bool(ok), "erro": err.value}
    return await com(_f, oque=f"macro {os.path.basename(path)}", timeout=1800)


def _salvar_historico(code, ok, resumo):
    try:
        agora = datetime.datetime.now()
        pasta = os.path.join(HISTORICO, f"{agora:%Y-%m}")
        os.makedirs(pasta, exist_ok=True)
        nome = f"{agora:%Y%m%d_%H%M%S}_{'ok' if ok else 'erro'}.py"
        with open(os.path.join(pasta, nome), "w", encoding="utf-8") as fh:
            fh.write(f"# run_python {agora:%d/%m/%Y %H:%M:%S} — {'OK' if ok else 'ERRO'}\n")
            for linha in (resumo or "").splitlines()[-5:]:
                fh.write(f"# {linha}\n")
            fh.write("\n" + code + "\n")
    except Exception as e:
        log.warning(f"histórico não salvo: {e}")


@if_livre
async def run_python(code: str, timeout_s: int = TIMEOUT_PADRAO, rapido: bool = False) -> dict:
    """Executa Python com acesso total à API do SolidWorks (late binding) e à biblioteca swh.
    Namespace: sw, model(), swh, C, call, mm, deg, byref_int, byref_bool, byref_str, nothing,
    math, json, os, win32com, pythoncom, VARIANT, api (= api_lookup), store. Defina 'result'; print() é capturado.
    rapido=True desliga redesenho/árvore durante a execução (lotes grandes).
    Cada execução fica salva em historico/AAAA-MM/."""
    def _f():
        ns = {"sw": sw(), "model": lambda: active_model(), "swh": swh, "C": C, "call": call,
              "byref_int": byref_int, "byref_bool": byref_bool, "byref_str": byref_str,
              "nothing": NOTHING, "mm": mm, "deg": deg, "math": math, "json": json, "os": os,
              "win32com": win32com, "pythoncom": pythoncom, "VARIANT": VARIANT,
              "api": swapidocs.consultar, "store": _STORE, "result": None}
        buf = io.StringIO()
        ctx = swh.modo_rapido(active_model()) if rapido and active_model(False) else contextlib.nullcontext()
        try:
            with contextlib.redirect_stdout(buf), ctx:
                exec(compile(code, "<run_python>", "exec"), ns)
            res = ns.get("result")
            try:
                json.dumps(res)
            except Exception:
                res = repr(res)
            _salvar_historico(code, True, repr(res)[:500])
            return {"ok": True, "saida": buf.getvalue()[-20000:], "result": res}
        except Exception:
            tb = traceback.format_exc()
            _salvar_historico(code, False, tb)
            return {"ok": False, "saida": buf.getvalue()[-10000:], "erro": tb[-6000:]}
    return await com(_f, oque="run_python", timeout=max(10, int(timeout_s)))


def _preparar_docs_em_segundo_plano():
    if os.path.exists(swapidocs.INDICE):
        return

    def _t():
        try:
            swapidocs.preparar(_pasta_sw())
            log.info("Documentação da API preparada.")
        except Exception as e:
            log.info(f"Documentação da API não preparada agora: {e}")
    threading.Thread(target=_t, daemon=True).start()


def _carregar_bibliotecas():
    """Importa numpy/Pillow ANTES de o servidor começar a ler o stdin. No Windows, carregar essas DLLs
    enquanto outra thread está parada lendo o stdin trava o processo até chegar a próxima mensagem."""
    try:
        import numpy  # noqa: F401
        from PIL import Image as _I, ImageDraw as _D  # noqa: F401
    except Exception as e:
        log.info(f"numpy/Pillow indisponíveis: {e}")


if __name__ == "__main__":
    log.info(f"Iniciando solidworks-mcp-br (execução livre {'LIGADA' if EXECUCAO_LIVRE else 'desligada'})")
    _carregar_bibliotecas()
    _preparar_docs_em_segundo_plano()
    mcp.run()
