"""
swh — funções prontas e testadas para a API do SolidWorks (pywin32, late binding).

Unidades nas funções: mm e graus. Tudo independe do idioma do SolidWorks
(planos e vistas são achados pela ordem da árvore / pelos códigos da API, nunca pelo nome).

Uso no run_python:   swh.esboco("frontal"); swh.retangulo_centro(0, 0, 100, 60); swh.extrudar(20)
"""

import contextlib
import datetime
import math
import os
import shutil

import pythoncom
import win32com.client.dynamic as _dyn
from win32com.client import VARIANT

NOTHING = VARIANT(pythoncom.VT_DISPATCH, None)
_ctx = {"app": None, "doc": None}


class Constantes(dict):
    """Constantes da API (swconst.tlb). Acesso: C.swEndCondBlind ou C['swEndCondBlind']."""

    def __getattr__(self, k):
        try:
            return self[k]
        except KeyError:
            raise AttributeError(f"Constante desconhecida: {k}") from None


C = Constantes()
ENUMS = {}


def carregar_constantes(pasta_sw):
    """Lê todas as enumerações do swconst.tlb (≈8000 constantes, ~10 ms)."""
    lib = pythoncom.LoadTypeLib(os.path.join(pasta_sw, "swconst.tlb"))
    for i in range(lib.GetTypeInfoCount()):
        ti = lib.GetTypeInfo(i)
        ta = ti.GetTypeAttr()
        if ta.typekind == pythoncom.TKIND_ENUM:
            for j in range(ta.cVars):
                vd = ti.GetVarDesc(j)
                nome = ti.GetNames(vd.memid)[0]
                C[nome] = vd.value
                ENUMS.setdefault(ti.GetDocumentation(-1)[0], {})[nome] = vd.value
    return C


def enum(nome):
    """Membros de uma enumeração da API, ex.: enum('swEndConditions_e')."""
    if nome in ENUMS:
        return ENUMS[nome]
    achados = [k for k in ENUMS if nome.lower() in k.lower()]
    if len(achados) == 1:
        return ENUMS[achados[0]]
    return {"enumeracoes_parecidas": achados[:30]}


def init(app_getter, doc_getter):
    """Chamado pelo servidor: funções que devolvem o SldWorks e o documento ativo."""
    _ctx["app"], _ctx["doc"] = app_getter, doc_getter
    if not C:
        try:
            carregar_constantes(call(app_getter(), "GetExecutablePath"))
        except Exception:
            pass


def app():
    return _ctx["app"]()


def doc():
    return _ctx["doc"]()


# ---------------------------------------------------------------------------
# Básico
# ---------------------------------------------------------------------------
def call(obj, name, *args):
    """Lê propriedade ou chama método no late binding.

    No pywin32 dinâmico, membros sem argumento já vêm avaliados (m.GetType -> int,
    m.FirstFeature -> objeto). Por isso: sem args, nunca chamar o que já é objeto COM.
    """
    attr = getattr(obj, name)
    if isinstance(attr, _dyn.CDispatch) or not callable(attr):
        if args:
            raise TypeError(f"{name} não aceita argumentos")
        return attr
    return attr(*args)


def mm(x):
    return float(x) / 1000.0


def deg(x):
    return math.radians(float(x))


def byref_int(v=0):
    return VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, v)


def byref_bool(v=False):
    return VARIANT(pythoncom.VT_BYREF | pythoncom.VT_BOOL, v)


def byref_str(v=""):
    return VARIANT(pythoncom.VT_BYREF | pythoncom.VT_BSTR, v)


def put_prop(obj, name, *args):
    """Grava propriedade indexada (ex.: EquationMgr.Equation(i) = texto)."""
    dispid = obj._oleobj_.GetIDsOfNames(name)
    obj._oleobj_.Invoke(dispid, 0, pythoncom.DISPATCH_PROPERTYPUT, 0, *args)


def _m(m=None):
    m = m or doc()
    if m is None:
        raise RuntimeError("Nenhum documento ativo.")
    return m


# ---------------------------------------------------------------------------
# Árvore de features
# ---------------------------------------------------------------------------
def features(m=None):
    """Itera as features de topo da árvore."""
    f = call(_m(m), "FirstFeature")
    while f is not None:
        yield f
        f = call(f, "GetNextFeature")


def ultima_feature(m=None):
    last = None
    for f in features(m):
        last = f
    return last


def feature(nome, m=None):
    f = _m(m).FeatureByName(nome)
    if f is None:
        raise RuntimeError(f"Feature não encontrada: {nome}")
    return f


def planos(m=None):
    """Os 3 planos padrão pela ordem da árvore: [frontal, superior, direito]."""
    out = []
    for f in features(m):
        if call(f, "GetTypeName2") == "RefPlane":
            out.append(f.Name)
            if len(out) == 3:
                break
    return out


_PLANO_IDX = {"frontal": 0, "front": 0, "f": 0, "superior": 1, "top": 1, "s": 1,
              "direito": 2, "direita": 2, "lateral": 2, "right": 2, "d": 2}


def nome_plano(plano, m=None):
    """'frontal' | 'superior' | 'direito' | 0..2 | nome de qualquer plano."""
    if isinstance(plano, int):
        return planos(m)[plano]
    idx = _PLANO_IDX.get(str(plano).strip().lower())
    return planos(m)[idx] if idx is not None else plano


def _volume(m):
    try:
        return call(m.Extension, "CreateMassProperty").Volume
    except Exception:
        return None


def _nova_feature(m, acao, oque, muda_volume=True):
    """Executa a ação e CONFERE o resultado: surgiu feature nova, sem erro de reconstrução
    e (para sólidos) o volume mudou. Se algo falhar, desfaz (EditUndo2) e levanta erro claro.
    Ideia: soheil-mp/solidworks-mcp e czuryk/SolidworksMCP (MIT)."""
    nomes_antes = {f.Name for f in features(m)}
    v0 = _volume(m) if muda_volume else None
    acao()
    novas = [f for f in features(m) if f.Name not in nomes_antes]
    if not novas:
        raise RuntimeError(f"{oque} não foi criado(a). Verifique a seleção/esboço e erros_reconstrucao().")
    f = novas[0]
    w = byref_bool()
    try:
        code = f.GetErrorCode2(w)
    except Exception:
        code = 0
    if code and not w.value:
        m.EditUndo2(1)
        raise RuntimeError(f"{oque} '{f.Name}' ficou com erro de reconstrução (código {code}) "
                           "e foi desfeito(a) automaticamente.")
    if muda_volume and v0 is not None:
        v1 = _volume(m)
        if v1 is not None and abs(v1 - v0) < 1e-13:
            m.EditUndo2(1)
            raise RuntimeError(f"{oque} '{f.Name}' não alterou o sólido (volume igual) e foi desfeito(a). "
                               "Verifique direção, profundidade e se a geometria toca o corpo.")
    return f.Name


def selecionar_feature(nome, append=False, mark=0, m=None):
    m = _m(m)
    for tipo in ("BODYFEATURE", "SKETCH", "REFERENCECURVES", "PLANE", "AXIS", ""):
        if m.Extension.SelectByID2(nome, tipo, 0, 0, 0, append, mark, NOTHING, 0):
            return True
    raise RuntimeError(f"Feature não encontrada para selecionar: {nome}")


# ---------------------------------------------------------------------------
# Seleção
# ---------------------------------------------------------------------------
def limpar(m=None):
    _m(m).ClearSelection2(True)


def selecionar(nome, tipo, append=False, mark=0, m=None):
    """SelectByID2 por nome. tipo: 'PLANE', 'SKETCH', 'BODYFEATURE', 'COMPONENT', 'DATUMAXIS'..."""
    ok = _m(m).Extension.SelectByID2(nome, tipo, 0, 0, 0, append, mark, NOTHING, 0)
    if not ok:
        raise RuntimeError(f"Não consegui selecionar {tipo} '{nome}'")
    return True


def selecionar_entidade(ent, append=False, mark=0, m=None):
    sd = call(call(_m(m), "SelectionManager"), "CreateSelectData")
    sd.Mark = mark
    return ent.Select4(append, sd)


def corpos(m=None):
    return list(_m(m).GetBodies2(C.get("swSolidBody", 0), True) or [])


def arestas(m=None):
    out = []
    for b in corpos(m):
        out += list(call(b, "GetEdges") or [])
    return out


def faces(m=None):
    out = []
    for b in corpos(m):
        out += list(call(b, "GetFaces") or [])
    return out


def _mais_proxima(ents, x, y, z, tol_mm):
    p = (mm(x), mm(y), mm(z))
    best, bd = None, 1e9
    for e in ents:
        q = e.GetClosestPointOn(*p)
        d = math.dist(p, q[:3])
        if d < bd:
            best, bd = e, d
    if best is None or bd * 1000 > tol_mm:
        raise RuntimeError(f"Nada a menos de {tol_mm} mm do ponto ({x}, {y}, {z}) "
                           f"(mais próximo: {bd * 1000:.2f} mm)")
    return best


def aresta_em(x, y, z, tol_mm=0.5, m=None):
    """Aresta que passa pelo ponto (mm). Independe da vista e do zoom."""
    return _mais_proxima(arestas(m), x, y, z, tol_mm)


def face_em(x, y, z, tol_mm=0.5, m=None):
    """Face que contém o ponto (mm)."""
    return _mais_proxima(faces(m), x, y, z, tol_mm)


def selecionar_arestas(pontos, mark=1, m=None):
    m = _m(m)
    limpar(m)
    for i, p in enumerate(pontos):
        selecionar_entidade(aresta_em(*p, m=m), append=i > 0, mark=mark, m=m)


def selecao(m=None):
    """Descreve o que o usuário selecionou na tela (faces, arestas, componentes...)."""
    m = _m(m)
    sm = call(m, "SelectionManager")
    tipos = {v: k for k, v in C.items() if k.startswith("swSel") and isinstance(v, int)}
    out = []
    for i in range(1, sm.GetSelectedObjectCount2(-1) + 1):
        t = sm.GetSelectedObjectType3(i, -1)
        ob = sm.GetSelectedObject6(i, -1)
        item = {"tipo": tipos.get(t, t)}
        try:
            pt = sm.GetSelectionPoint2(i, -1)
            if pt:
                item["ponto_mm"] = [round(v * 1000, 3) for v in pt[:3]]
        except Exception:
            pass
        try:
            if t == C.swSelFACES:
                item["area_mm2"] = round(call(ob, "GetArea") * 1e6, 3)
                n = list(call(ob, "Normal"))
                if any(n):
                    item["normal"] = [round(v, 4) for v in n]
                f = call(ob, "GetFeature")
                item["feature"] = f.Name if f else None
            elif t == C.swSelEDGES:
                cv = call(ob, "GetCurve")
                pr = call(ob, "GetCurveParams3")
                item["comprimento_mm"] = round(cv.GetLength3(pr.UMinValue, pr.UMaxValue) * 1000, 3)
                if call(cv, "IsCircle"):
                    item["raio_mm"] = round(list(call(cv, "CircleParams"))[6] * 1000, 3)
            elif t == C.swSelCOMPONENTS:
                item["componente"] = call(ob, "Name2")
                item["arquivo"] = call(ob, "GetPathName")
            elif hasattr(ob, "Name"):
                item["nome"] = ob.Name
        except Exception as e:
            item["_erro"] = str(e)
        out.append(item)
    return out


# ---------------------------------------------------------------------------
# Esboço
# ---------------------------------------------------------------------------
def esboco(plano="frontal", m=None):
    """Abre esboço num plano ('frontal'|'superior'|'direito'|nome). Devolve o nome do esboço."""
    m = _m(m)
    fechar_esboco(m)
    limpar(m)
    selecionar(nome_plano(plano, m), "PLANE", m=m)
    m.SketchManager.InsertSketch(True)
    return call(m.SketchManager, "ActiveSketch").Name


def esboco_na_face(x, y, z, m=None):
    """Abre esboço na face que contém o ponto (mm)."""
    m = _m(m)
    fechar_esboco(m)
    selecionar_entidade(face_em(x, y, z, m=m), m=m)
    m.SketchManager.InsertSketch(True)
    return call(m.SketchManager, "ActiveSketch").Name


def fechar_esboco(m=None):
    """Fecha o esboço ativo, se houver. Devolve o nome dele (ou None)."""
    m = _m(m)
    sk = call(m.SketchManager, "ActiveSketch")
    if sk is None:
        return None
    nome = sk.Name
    m.SketchManager.InsertSketch(True)
    return nome


def ultimo_esboco(m=None):
    nome = None
    for f in features(m):
        if call(f, "GetTypeName2") == "ProfileFeature":
            nome = f.Name
    return nome


@contextlib.contextmanager
def _direto(m):
    """Cria entidades sem 'grudar' em geometria próxima (AddToDB)."""
    sm = m.SketchManager
    sm.AddToDB = True
    try:
        yield sm
    finally:
        sm.AddToDB = False


def _origem(m):
    """Ponto da origem, sem depender do idioma do SolidWorks."""
    for f in features(m):
        if call(f, "GetTypeName2") == "OriginProfileFeature":
            return list(call(call(f, "GetSpecificFeature2"), "GetSketchPoints2"))[0]
    raise RuntimeError("Origem não encontrada.")


_STATUS_ESBOCO = {1: "desconhecido", 2: "subdefinido", 3: "totalmente definido", 4: "sobredefinido",
                  5: "sem solução", 6: "solução inválida"}


def status_esboco(m=None):
    """Situação do esboço aberto: 'totalmente definido', 'subdefinido'..."""
    m = _m(m); _exige_esboco(m)
    v = call(call(m.SketchManager, "ActiveSketch"), "GetConstrainedStatus")
    return _STATUS_ESBOCO.get(v, str(v))


def definir_esboco(m=None):
    """Define totalmente o esboço aberto, com relações e cotas a partir da origem.
    Devolve a situação final; levanta erro se não ficar totalmente definido."""
    m = _m(m); _exige_esboco(m)
    limpar(m)
    selecionar_entidade(_origem(m), False, 6, m)
    m.SketchManager.FullyDefineSketch(True, True, 1023, True, 1, NOTHING, 1, NOTHING, 1, 1)
    limpar(m)
    st = status_esboco(m)
    if st != "totalmente definido":
        raise RuntimeError(f"O esboço ficou {st}.")
    return st


def _exige_esboco(m):
    if call(m.SketchManager, "ActiveSketch") is None:
        raise RuntimeError("Nenhum esboço aberto: use swh.esboco(...) antes.")


def linha(x1, y1, x2, y2, m=None):
    m = _m(m); _exige_esboco(m)
    with _direto(m) as sm:
        return sm.CreateLine(mm(x1), mm(y1), 0, mm(x2), mm(y2), 0)


def linha_centro(x1, y1, x2, y2, m=None):
    m = _m(m); _exige_esboco(m)
    with _direto(m) as sm:
        return sm.CreateCenterLine(mm(x1), mm(y1), 0, mm(x2), mm(y2), 0)


def polilinha(pontos, fechar=True, m=None):
    """Sequência de linhas pelos pontos [(x, y), ...] em mm."""
    pts = list(pontos) + ([pontos[0]] if fechar else [])
    return [linha(*pts[i], *pts[i + 1], m=m) for i in range(len(pts) - 1)]


def retangulo_centro(cx, cy, largura, altura, m=None):
    m = _m(m); _exige_esboco(m)
    with _direto(m) as sm:
        return sm.CreateCenterRectangle(mm(cx), mm(cy), 0, mm(cx + largura / 2), mm(cy + altura / 2), 0)


def retangulo(x1, y1, x2, y2, m=None):
    m = _m(m); _exige_esboco(m)
    with _direto(m) as sm:
        return sm.CreateCornerRectangle(mm(x1), mm(y1), 0, mm(x2), mm(y2), 0)


def circulo(cx, cy, diametro, m=None):
    m = _m(m); _exige_esboco(m)
    with _direto(m) as sm:
        return sm.CreateCircleByRadius(mm(cx), mm(cy), 0, mm(diametro / 2))


def arco(cx, cy, x1, y1, x2, y2, anti_horario=True, m=None):
    m = _m(m); _exige_esboco(m)
    with _direto(m) as sm:
        return sm.CreateArc(mm(cx), mm(cy), 0, mm(x1), mm(y1), 0, mm(x2), mm(y2), 0,
                            1 if anti_horario else -1)


def poligono(cx, cy, diametro_circunscrito, lados, angulo=0, m=None):
    r = diametro_circunscrito / 2
    pts = [(cx + r * math.cos(deg(angulo) + 2 * math.pi * i / lados),
            cy + r * math.sin(deg(angulo) + 2 * math.pi * i / lados)) for i in range(lados)]
    return polilinha(pts, True, m)


def oblongo(cx, cy, comprimento, largura, m=None):
    """Rasgo horizontal (centro, comprimento total, largura) em mm."""
    m = _m(m); _exige_esboco(m)
    r = largura / 2
    a = comprimento / 2 - r
    with _direto(m) as sm:
        sm.CreateLine(mm(cx - a), mm(cy + r), 0, mm(cx + a), mm(cy + r), 0)
        sm.CreateLine(mm(cx - a), mm(cy - r), 0, mm(cx + a), mm(cy - r), 0)
        sm.CreateArc(mm(cx + a), mm(cy), 0, mm(cx + a), mm(cy - r), 0, mm(cx + a), mm(cy + r), 0, 1)
        sm.CreateArc(mm(cx - a), mm(cy), 0, mm(cx - a), mm(cy + r), 0, mm(cx - a), mm(cy - r), 0, 1)


# ---------------------------------------------------------------------------
# Features
# ---------------------------------------------------------------------------
def _preparar_esboco(m, esboco_nome):
    nome = fechar_esboco(m) or esboco_nome or ultimo_esboco(m)
    if esboco_nome:
        nome = esboco_nome
    if not nome:
        raise RuntimeError("Nenhum esboço para usar.")
    limpar(m)
    selecionar(nome, "SKETCH", m=m)
    return nome


def extrudar(profundidade, plano_medio=False, inverter=False, mesclar=True,
             profundidade2=None, esboco_nome=None, m=None):
    """Ressalto-extrusão do esboço (o aberto ou o último). Devolve o nome da feature."""
    m = _m(m)
    _preparar_esboco(m, esboco_nome)
    d1 = mm(profundidade)
    d2 = mm(profundidade2) if profundidade2 else 0.0
    t1 = C.swEndCondMidPlane if plano_medio else C.swEndCondBlind
    single = profundidade2 is None
    fm = m.FeatureManager
    return _nova_feature(m, lambda: fm.FeatureExtrusion2(
        single, False, bool(inverter), t1, C.swEndCondBlind, d1, d2,
        False, False, False, False, 0.0, 0.0, False, False, False, False,
        mesclar, True, True, 0, 0.0, False), "Extrusão")


def cortar(profundidade=None, inverter=False, ambos_lados=False, esboco_nome=None, m=None):
    """Corte-extrusão. profundidade=None → passante por tudo. ambos_lados=True corta para os dois
    lados do plano do esboço (use quando o plano estiver no meio da peça ou em chapa metálica)."""
    m = _m(m)
    _preparar_esboco(m, esboco_nome)
    um_lado, t2 = True, 0
    if profundidade is None:
        t1, d = C.swEndCondThroughAll, 0.01
        if ambos_lados:  # duas direções passantes: funciona também em chapa metálica
            um_lado, t2 = False, C.swEndCondThroughAll
    else:
        t1, d = (C.swEndCondMidPlane if ambos_lados else C.swEndCondBlind), mm(profundidade)
    fm = m.FeatureManager
    return _nova_feature(m, lambda: fm.FeatureCut4(
        um_lado, False, bool(inverter), t1, t2, d, d, False, False, False, False, 0.0, 0.0,
        False, False, False, False, False, True, True, True, True, False,
        0, 0.0, False, False), "Corte")


def revolucionar(angulo=360, corte=False, esboco_nome=None, m=None):
    """Revolução em torno da (única) linha de centro do esboço."""
    m = _m(m)
    _preparar_esboco(m, esboco_nome)
    fm = m.FeatureManager
    a = deg(angulo)
    return _nova_feature(m, lambda: fm.FeatureRevolve2(
        True, True, False, corte, False, False, C.swEndCondBlind, C.swEndCondBlind,
        a, 0.0, False, False, 0.0, 0.0, 0, 0.0, 0.0, True, True, True), "Revolução")


def filete(raio, pontos_arestas, m=None):
    """Filete de raio constante nas arestas que passam pelos pontos [(x,y,z), ...] mm."""
    m = _m(m)
    selecionar_arestas(pontos_arestas, mark=1, m=m)
    fm = m.FeatureManager
    nome = _nova_feature(m, lambda: fm.FeatureFillet3(
        195, mm(raio), 0, 0, 0, 0, 0, NOTHING, NOTHING, NOTHING, NOTHING,
        NOTHING, NOTHING, NOTHING), "Filete")
    limpar(m)
    return nome


def chanfro(distancia, pontos_arestas, angulo=45, m=None):
    """Chanfro distância×ângulo nas arestas que passam pelos pontos (mm)."""
    m = _m(m)
    selecionar_arestas(pontos_arestas, mark=0, m=m)
    fm = m.FeatureManager
    nome = _nova_feature(m, lambda: fm.InsertFeatureChamfer(
        0, 1, mm(distancia), deg(angulo), 0, 0, 0, 0), "Chanfro")
    limpar(m)
    return nome


def chapa_base(espessura, raio_dobra, profundidade, fator_k=0.5, inverter_espessura=False,
               esboco_nome=None, m=None):
    """Flange-base de chapa metálica a partir de um esboço ABERTO (perfil) ou fechado.
    Perfil aberto: profundidade = comprimento da extrusão (mm). Fator K padrão 0,5.
    A espessura pode crescer para fora do perfil: confira a caixa. Se a peça sair maior que as
    medidas externas pedidas, desfaça e use inverter_espessura=True."""
    m = _m(m)
    _preparar_esboco(m, esboco_nome)
    fm = m.FeatureManager
    cba = call(fm, "CreateCustomBendAllowance")
    cba.Type = C.swBendAllowanceKFactor
    cba.KFactor = float(fator_k)
    # A versão "2" desta chamada falha no SW 2023 via late binding; a original funciona.
    _nova_feature(m, lambda: fm.InsertSheetMetalBaseFlange(
        mm(espessura), bool(inverter_espessura), mm(raio_dobra), mm(profundidade), 0.0, False,
        C.swEndCondBlind, C.swEndCondBlind, 0, cba, False,
        C.swSheetMetalReliefRectangular, 0.0, 0.0, 0.5, True), "Flange-base")
    # o SolidWorks cria também "Chapa metálica" e "Padrão-Plano": devolve o flange
    return [f.Name for f in features(m) if call(f, "GetTypeName2") == "SMBaseFlange"][-1]


# ---------------------------------------------------------------------------
# Paramétrico: variáveis globais, equações e cotas
# ---------------------------------------------------------------------------
def equacoes(m=None):
    eq = call(_m(m), "GetEquationMgr")
    return [{"indice": i, "equacao": eq.Equation(i), "valor": eq.Value(i),
             "global": bool(eq.GlobalVariable(i))} for i in range(call(eq, "GetCount"))]


def variavel(nome, valor=None, m=None):
    """Lê (valor=None) ou cria/altera a variável global "nome". Altera sem quebrar dependentes."""
    m = _m(m)
    eq = call(m, "GetEquationMgr")
    alvo = f'"{nome}"'
    idx = next((i for i in range(call(eq, "GetCount"))
                if eq.Equation(i).split("=")[0].strip() == alvo), None)
    if valor is None:
        if idx is None:
            raise RuntimeError(f"Variável não existe: {nome}")
        return eq.Value(idx)
    texto = f"{alvo} = {valor}"
    if idx is None:
        if eq.Add2(-1, texto, False) == -1:
            raise RuntimeError(f"Equação rejeitada: {texto}")
    else:
        put_prop(eq, "Equation", idx, texto)
    call(eq, "EvaluateAll")
    m.ForceRebuild3(False)
    return variavel(nome, m=m)


def equacao(texto, m=None):
    """Adiciona equação, ex.: '"D1@Esboço1" = "Largura" / 2'. Variáveis usadas devem existir antes."""
    m = _m(m)
    eq = call(m, "GetEquationMgr")
    if eq.Add2(-1, texto, False) == -1:
        raise RuntimeError(f"Equação rejeitada: {texto}")
    call(eq, "EvaluateAll")
    m.ForceRebuild3(False)
    return equacoes(m)


def cota(nome_completo, m=None):
    """Valor da cota em mm (linear) ou graus (angular)."""
    d = _m(m).Parameter(nome_completo)
    if d is None:
        raise RuntimeError(f"Cota não encontrada: {nome_completo}")
    if call(d, "GetType") == C.swDimensionParamTypeDoubleAngular:
        return {"valor": round(math.degrees(d.SystemValue), 6), "unidade": "graus"}
    if call(d, "GetType") == C.swDimensionParamTypeInteger:
        return {"valor": d.SystemValue, "unidade": "un"}
    return {"valor": round(d.SystemValue * 1000, 6), "unidade": "mm"}


def definir_cota(nome_completo, valor, configuracoes="todas", m=None):
    """valor em mm ou graus (conforme o tipo). configuracoes: 'todas' | 'atual' | [nomes]."""
    m = _m(m)
    d = m.Parameter(nome_completo)
    if d is None:
        raise RuntimeError(f"Cota não encontrada: {nome_completo}")
    sv = deg(valor) if call(d, "GetType") == C.swDimensionParamTypeDoubleAngular else (
        float(valor) if call(d, "GetType") == C.swDimensionParamTypeInteger else mm(valor))
    if configuracoes == "todas":
        r = d.SetSystemValue3(sv, C.swSetValue_InAllConfigurations, NOTHING)
    elif configuracoes == "atual":
        r = d.SetSystemValue3(sv, C.swSetValue_InThisConfiguration, NOTHING)
    else:
        r = d.SetSystemValue3(sv, C.swSetValue_InSpecificConfigurations, list(configuracoes))
    m.ForceRebuild3(False)
    out = cota(nome_completo, m)
    out["retorno_api"] = r
    out["erros_reconstrucao"] = erros_reconstrucao(m)
    return out


def cotas_da_feature(nome, m=None):
    f = feature(nome, m)
    out = []
    dd = call(f, "GetFirstDisplayDimension")
    while dd is not None:
        d = call(dd, "GetDimension2", 0)
        out.append({"nome": d.FullName, **cota(d.FullName, m)})
        dd = call(f, "GetNextDisplayDimension", dd)
    return out


# ---------------------------------------------------------------------------
# Verificações
# ---------------------------------------------------------------------------
def erros_reconstrucao(m=None):
    """Features com erro ou aviso de reconstrução (o que fica vermelho/amarelo na árvore)."""
    out = []
    for f in features(m):
        try:
            w = byref_bool()
            code = f.GetErrorCode2(w)
            if code:
                out.append({"feature": f.Name, "codigo": code, "aviso": bool(w.value)})
        except Exception:
            pass
    return out


def material(nome, m=None):
    """Aplica material da biblioteca do SolidWorks à peça, ex.: 'AISI 1020'."""
    m = _m(m)
    cfg = call(call(m, "ConfigurationManager"), "ActiveConfiguration").Name
    m.SetMaterialPropertyName2(cfg, "", nome)
    lido = m.GetMaterialPropertyName2(cfg, byref_str())
    if isinstance(lido, tuple):
        lido = lido[0]
    if (lido or "").strip().lower() != nome.strip().lower():
        raise RuntimeError(f"Material não encontrado na biblioteca: {nome}")
    return lido


def interferencias(m=None):
    """Interferências da montagem ativa: componentes envolvidos e volume (mm³)."""
    m = _m(m)
    if call(m, "GetType") != C.swDocASSEMBLY:
        raise RuntimeError("Documento ativo não é montagem.")
    im = call(m, "InterferenceDetectionManager")
    im.TreatCoincidenceAsInterference = False
    try:
        return [{"componentes": [call(c, "Name2") for c in list(call(i, "Components") or [])],
                 "volume_mm3": round(call(i, "Volume") * 1e9, 3)}
                for i in list(call(im, "GetInterferences") or [])]
    finally:
        call(im, "Done")


def caixa(m=None):
    """Caixa delimitadora em mm: {min, max, dimensoes}."""
    m = _m(m)
    t = call(m, "GetType")
    if t == C.swDocPART:
        b = list(m.GetPartBox(True))
    elif t == C.swDocASSEMBLY:
        b = list(m.GetBox(0))
    else:
        raise RuntimeError("Caixa só para peça ou montagem.")
    lo, hi = [v * 1000 for v in b[:3]], [v * 1000 for v in b[3:6]]
    return {"min": [round(v, 3) for v in lo], "max": [round(v, 3) for v in hi],
            "dimensoes": [round(h - l, 3) for l, h in zip(lo, hi)]}


def backup(m=None, pasta=None):
    """Copia o arquivo salvo em disco para <pasta do arquivo>/.backup/ com data e hora."""
    m = _m(m)
    src = call(m, "GetPathName")
    if not src or not os.path.exists(src):
        return None
    dst_dir = pasta or os.path.join(os.path.dirname(src), ".backup")
    os.makedirs(dst_dir, exist_ok=True)
    base, ext = os.path.splitext(os.path.basename(src))
    dst = os.path.join(dst_dir, f"{base}_{datetime.datetime.now():%Y%m%d_%H%M%S}{ext}")
    shutil.copy2(src, dst)
    return dst


@contextlib.contextmanager
def modo_rapido(m=None):
    """Desliga redesenho e árvore durante operações em lote (bem mais rápido)."""
    m = _m(m)
    a = app()
    estado = []
    for obj, prop, val in ((a, "CommandInProgress", True),
                           (m.FeatureManager, "EnableFeatureTree", False),
                           (call(m, "ActiveView"), "EnableGraphicsUpdate", False)):
        try:
            estado.append((obj, prop, getattr(obj, prop)))
            setattr(obj, prop, val)
        except Exception:
            pass
    try:
        yield
    finally:
        for obj, prop, val in reversed(estado):
            try:
                setattr(obj, prop, val)
            except Exception:
                pass
        try:
            call(m, "GraphicsRedraw2")
        except Exception:
            pass


# ---------------------------------------------------------------------------
# Vistas
# ---------------------------------------------------------------------------
VISTAS = {"frontal": "swFrontView", "posterior": "swBackView", "esquerda": "swLeftView",
          "direita": "swRightView", "superior": "swTopView", "inferior": "swBottomView",
          "isometrica": "swIsometricView", "trimetrica": "swTrimetricView",
          "dimetrica": "swDimetricView"}


def orientar(vista="isometrica", m=None, zoom=True):
    m = _m(m)
    m.ShowNamedView2("", C[VISTAS[vista]])
    if zoom:
        call(m, "ViewZoomtofit2")


def salvar_vista(m=None):
    v = call(_m(m), "ActiveView")
    return (v.Orientation3, v.Translation3, v.Scale2)


def restaurar_vista(estado, m=None):
    m = _m(m)
    v = call(m, "ActiveView")
    v.Orientation3, v.Translation3, v.Scale2 = estado
    call(m, "GraphicsRedraw2")


def nome_vista_modelo(caminho_modelo, vista="isometrica"):
    """Nome localizado da vista padrão no modelo (ex.: '*Isométrica')."""
    a = app()
    md = a.GetOpenDocumentByName(caminho_modelo)
    if md is None:
        raise RuntimeError("Modelo precisa estar aberto.")
    return list(md.GetModelViewNames)[C[VISTAS[vista]]]


# ---------------------------------------------------------------------------
# Montagem
# ---------------------------------------------------------------------------
def abrir_silencioso(caminho):
    ext = os.path.splitext(caminho)[1].lower()
    tipo = {".sldprt": C.swDocPART, ".sldasm": C.swDocASSEMBLY}[ext]
    e, w = byref_int(), byref_int()
    md = app().OpenDoc6(caminho, tipo, C.swOpenDocOptions_Silent, "", e, w)
    if md is None:
        raise RuntimeError(f"Não abriu {caminho} (erro {e.value})")
    return md


def inserir_componente(caminho, x=0, y=0, z=0, configuracao="", m=None):
    """Insere peça/submontagem na montagem ativa na posição (mm). Devolve o nome (ex.: 'bloco-2')."""
    m = _m(m)
    if call(m, "GetType") != C.swDocASSEMBLY:
        raise RuntimeError("Documento ativo não é montagem.")
    abrir_silencioso(caminho)
    comp = m.AddComponent5(caminho, 0, "", bool(configuracao), configuracao, mm(x), mm(y), mm(z))
    if comp is None:
        raise RuntimeError(f"Falha ao inserir {caminho}")
    return call(comp, "Name2")


def componentes(m=None, topo=True):
    return [{"nome": call(c, "Name2"), "arquivo": call(c, "GetPathName"),
             "suprimido": bool(call(c, "IsSuppressed")), "fixo": bool(call(c, "IsFixed"))}
            for c in (_m(m).GetComponents(topo) or [])]


def _nome_doc(m):
    return os.path.splitext(call(m, "GetTitle"))[0]


def componente(nome, m=None):
    m = _m(m)
    for c in (m.GetComponents(False) or []):
        if call(c, "Name2") == nome:
            return c
    raise RuntimeError(f"Componente não encontrado: {nome}")


def selecionar_plano_componente(comp_nome, plano, append=False, mark=1, m=None):
    """Seleciona plano padrão ('frontal'|'superior'|'direito') de um componente da montagem."""
    m = _m(m)
    md = call(componente(comp_nome, m), "GetModelDoc2")
    nome = f"{nome_plano(plano, md)}@{comp_nome}@{_nome_doc(m)}"
    return selecionar(nome, "PLANE", append, mark, m)


_MATES = {"coincidente": "swMateCOINCIDENT", "concentrico": "swMateCONCENTRIC",
          "perpendicular": "swMatePERPENDICULAR", "paralelo": "swMatePARALLEL",
          "tangente": "swMateTANGENT", "distancia": "swMateDISTANCE",
          "angulo": "swMateANGLE"}


def _nomes_mates(m):
    out = []
    for f in features(m):
        if call(f, "GetTypeName2") == "MateGroup":
            g = call(f, "GetFirstSubFeature")
            while g is not None:
                out.append(g.Name)
                g = call(g, "GetNextSubFeature")
    return out


def mate_selecao(tipo="coincidente", distancia=0.0, angulo=0.0, alinhado=True, inverter=False, m=None):
    """Cria mate entre as entidades já selecionadas (mark 1). Distância mm / ângulo graus."""
    m = _m(m)
    err = byref_int()
    al = (C.swMateAlignCLOSEST if alinhado is None
          else C.swMateAlignALIGNED if alinhado else C.swMateAlignANTI_ALIGNED)
    d, a = mm(distancia), deg(angulo)
    antes = set(_nomes_mates(m))
    mt = m.AddMate5(C[_MATES[tipo]], al, inverter, d, d, d, 1, 1, a, a, a, False, False, 0, err)
    limpar(m)
    if mt is None or err.value != C.swAddMateError_NoError:
        for nome in [n for n in _nomes_mates(m) if n not in antes]:  # não deixa mate quebrado para trás
            if m.Extension.SelectByID2(nome, "MATE", 0, 0, 0, False, 0, NOTHING, 0):
                call(m, "EditDelete")
        limpar(m)
        call(m, "EditRebuild3")
        raise RuntimeError(f"Mate não criado (erro {err.value}). Se o erro for 5 (sobredefinido), "
                           "tente o outro sentido (alinhado=True/False) ou a face oposta da peça. "
                           "O mate com erro foi removido.")
    call(m, "EditRebuild3")
    return mt.Name


def mate_faces(comp1, ponto1, comp2, ponto2, tipo="coincidente", distancia=0.0, angulo=0.0,
               alinhado=None, inverter=False, m=None):
    """Mate entre faces de dois componentes. Cada ponto [x, y, z] está em mm nas coordenadas da
    PRÓPRIA peça (não da montagem) e deve cair sobre a face. Ex.: furo com eixo = 'concentrico'.
    alinhado: None = sentido mais próximo da posição atual; True/False força o sentido."""
    m = _m(m)
    limpar(m)
    for k, (nome, p) in enumerate(((comp1, ponto1), (comp2, ponto2))):
        ent = []
        for b in componente(nome, m).GetBodies2(C.get("swSolidBody", 0)) or []:
            ent += list(call(b, "GetFaces") or [])
        if not selecionar_entidade(_mais_proxima(ent, *p, 0.5), k > 0, 1, m):
            raise RuntimeError(f"Não consegui selecionar a face de {nome}.")
    return mate_selecao(tipo, distancia, angulo, alinhado, inverter, m)


def mate_planos(comp1, plano1, comp2, plano2, tipo="coincidente", distancia=0.0,
                alinhado=True, m=None):
    """Mate entre planos padrão de dois componentes. Ex.: mate_planos('base-1','frontal','garra-1','frontal')."""
    m = _m(m)
    limpar(m)
    selecionar_plano_componente(comp1, plano1, False, 1, m)
    selecionar_plano_componente(comp2, plano2, True, 1, m)
    return mate_selecao(tipo, distancia=distancia, alinhado=alinhado, m=m)


# ---------------------------------------------------------------------------
# Desenho
# ---------------------------------------------------------------------------
def checar_diedro(drw=None, corrigir=True):
    """Verifica se todas as folhas estão em 1º diedro; corrige se pedido."""
    drw = _m(drw)
    out = []
    for nome in list(call(drw, "GetSheetNames")):
        sh = drw.Sheet(nome)
        p = list(call(sh, "GetProperties2"))
        primeiro = bool(p[4])
        if not primeiro and corrigir:
            sh.SetProperties2(int(p[0]), int(p[1]), p[2], p[3], True, p[5], p[6], bool(p[7]))
            primeiro = bool(list(call(sh, "GetProperties2"))[4])
        out.append({"folha": nome, "primeiro_diedro": primeiro,
                    "formato_mm": [round(p[5] * 1000, 1), round(p[6] * 1000, 1)],
                    "escala": f"{p[2]:g}:{p[3]:g}"})
    return out


def criar_desenho(caminho_modelo, template=None, isometrica=True, cotas=True):
    """Novo desenho em 1º diedro com frontal/superior/lateral (+ isométrica) e cotas do modelo.

    template=None usa o template padrão do SolidWorks (verificado e corrigido para 1º diedro).
    """
    a = app()
    tpl = template or a.GetUserPreferenceStringValue(C.swDefaultTemplateDrawing)
    abrir_silencioso(caminho_modelo)
    drw = a.NewDocument(tpl, 0, 0, 0)
    if drw is None:
        raise RuntimeError(f"Falha ao criar desenho com {tpl}")
    folhas = checar_diedro(drw, corrigir=True)
    drw.Create1stAngleViews2(caminho_modelo)
    if isometrica:
        # 1º diedro: frontal, superior (abaixo) e lateral (à direita) -> diagonal livre: abaixo da lateral
        pos = []
        v = call(call(drw, "GetFirstView"), "GetNextView")
        while v is not None:
            pos.append(list(v.Position))
            v = call(v, "GetNextView")
        x, y = (pos[2][0], pos[1][1]) if len(pos) >= 3 else (0.2, 0.08)
        drw.CreateDrawViewFromModelView3(caminho_modelo, nome_vista_modelo(caminho_modelo, "isometrica"),
                                         x, y, 0)
    n_cotas = 0
    if cotas:
        ann = drw.InsertModelAnnotations3(C.swImportModelItemsFromEntireModel,
                                          C.swInsertDimensionsMarkedForDrawing, True, True, False, False)
        n_cotas = len(ann) if ann else 0
    vistas = []
    v = call(drw, "GetFirstView")
    while v is not None:
        vistas.append(v.Name)
        v = call(v, "GetNextView")
    return {"desenho": call(drw, "GetTitle"), "template": tpl, "folhas": folhas,
            "vistas": vistas[1:], "anotacoes_importadas": n_cotas}


# ---------------------------------------------------------------------------
# Receitas verificadas no SW 2023 SP5 (referência: AvishakeAdhikary/solidworks-mcp-server, MIT)
# ---------------------------------------------------------------------------
_FURO_TIPOS = {"simples": ("swWzdHole", "swStandardISODrillSizes"),
               "passante": ("swWzdHole", "swStandardISOScrewClearances"),
               "rebaixado": ("swWzdCounterBore", "swStandardISOSocketHeadCap"),
               "escareado": ("swWzdCounterSink", "swStandardISOCTSKFlatHead"),
               "roscado": ("swWzdTap", "swStandardISOTappedHole")}


def _tamanhos(tam):
    t = str(tam).strip()
    nu = t.lstrip("Øø⌀").strip()
    try:
        n = float(nu)
    except ValueError:
        return [t]
    out = []
    for c in ("Ø" + f"{n:.1f}", "Ø" + f"{n:g}", t, nu):  # a base de furos escreve "Ø6.0"
        if c not in out:
            out.append(c)
    return out


def _esboco_posicao(feat):
    sub = call(feat, "GetFirstSubFeature")
    while sub is not None:
        sk = call(sub, "GetSpecificFeature2")
        pts = list(call(sk, "GetSketchPoints2") or []) if sk is not None else []
        if len(pts) == 1:
            return sub, sk
        sub = call(sub, "GetNextSubFeature")
    return None, None


def furo(tipo, tamanho, posicoes, profundidade=None, profundidade_rosca=None, m=None):
    """Furo pelo Assistente de Furação, em posições EXATAS (mm) na mesma face plana.

    tipo: 'simples' (broca, tamanho '6' ou 'Ø6.0'), 'passante' (folga p/ parafuso, 'M6'),
          'rebaixado' (Allen, 'M6'), 'escareado' ('M6'), 'roscado' ('M8').
    posicoes: [(x, y, z), ...] em mm, sobre a face. profundidade=None -> passante por tudo.
    Roscado cego: profundidade = furo da broca; profundidade_rosca (padrão 75% dela).
    """
    m = _m(m)
    if tipo not in _FURO_TIPOS:
        raise ValueError(f"tipo deve ser um de {list(_FURO_TIPOS)}")
    tipo_c, fix_c = (C[x] for x in _FURO_TIPOS[tipo])
    p0 = [mm(v) for v in posicoes[0]]
    face_em(*posicoes[0], tol_mm=0.5, m=m)  # valida que o ponto está numa face
    fm = m.FeatureManager
    if tipo == "roscado" and profundidade is None:
        # rosca "passante por tudo" sai com a broca errada pela API (SW 2023): usa rosca cega que
        # atravessa a peça inteira
        profundidade = math.dist(*(caixa(m)[k] for k in ("min", "max"))) + 5
        profundidade_rosca = profundidade_rosca or profundidade - 1
    cego = profundidade is not None
    fim = C.swEndCondBlind if cego else C.swEndCondThroughAll
    estado = {}

    def criar():
        limpar(m)
        if not m.Extension.SelectByID2("", "FACE", p0[0], p0[1], p0[2], False, 0, NOTHING, 0):
            raise RuntimeError("Não consegui selecionar a face na primeira posição.")
        for t in _tamanhos(tamanho):
            try:
                data = fm.CreateDefinition(C.swFmHoleWzd)
                data.InitializeHole(tipo_c, C.swStandardISO, fix_c, t, fim)
                if cego:
                    put_prop(data, "TapDrillDepth" if tipo == "roscado" else "HoleDepth", mm(profundidade))
                limpar(m)
                m.Extension.SelectByID2("", "FACE", p0[0], p0[1], p0[2], False, 0, NOTHING, 0)
                f = fm.CreateFeature(data)
            except Exception:
                f = None
            if f is not None:
                estado["tamanho"] = t
                return
        raise RuntimeError(f"Tamanho '{tamanho}' não aceito para furo {tipo} ISO "
                           f"(tentados: {_tamanhos(tamanho)}). Ex.: simples '6' ou 'Ø6.0'; demais 'M6'.")

    nome = _nova_feature(m, criar, f"Furo {tipo} {tamanho}")
    feat = m.FeatureByName(nome)
    if tipo == "roscado":
        d = call(feat, "GetDefinition")
        d.AccessSelections(m, NOTHING)
        prof_r = profundidade_rosca or (0.75 * profundidade if cego else None)
        if prof_r:
            put_prop(d, "ThreadDepth", mm(prof_r))
        feat.ModifyDefinition(d, m, NOTHING)
    # posições exatas: edita o esboço de posição (o clique "gruda" na tela)
    sub, sk = _esboco_posicao(feat)
    a = list(call(call(sk, "ModelToSketchTransform"), "Inverse").ArrayData)
    o, xa, ya = a[9:12], a[0:3], a[3:6]

    def uv(p):
        d = [mm(p[k]) - o[k] for k in range(3)]
        return sum(d[k] * xa[k] for k in range(3)), sum(d[k] * ya[k] for k in range(3))

    limpar(m)
    sub.Select2(False, 0)
    call(m, "EditSketch")
    sm = m.SketchManager
    pts = list(call(sk, "GetSketchPoints2"))
    u0, v0 = uv(posicoes[0])
    pts[0].SetCoords(u0, v0, 0.0)
    sm.AddToDB = True
    try:
        for p in posicoes[1:]:
            sm.CreatePoint(*uv(p), 0.0)
    finally:
        sm.AddToDB = False
    sm.InsertSketch(True)
    limpar(m)
    m.ForceRebuild3(False)
    reais = [[round((o[k] + q.X * xa[k] + q.Y * ya[k]) * 1000, 3) for k in range(3)]
             for q in list(call(sk, "GetSketchPoints2"))]
    erros = [e for e in erros_reconstrucao(m) if e["feature"] == nome]
    nominal = "".join(ch for ch in str(tamanho).replace(",", ".").lower().split("x")[0] if ch.isdigit() or ch == ".")
    maior = max([f["raio_mm"] * 2 for f in faces_info(m) if f.get("feature") == nome and f.get("raio_mm")] or [0])
    if nominal and maior > 2.6 * float(nominal):
        m.EditUndo2(1)
        raise RuntimeError(f"O furo {tamanho} saiu com diâmetro {maior:.1f} mm e foi desfeito. Confira a árvore.")
    return {"feature": nome, "tamanho": estado.get("tamanho"), "posicoes_mm": reais, "erros": erros}


def padrao_linear(features_nomes, quantidade, passo, direcao="x", quantidade2=1, passo2=0.0,
                  direcao2=None, m=None):
    """Padrão linear de features. direcao: 'x'|'y'|'z' (eixos do modelo) com sinal opcional
    ('-x'); quantidade inclui o original; passo em mm."""
    m = _m(m)
    pl = planos(m)
    eixo_plano = {"x": pl[2], "y": pl[1], "z": pl[0]}

    def dir_(d):
        d = str(d).strip().lower()
        return eixo_plano[d.lstrip("+-")], d.startswith("-")

    p1, inv1 = dir_(direcao)
    if quantidade2 > 1 and direcao2 is None:
        direcao2 = {"x": "z", "z": "x", "y": "x"}[str(direcao).lstrip("+-").lower()]
    nomes = [features_nomes] if isinstance(features_nomes, str) else list(features_nomes)

    def criar():
        limpar(m)
        for i, n in enumerate(nomes):
            selecionar_feature(n, append=i > 0, mark=4, m=m)
        selecionar(p1, "PLANE", True, 1, m)
        inv2 = False
        if quantidade2 > 1:
            p2, inv2 = dir_(direcao2)
            selecionar(p2, "PLANE", True, 2, m)
        m.FeatureManager.FeatureLinearPattern3(int(quantidade), mm(passo), int(quantidade2), mm(passo2),
                                              inv1, inv2, "", "", False, False)

    return _nova_feature(m, criar, "Padrão linear")


def padrao_circular(features_nomes, quantidade, eixo, angulo=360, igual=True, m=None):
    """Padrão circular. eixo: nome de eixo de referência OU ponto (x,y,z) mm numa face
    cilíndrica/aresta circular (o eixo dela é usado). angulo total se igual=True."""
    m = _m(m)
    nomes = [features_nomes] if isinstance(features_nomes, str) else list(features_nomes)

    def criar():
        limpar(m)
        for i, n in enumerate(nomes):
            selecionar_feature(n, append=i > 0, mark=4, m=m)
        if isinstance(eixo, str):
            selecionar(eixo, "AXIS", True, 1, m)
        else:
            try:
                ent = face_em(*eixo, m=m)
            except RuntimeError:
                ent = aresta_em(*eixo, m=m)
            selecionar_entidade(ent, True, 1, m)
        m.FeatureManager.FeatureCircularPattern4(int(quantidade), deg(angulo), False, "", False, bool(igual), False)

    return _nova_feature(m, criar, "Padrão circular")


def espelhar(features_nomes, plano="direito", m=None):
    """Espelha features num plano ('frontal'|'superior'|'direito'|nome)."""
    m = _m(m)
    nomes = [features_nomes] if isinstance(features_nomes, str) else list(features_nomes)

    def criar():
        limpar(m)
        for i, n in enumerate(nomes):
            selecionar_feature(n, append=i > 0, mark=1, m=m)
        selecionar(nome_plano(plano, m), "PLANE", True, 2, m)
        m.FeatureManager.InsertMirrorFeature2(False, False, False, False, 0)

    return _nova_feature(m, criar, "Espelho")


def casca(espessura, faces_removidas, para_fora=False, m=None):
    """Casca: espessura mm, removendo as faces que contêm os pontos [(x,y,z), ...]."""
    m = _m(m)

    def criar():
        limpar(m)
        for i, p in enumerate(faces_removidas):
            selecionar_entidade(face_em(*p, m=m), i > 0, 1, m)
        m.InsertFeatureShell(mm(espessura), bool(para_fora))

    return _nova_feature(m, criar, "Casca")


# ---------------------------------------------------------------------------
# Faces por descrição (ideia: HarrierPigeon/Solidworks-MCP-Server, MIT)
# ---------------------------------------------------------------------------
_EIXOS = {"+x": (1, 0, 0), "-x": (-1, 0, 0), "+y": (0, 1, 0), "-y": (0, -1, 0), "+z": (0, 0, 1), "-z": (0, 0, -1)}


def _tipo_superficie(s):
    for nome, metodo in (("plano", "IsPlane"), ("cilindro", "IsCylinder"), ("cone", "IsCone"),
                         ("esfera", "IsSphere"), ("toro", "IsTorus")):
        try:
            if call(s, metodo):
                return nome
        except Exception:
            pass
    return "outra"


def _normal_face(f):
    """Ponto na face e normal da FACE (aponta para fora do material)."""
    b = list(f.GetBox)
    c = [(b[k] + b[k + 3]) / 2 for k in range(3)]
    q = list(f.GetClosestPointOn(*c))[:3]
    s = call(f, "GetSurface")
    try:
        # normal da superfície = 3 primeiros valores; FaceInSurfaceSense=True -> face oposta
        n = list(s.EvaluateAtPoint(*q))[0:3]
        if call(f, "FaceInSurfaceSense"):
            n = [-v for v in n]
    except Exception:
        n = None
    return q, n, s


def _info_face(i, f, q=None, n=None, s=None):
    if q is None:
        q, n, s = _normal_face(f)
    tipo = _tipo_superficie(s)
    item = {"face": f"F{i}", "tipo": tipo, "area_mm2": round(call(f, "GetArea") * 1e6, 2),
            "ponto_mm": [round(v * 1000, 3) for v in q]}
    if n:
        item["_normal"] = n
        if tipo == "plano":
            item["normal"] = [round(v, 4) for v in n]
    if tipo == "cilindro":
        cp = list(s.CylinderParams)
        item["raio_mm"] = round(cp[6] * 1000, 3)
        item["eixo"] = [round(v, 4) for v in cp[3:6]]
        item["centro_mm"] = [round(v * 1000, 3) for v in cp[0:3]]
        if n:
            d = [q[k] - cp[k] for k in range(3)]
            al = sum(d[k] * cp[3 + k] for k in range(3))
            radial = [d[k] - al * cp[3 + k] for k in range(3)]
            item["furo"] = sum(n[k] * radial[k] for k in range(3)) < 0  # normal aponta p/ o eixo
    try:
        fe = call(f, "GetFeature")
        item["feature"] = fe.Name if fe else None
    except Exception:
        pass
    return item


def faces_info(m=None):
    """Lista as faces do(s) corpo(s): índice (F#), tipo, área, normal/eixo, raio, feature de
    origem e um ponto na face (mm) pronto para face_em/esboco_na_face/furo."""
    return [_info_face(i, f) for i, f in enumerate(faces(_m(m)))]


def achar_face(orientacao=None, tipo=None, feature=None, raio=None, maior=True, m=None):
    """Acha faces por descrição. orientacao: '+x','-y','+z'... ou 'inclinada' (plana fora dos eixos);
    tipo: 'plano'|'cilindro'|...; feature: nome da feature de origem; raio: mm (±0,05).
    Devolve as faces que batem, da maior para a menor área (ou ao contrário)."""
    res = []
    for it in faces_info(m):
        if tipo and it["tipo"] != tipo:
            continue
        if feature and (it.get("feature") or "").lower() != feature.lower():
            continue
        if raio is not None and abs(it.get("raio_mm", -1e9) - raio) > 0.05:
            continue
        if orientacao:
            n = it.get("normal")
            if n is None:
                continue
            if orientacao == "inclinada":
                if max(abs(v) for v in n) > 0.999:
                    continue
            elif sum(a * b for a, b in zip(n, _EIXOS[orientacao])) < 0.999:
                continue
        it = {k: v for k, v in it.items() if not k.startswith("_")}
        res.append(it)
    return sorted(res, key=lambda x: -x["area_mm2"] if maior else x["area_mm2"])


def _pontos_tela(m=None):
    """Projeção na tela (pixels) das faces voltadas para a câmera + pontos das arestas delas
    (tesselação, 1 chamada por aresta) para calibrar com a imagem."""
    m = _m(m)
    v = call(m, "ActiveView")
    a = list(v.Transform.ArrayData)
    R = [a[0:3], a[3:6], a[6:9]]
    t, s_ = a[9:12], a[12]

    def proj(p):
        return [s_ * sum(p[i] * R[i][j] for i in range(3)) + t[j] for j in range(3)]

    olho = [-R[i][2] for i in range(3)]
    pts, amostras = [], []
    for i, f in enumerate(faces(m)):
        try:
            q, n, s = _normal_face(f)
        except Exception:
            continue
        if not n or sum(n[k] * olho[k] for k in range(3)) <= 0.05:
            continue
        info = _info_face(i, f, q, n, s)
        sx, sy, sz = proj(q)
        pts.append({"face": info["face"], "x": sx, "y": sy, "z": sz,
                    "info": {k: v for k, v in info.items() if not k.startswith("_")}})
        if len(amostras) < 6000:
            for e in list(call(f, "GetEdges") or []):
                try:
                    cv = call(e, "GetCurve")
                    pr = call(e, "GetCurveParams3")
                    tp = list(cv.GetTessPts(2e-4, 1e-3, list(pr.StartPoint)[:3], list(pr.EndPoint)[:3]))
                    for k in range(0, len(tp) - 2, 3):
                        x, y, _ = proj(tp[k:k + 3])
                        amostras.append((x, y))
                except Exception:
                    continue
    caixa_ = list(m.GetPartBox(True)) if call(m, "GetType") == C.swDocPART else list(m.GetBox(0))
    cantos = [proj((x, y, z)) for x in (caixa_[0], caixa_[3]) for y in (caixa_[1], caixa_[4])
              for z in (caixa_[2], caixa_[5])]
    bb = [min(c[0] for c in cantos), min(c[1] for c in cantos), max(c[0] for c in cantos), max(c[1] for c in cantos)]
    return pts, bb, amostras


# ---------------------------------------------------------------------------
# Desenho: vista em corte, lista de materiais, balões
# ---------------------------------------------------------------------------
def _vistas(drw):
    out = []
    v = call(call(drw, "GetFirstView"), "GetNextView")
    while v is not None:
        out.append(v)
        v = call(v, "GetNextView")
    return out


def _vista(drw, nome=None):
    vs = _vistas(drw)
    if not vs:
        raise RuntimeError("O desenho não tem vistas.")
    if nome is None:
        return vs[0]
    for v in vs:
        if v.Name == nome:
            return v
    raise RuntimeError(f"Vista não encontrada: {nome}. Existentes: {[v.Name for v in vs]}")


def _tabelas(drw):
    """Retângulos (m) das tabelas da folha: [x0, y0, x1, y1]."""
    out = []
    for t in list(call(call(drw, "GetFirstView"), "GetTableAnnotations") or []):
        try:
            x, y = list(call(call(t, "GetAnnotation"), "GetPosition"))[:2]
            w = sum(t.GetColumnWidth(c) for c in range(t.ColumnCount))
            h = sum(t.GetRowHeight(r) for r in range(t.RowCount))
            anc = t.AnchorType
            x0 = x - w if anc in (C.swBOMConfigurationAnchor_TopRight, C.swBOMConfigurationAnchor_BottomRight) else x
            y0 = y - h if anc in (C.swBOMConfigurationAnchor_TopRight, C.swBOMConfigurationAnchor_TopLeft) else y
            out.append([x0, y0, x0 + w, y0 + h])
        except Exception:
            pass
    return out


def _obstaculos(drw, ignorar=None):
    return [list(call(v, "GetOutline")) for v in _vistas(drw) if v.Name != ignorar] + _tabelas(drw)


def _livre(r, obst, folga=0.008):
    return all(r[2] + folga < c[0] or r[0] - folga > c[2] or r[3] + folga < c[1] or r[1] - folga > c[3]
               for c in obst)


def _lugar_livre(drw, larg, alt, y_fixo=None, x_fixo=None):
    """Ponto livre na folha (m) para uma vista larg×alt. y_fixo/x_fixo: vista alinhada."""
    sh = call(drw, "GetCurrentSheet")
    p = list(call(sh, "GetProperties2"))
    W, H = p[5], p[6]
    obst = _obstaculos(drw)
    ys = [y_fixo] if y_fixo is not None else [H - 0.02 - alt / 2 - k * 0.01 for k in range(int(H / 0.01))]
    xs = [x_fixo] if x_fixo is not None else [0.02 + larg / 2 + k * 0.01 for k in range(int(W / 0.01))]
    for y in ys:
        for x in xs:
            r = (x - larg / 2, y - alt / 2, x + larg / 2, y + alt / 2)
            if r[0] > 0.005 and r[1] > 0.005 and r[2] < W - 0.005 and r[3] < H - 0.005 and _livre(r, obst):
                return x, y
    return None


def vista_corte(vertical=True, posicao_mm=None, rotulo="A", vista=None, inverter=False, drw=None):
    """Vista em corte total por uma linha vertical (ou horizontal) no centro da vista-mãe,
    deslocada posicao_mm (mm do modelo) se informado. A vista fica alinhada à mãe (como o
    SolidWorks exige) no primeiro espaço livre da mesma linha/coluna."""
    drw = _m(drw)
    pai = _vista(drw, vista)
    o = list(call(pai, "GetOutline"))
    pos = list(pai.Position)
    esc = pai.ScaleDecimal
    larg, alt = o[2] - o[0], o[3] - o[1]
    lugar = _lugar_livre(drw, larg, alt, y_fixo=pos[1]) if vertical else _lugar_livre(drw, larg, alt, x_fixo=pos[0])
    if lugar is None:
        raise RuntimeError("Sem espaço livre alinhado à vista-mãe: aumente o formato da folha "
                           "ou reduza a escala, e tente de novo.")
    drw.ActivateView(pai.Name)
    limpar(drw)
    desl = mm(posicao_mm or 0) * esc
    c = (pos[0] + desl, pos[1]) if vertical else (pos[0], pos[1] + desl)
    if vertical:
        a, b = (c[0], o[1] - 0.005), (c[0], o[3] + 0.005)
    else:
        a, b = (o[0] - 0.005, c[1]), (o[2] + 0.005, c[1])
    sm = drw.SketchManager
    sm.CreateLine((a[0] - pos[0]) / esc, (a[1] - pos[1]) / esc, 0.0, (b[0] - pos[0]) / esc, (b[1] - pos[1]) / esc, 0.0)
    x, y = lugar
    sv = drw.CreateSectionViewAt5(x, y, 0.0, rotulo, C.swCreateSectionView_ChangeDirection if inverter else 0,
                                  NOTHING, 0.0)
    if sv is None:
        raise RuntimeError("Vista em corte não criada: a linha precisa atravessar material dentro da vista.")
    o2 = list(call(sv, "GetOutline"))
    return {"vista": sv.Name, "contorno_mm": [round(v * 1000, 1) for v in o2],
            "sobreposicao": not _livre(o2, _obstaculos(drw, ignorar=sv.Name), folga=0)}


def lista_materiais(tipo="topo", vista=None, drw=None):
    """Lista de materiais num canto livre da folha (prioridade: superior direito).
    tipo: 'topo' | 'pecas' | 'indentada'."""
    drw = _m(drw)
    v = _vista(drw, vista)
    sh = call(drw, "GetCurrentSheet")
    p = list(call(sh, "GetProperties2"))
    W, H = p[5], p[6]
    bt = {"topo": C.swBomType_TopLevelOnly, "pecas": C.swBomType_PartsOnly, "indentada": C.swBomType_Indented}[tipo]
    antes = len(_tabelas(drw))
    v.InsertBomTable4(True, W - 0.01, H - 0.01, C.swBOMConfigurationAnchor_TopRight, bt,
                      v.ReferencedConfiguration, "", False, C.swNumberingType_Detailed, False)
    drw.ForceRebuild3(False)
    tabs = list(call(call(drw, "GetFirstView"), "GetTableAnnotations") or [])
    if len(tabs) <= antes:
        raise RuntimeError("Lista de materiais não criada.")
    t = tabs[-1]
    w = sum(t.GetColumnWidth(c) for c in range(t.ColumnCount))
    h = sum(t.GetRowHeight(r) for r in range(t.RowCount))
    obst = [list(call(x, "GetOutline")) for x in _vistas(drw)]
    canto = "superior direito"
    for nome, (x, y) in (("superior direito", (W - 0.01, H - 0.01)), ("inferior direito", (W - 0.01, 0.01 + h)),
                         ("superior esquerdo", (0.01 + w, H - 0.01)), ("inferior esquerdo", (0.01 + w, 0.01 + h))):
        if _livre((x - w, y - h, x, y), obst):
            call(t, "GetAnnotation").SetPosition2(x, y, 0)
            canto = nome
            break
    else:
        canto = "superior direito (SOBREPOSTA: aumente o formato da folha)"
    call(drw, "GraphicsRedraw2")
    return {"canto": canto, "linhas": [[t.Text(r, c) for c in range(t.ColumnCount)] for r in range(t.RowCount)]}


_FORMATOS = {"A4": ("swDwgPaperA4size", 0.297, 0.210), "A4V": ("swDwgPaperA4sizeVertical", 0.210, 0.297),
             "A3": ("swDwgPaperA3size", 0.420, 0.297), "A2": ("swDwgPaperA2size", 0.594, 0.420),
             "A1": ("swDwgPaperA1size", 0.841, 0.594), "A0": ("swDwgPaperA0size", 1.189, 0.841)}


def formato_folha(formato="A3", escala=None, drw=None):
    """Muda o formato da folha atual ('A4','A4V','A3','A2','A1','A0'); escala opcional (1, 2) = 1:2.
    Mantém o 1º diedro. Útil quando vistas/tabelas não cabem."""
    drw = _m(drw)
    papel, w, h = _FORMATOS[formato.upper()]
    sh = call(drw, "GetCurrentSheet")
    p = list(call(sh, "GetProperties2"))
    e1, e2 = escala if escala else (p[2], p[3])
    sh.SetProperties2(C[papel], int(p[1]), float(e1), float(e2), True, w, h, bool(p[7]))
    drw.ForceRebuild3(False)
    return checar_diedro(drw, corrigir=True)


def baloes(vista=None, drw=None):
    """Balões automáticos na vista (numeração da lista de materiais)."""
    drw = _m(drw)
    v = _vista(drw, vista)
    drw.ActivateView(v.Name)
    limpar(drw)
    drw.Extension.SelectByID2(v.Name, "DRAWINGVIEW", 0, 0, 0, False, 0, NOTHING, 0)
    o = call(drw, "CreateAutoBalloonOptions")
    o.Layout = C.swDetailingBalloonLayout_Square
    o.ReverseDirection = False
    o.IgnoreMultiple = True
    o.InsertMagneticLine = False
    o.LeaderAttachmentToFaces = True
    o.Style = C.swBS_Circular
    o.Size = C.swBF_2Chars
    o.EditBalloons = True
    b = drw.AutoBalloon5(o)
    limpar(drw)
    return {"baloes": len(b) if b else 0}


# ---------------------------------------------------------------------------
# Consulta da API (assinaturas direto do sldworks.tlb instalado)
# ---------------------------------------------------------------------------
_TLB = {}


def assinatura(interface, metodo=None):
    """Parâmetros de um método da API, lidos do sldworks.tlb da sua instalação.
    Ex.: assinatura('IFeatureManager', 'FeatureExtrusion2') ou assinatura('IModelDoc2', 'Insert')
    (sem método exato, lista os que começam com o texto)."""
    if "lib" not in _TLB:
        _TLB["lib"] = pythoncom.LoadTypeLib(os.path.join(call(app(), "GetExecutablePath"), "sldworks.tlb"))
    lib = _TLB["lib"]
    for i in range(lib.GetTypeInfoCount()):
        if lib.GetDocumentation(i)[0].lower() != interface.lower():
            continue
        ti = lib.GetTypeInfo(i)
        ta = ti.GetTypeAttr()
        out = {}
        for j in range(ta.cFuncs):
            nm = ti.GetNames(ti.GetFuncDesc(j).memid)
            if metodo is None or nm[0] == metodo or (nm[0].lower().startswith(metodo.lower())):
                out.setdefault(nm[0], list(nm[1:]))
        if metodo and metodo in out:
            return {metodo: out[metodo]}
        return out
    raise RuntimeError(f"Interface não encontrada: {interface}")


AJUDA = """swh — principais funções (mm / graus):
 Esboço:   esboco('frontal'|'superior'|'direito'|nome) · esboco_na_face(x,y,z) · fechar_esboco()
           linha · linha_centro · polilinha([(x,y)...]) · retangulo_centro(cx,cy,l,a) · retangulo
           circulo(cx,cy,d) · arco(cx,cy,x1,y1,x2,y2) · poligono(cx,cy,d,lados) · oblongo(cx,cy,c,l)
           definir_esboco() -> totalmente definido · status_esboco()
 Features: extrudar(prof, plano_medio, inverter) · cortar(prof|None=passante) · revolucionar(ang)
           furo(tipo, tamanho, [(x,y,z)...], prof) · padrao_linear · padrao_circular · espelhar · casca
           filete(r, [(x,y,z)...]) · chanfro(d, [(x,y,z)...], ang) · chapa_base(esp, r, prof, k) · material(nome)
 Paramétr: variavel(nome[, valor]) · equacao(texto) · equacoes() · cota(nome) · definir_cota(nome, v)
 Seleção:  selecao() · aresta_em(x,y,z) · face_em(x,y,z) · selecionar(nome, tipo) · planos()
           faces_info() · achar_face(orientacao, tipo, feature, raio) · selecionar_feature(nome)
 Montagem: inserir_componente(arq, x,y,z) · componentes() · mate_planos(c1,p1,c2,p2,tipo,dist)
           mate_faces(c1,ponto1,c2,ponto2,tipo,dist) · interferencias() · mate_selecao(tipo) · selecionar_plano_componente(comp, plano)
 Desenho:  criar_desenho(modelo) · checar_diedro(corrigir=True) · vista_corte · lista_materiais · baloes
           formato_folha('A3', escala=(1, 2))
 Outros:   erros_reconstrucao() · caixa() · backup() · modo_rapido() · orientar(vista) · C.<constante>
 API:      assinatura('IFeatureManager', 'FeatureCut4') -> nomes dos parâmetros · enum('swEndConditions_e')
 Toda feature é conferida (erro/volume) e desfeita automaticamente se falhar.
"""
