"""
swdialogs — lê e responde janelas de diálogo (modais) do SolidWorks SEM usar a API COM.

Funciona mesmo com a thread COM travada esperando o diálogo. Lê os textos tanto de
diálogos clássicos (controles Static) quanto de TaskDialogs modernos (DirectUIHWND, via
acessibilidade/MSAA) e clica botões com BM_CLICK.
Ideia: soheil-mp/solidworks-mcp e ladla90077-web/solidworks-mcp (MIT); implementação própria.
"""

import ctypes
import time
import unicodedata
import uuid

import psutil
import pythoncom
import win32api
import win32con
import win32gui
import win32process

_ROLE_TEXTO = {41, 42}  # ROLE_SYSTEM_STATICTEXT, ROLE_SYSTEM_TEXT
_ROLE_BOTAO = {43}      # ROLE_SYSTEM_PUSHBUTTON (botões desenhados no DirectUI)


class _GUID(ctypes.Structure):
    _fields_ = [("d1", ctypes.c_ulong), ("d2", ctypes.c_ushort), ("d3", ctypes.c_ushort),
                ("d4", ctypes.c_ubyte * 8)]


def _guid(s):
    u = uuid.UUID(s)
    g = _GUID()
    g.d1, g.d2, g.d3 = u.fields[0], u.fields[1], u.fields[2]
    for i, b in enumerate(u.bytes[8:]):
        g.d4[i] = b
    return g


_IID_IACCESSIBLE = _guid("{618736E0-3C3D-11CF-810C-00AA00389B71}")


def _com_mta():
    """COM em modo MTA: não cria janela de mensagens. (STA numa thread que não processa
    mensagens faz o SolidWorks esperar por ela e deixa tudo lento ou travado.)"""
    try:
        pythoncom.CoInitializeEx(pythoncom.COINIT_MULTITHREADED)
    except pythoncom.com_error:
        pass


def _pids_sw():
    return {p.pid for p in psutil.process_iter(["name"])
            if (p.info.get("name") or "").lower() == "sldworks.exe"}


def _texto(hwnd):
    n = win32gui.SendMessage(hwnd, win32con.WM_GETTEXTLENGTH, 0, 0)
    buf = ctypes.create_unicode_buffer(n + 1)
    ctypes.windll.user32.SendMessageW(hwnd, win32con.WM_GETTEXT, n + 1, buf)
    return buf.value


def _acc(hwnd):
    p = ctypes.c_void_p()
    ctypes.oledll.oleacc.AccessibleObjectFromWindow(hwnd, 0xFFFFFFFC, ctypes.byref(_IID_IACCESSIBLE),
                                                    ctypes.byref(p))
    return pythoncom.ObjectFromAddress(p.value, pythoncom.IID_IDispatch)


def _prop(o, nome, *args):
    return o.Invoke(o.GetIDsOfNames(nome), 0, pythoncom.DISPATCH_PROPERTYGET, 1, *args)


def _textos_directui(hwnd):
    """Textos e botões de um TaskDialog (DirectUIHWND) via acessibilidade."""
    textos, botoes = [], []
    try:
        raiz = _acc(hwnd)
        n = _prop(raiz, "accChildCount")
        for i in range(1, n + 1):
            try:
                ch = _prop(raiz, "accChild", i)
                if ch is None or isinstance(ch, int):
                    nome, papel = _prop(raiz, "accName", i), _prop(raiz, "accRole", i)
                else:
                    o = ch.QueryInterface(pythoncom.IID_IDispatch)
                    nome, papel = _prop(o, "accName", 0), _prop(o, "accRole", 0)
            except Exception:
                continue
            if not nome:
                continue
            if papel in _ROLE_TEXTO:
                textos.append(nome)
            elif papel in _ROLE_BOTAO:
                botoes.append(nome)
    except Exception:
        pass
    return textos, botoes


def _norm(s):
    s = (s or "").replace("&", "").strip().lower()
    return "".join(c for c in unicodedata.normalize("NFD", s) if unicodedata.category(c) != "Mn")


def listar():
    """Diálogos visíveis do SolidWorks: [{id, titulo, textos, botoes, caixas_marcacao}]."""
    _com_mta()
    pids = _pids_sw()
    saida = []

    def cb(h, _):
        try:
            if not win32gui.IsWindowVisible(h) or win32gui.GetClassName(h) != "#32770":
                return True
            if win32process.GetWindowThreadProcessId(h)[1] not in pids:
                return True
            textos, botoes, caixas = [], [], []

            def ccb(c, _):
                try:
                    if not win32gui.IsWindowVisible(c):
                        return True
                    cls = win32gui.GetClassName(c)
                    if cls == "Button":
                        t = _texto(c)
                        if not t:
                            return True
                        estilo = win32gui.GetWindowLong(c, win32con.GWL_STYLE) & 0xF
                        if estilo in (win32con.BS_CHECKBOX, win32con.BS_AUTOCHECKBOX,
                                      win32con.BS_3STATE, win32con.BS_AUTO3STATE):
                            marcado = win32gui.SendMessage(c, win32con.BM_GETCHECK, 0, 0) == 1
                            caixas.append({"texto": t.replace("&", ""), "marcada": marcado})
                        elif estilo in (win32con.BS_RADIOBUTTON, win32con.BS_AUTORADIOBUTTON):
                            marcado = win32gui.SendMessage(c, win32con.BM_GETCHECK, 0, 0) == 1
                            caixas.append({"texto": t.replace("&", ""), "marcada": marcado, "opcao": True})
                        elif estilo != win32con.BS_GROUPBOX:
                            botoes.append(t.replace("&", ""))
                    elif cls in ("Static", "Edit", "RichEdit20W", "RichEdit50W"):
                        t = _texto(c).strip()
                        if t:
                            textos.append(t)
                    elif cls == "DirectUIHWND":
                        t2, b2 = _textos_directui(c)
                        textos.extend(t2)
                        botoes.extend(b for b in b2 if b not in botoes)
                except Exception:
                    pass
                return True

            win32gui.EnumChildWindows(h, ccb, None)
            saida.append({"id": h, "titulo": win32gui.GetWindowText(h), "textos": textos,
                          "botoes": botoes, "caixas_marcacao": caixas})
        except Exception:
            pass
        return True

    win32gui.EnumWindows(cb, None)
    return saida


def responder(botao, dialogo_id=None, esperar_s=3.0):
    """Clica no botão (texto, sem diferenciar acentos/maiúsculas) do diálogo indicado
    (ou do único aberto). Devolve o que restou aberto depois."""
    _com_mta()
    abertos = listar()
    if not abertos:
        raise RuntimeError("Nenhum diálogo do SolidWorks aberto.")
    if dialogo_id is None:
        if len(abertos) > 1:
            raise RuntimeError("Há mais de um diálogo aberto: informe dialogo_id. "
                               f"Abertos: {[(d['id'], d['titulo']) for d in abertos]}")
        alvo = abertos[0]["id"]
    else:
        alvo = int(dialogo_id)
        if alvo not in [d["id"] for d in abertos]:
            raise RuntimeError(f"Diálogo {alvo} não está aberto.")
    desejado = _norm(botao)
    achados = []

    def ccb(c, _):
        if win32gui.GetClassName(c) == "Button" and win32gui.IsWindowVisible(c):
            if _norm(_texto(c)) == desejado:
                achados.append(c)
        return True

    win32gui.EnumChildWindows(alvo, ccb, None)
    if not achados:
        d = next(x for x in abertos if x["id"] == alvo)
        raise RuntimeError(f"Botão '{botao}' não encontrado. Botões: {d['botoes']}")
    if not win32gui.IsWindowEnabled(achados[0]):
        raise RuntimeError(f"Botão '{botao}' está desabilitado.")
    win32api.PostMessage(achados[0], win32con.BM_CLICK, 0, 0)
    fim = time.time() + esperar_s
    while time.time() < fim and win32gui.IsWindow(alvo) and win32gui.IsWindowVisible(alvo):
        time.sleep(0.2)
    return {"clicado": botao, "dialogo_fechou": not (win32gui.IsWindow(alvo) and win32gui.IsWindowVisible(alvo)),
            "ainda_abertos": listar()}


def marcar(texto_caixa, marcada=True, dialogo_id=None):
    """Marca/desmarca uma caixa de seleção do diálogo (ex.: 'Não mostrar novamente')."""
    abertos = listar()
    alvo = int(dialogo_id) if dialogo_id else (abertos[0]["id"] if len(abertos) == 1 else None)
    if alvo is None:
        raise RuntimeError("Informe dialogo_id.")
    desejado = _norm(texto_caixa)
    feito = []

    def ccb(c, _):
        if win32gui.GetClassName(c) == "Button" and _norm(_texto(c)) == desejado:
            atual = win32gui.SendMessage(c, win32con.BM_GETCHECK, 0, 0) == 1
            if atual != bool(marcada):
                win32api.PostMessage(c, win32con.BM_CLICK, 0, 0)
            feito.append(True)
        return True

    win32gui.EnumChildWindows(alvo, ccb, None)
    if not feito:
        raise RuntimeError(f"Caixa '{texto_caixa}' não encontrada.")
    return {"caixa": texto_caixa, "marcada": bool(marcada)}
