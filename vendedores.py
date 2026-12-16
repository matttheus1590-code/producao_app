"""Unificação de nomes de vendedores (pedido do Bruno, 16/12/2026).

Na planilha o mesmo vendedor aparece de vários jeitos ("JOSÉ CARLOS", "José Carlos
Esmeraldo", "JOSE", "JOSÉ ESMERALDO"...). Este módulo:
  1. sugere o nome único de cada variante (sugerir_unificacao) — nome mais completo do grupo;
  2. guarda a regra "variante -> nome único" (tabela VendedorAlias) e a aplica sozinha em todo
     Pedido/PedidoOperacao salvo daqui pra frente (listeners em registrar_listeners), pra importação
     de planilha ou digitação nunca recriar a duplicata.
Funções puras (sem Flask) pra dar pra testar.
"""
import difflib
import re
import time
import unicodedata

_PARTICULAS = {"da", "de", "do", "das", "dos", "e"}


def norm_vendedor(valor):
    """Sem acento, maiúsculo, espaços únicos."""
    t = unicodedata.normalize("NFKD", str(valor or "")).encode("ascii", "ignore").decode()
    return re.sub(r"\s+", " ", t).strip().upper()


def _tokens(norm):
    return [t for t in norm.split() if t.lower() not in _PARTICULAS]


def _tok_igual(a, b):
    """Tokens iguais ou quase (erro de digitação: BARRETA/BARRETO, ANDRELI/ANDRIELI)."""
    if a == b:
        return True
    return len(a) >= 5 and len(b) >= 5 and difflib.SequenceMatcher(None, a, b).ratio() >= 0.85


def _cabe_em(curto, longo):
    """True se o nome `curto` é uma forma abreviada de `longo`: mesmo 1º nome e os demais
    tokens aparecem, em ordem, em `longo` ("JOSE" / "JOSE CARLOS" / "JOSE ESMERALDO" cabem em
    "JOSE CARLOS ESMERALDO"). Não casa por sobrenome só ("VITOR" não cabe em "ELIAS VITOR")."""
    if not curto or not longo or not _tok_igual(curto[0], longo[0]):
        return False
    i = 1
    for t in curto[1:]:
        while i < len(longo) and not _tok_igual(t, longo[i]):
            i += 1
        if i >= len(longo):
            return False
        i += 1
    return True


def _pontuacao_exibicao(raw, n):
    """Escolhe a grafia de exibição do nome único: prefere 'Maiúscula Mista' com acento, depois a mais usada."""
    misto = raw != raw.upper() and raw != raw.lower()
    return (misto, raw != unicodedata.normalize("NFKD", raw).encode("ascii", "ignore").decode(), n)


def _titulo(raw):
    partes_orig = raw.strip().split()
    if raw != raw.upper() and raw != raw.lower() and all(p.lower() in _PARTICULAS or p[:1].isupper() for p in partes_orig):
        return raw.strip()  # já está em "Maiúscula Mista" correta
    partes = raw.strip().lower().split()
    return " ".join(p if p in _PARTICULAS else p.capitalize() for p in partes)


def sugerir_unificacao(contagens):
    """`contagens`: {grafia_original: nº de pedidos}. Devolve {grafia_original: (nome_unico, motivo)}
    onde motivo é "" (sem mudança), "unificado" ou "confira" (casou só pelo 1º nome ou por grafia
    parecida — vale o Bruno olhar). Ambíguo (mais de um nome completo diferente) não é unificado."""
    por_norm = {}
    for raw, n in contagens.items():
        k = norm_vendedor(raw)
        if k:
            por_norm.setdefault(k, []).append((raw, n))
    normas = list(por_norm)
    tok = {k: _tokens(k) for k in normas}
    total = {k: sum(n for _, n in por_norm[k]) for k in normas}

    destino = {}
    for k in normas:
        cands = [o for o in normas if o != k and len(tok[o]) >= len(tok[k]) and _cabe_em(tok[k], tok[o])]
        # variantes só de grafia (mesmo nº de tokens): casam se forem "quase iguais"
        if not cands:
            destino[k] = k
            continue
        maior = max(cands, key=lambda o: (len(tok[o]), total[o]))
        # ambíguo: algum candidato não cabe no maior (ex.: "JOÃO" com "JOÃO PEDRO" e "JOÃO CARLOS")
        if any(not _cabe_em(tok[c], tok[maior]) and c != maior for c in cands):
            destino[k] = k
            continue
        destino[k] = maior
    # resolve cadeia: o destino final é o ponto fixo
    for k in normas:
        d, vistos = destino[k], {k}
        while destino[d] != d and d not in vistos:
            vistos.add(d)
            d = destino[d]
        destino[k] = d

    saida = {}
    for k, variantes in por_norm.items():
        d = destino[k]
        grafias = por_norm[d]
        nome_unico = _titulo(max(grafias, key=lambda rn: _pontuacao_exibicao(rn[0], rn[1]))[0])
        for raw, _ in variantes:
            if d == k and norm_vendedor(nome_unico) == k:
                novo = nome_unico if raw.strip() != nome_unico else raw.strip()
                motivo = "" if raw.strip() == nome_unico else "unificado"
            else:
                novo = nome_unico
                motivo = "confira" if (len(tok[k]) < 2 or tok[k] != tok[d][: len(tok[k])]) else "unificado"
            saida[raw] = (novo, motivo)
    return saida


# ----------------------------------------------------------------------------------------------
# Regras gravadas (tabela VendedorAlias) aplicadas a todo pedido salvo
# ----------------------------------------------------------------------------------------------
_CACHE = {"t": 0.0, "mapa": {}}
_TTL = 60.0


def invalidar_cache():
    _CACHE["t"] = 0.0


def _carregar_mapa(conexao, tabela):
    agora = time.monotonic()
    if agora - _CACHE["t"] > _TTL:
        try:
            linhas = conexao.execute(tabela.select()).fetchall()
            _CACHE["mapa"] = {l.alias_norm: l.canonico for l in linhas}
        except Exception:
            _CACHE["mapa"] = {}
        _CACHE["t"] = agora
    return _CACHE["mapa"]


def mapa_aliases(sessao, modelo_alias):
    """{alias normalizado: nome único} direto do banco (sem cache — usado nas telas)."""
    return {a.alias_norm: a.canonico for a in sessao.query(modelo_alias).all()}


def nome_unico(raw, mapa):
    """Nome único para uma grafia (ou ela mesma, se não há regra)."""
    if not raw:
        return raw
    return mapa.get(norm_vendedor(raw), raw)


def registrar_listeners(event, modelos, modelo_alias):
    """Antes de gravar Pedido/PedidoOperacao, troca a grafia do vendedor pelo nome único (se houver regra)."""
    tabela = modelo_alias.__table__

    def _antes(mapper, conexao, alvo):
        v = getattr(alvo, "vendedor", None)
        if not v:
            return
        try:
            novo = nome_unico(v.strip(), _carregar_mapa(conexao, tabela))
        except Exception:
            return
        if novo and novo != v:
            alvo.vendedor = novo

    for m in modelos:
        event.listen(m, "before_insert", _antes)
        event.listen(m, "before_update", _antes)
