"""PLANTA 360° (Bruno, 02/12/2026): representação visual 3D da fábrica, só leitura.

Este módulo não conhece Flask nem banco: guarda o cadastro das áreas e a regra única de status
(normal / atenção / crítico). Os números vêm das mesmas funções que já alimentam Estações, Expedição,
Qualidade e P&D (ver `_planta360_dados` em app.py) — nada é recalculado por outra regra.

Layout (esboço do Bruno): galpão da esquerda, de cima para baixo — Projeto Especial, Corte de Espuma,
Espumagem, Expedição + Qualidade; galpão da direita — Metalmecânica / Pig Mandril / Sobressalentes de Borracha,
Silicone, PU; bloco administrativo à parte — PCP e P&D. A posição de cada área na cena fica em
static/js/planta360.js (mesmos ids daqui).
"""

# Acima deste % de itens atrasados na fila, a área fica CRÍTICA; com 1 atraso ou mais já é ATENÇÃO.
LIMITE_CRITICO_PCT = 20.0

STATUS = ("normal", "atencao", "critico")
STATUS_ROTULO = {"normal": "Normal", "atencao": "Atenção", "critico": "Crítico", "sem_dados": "Sem dados"}

# id -> dados fixos da área. `estacao` = nome GRAVADO da estação (ESTACOES em models.py);
# `fonte` diz de onde vêm os números; `endpoint`/`args` é o módulo aberto no clique.
AREAS = [
    {"id": "projeto_especial", "rotulo": "Projetos Especiais", "fonte": "estacao", "estacao": "PROJETO ESPECIAL"},
    {"id": "corte", "rotulo": "Corte de Espuma", "fonte": "estacao", "estacao": "CORTE"},
    {"id": "espumagem", "rotulo": "Espumagem", "fonte": "estacao", "estacao": "ESPUMAGEM"},
    {"id": "expedicao", "rotulo": "Expedição e Logística", "fonte": "expedicao"},
    {"id": "qualidade", "rotulo": "Qualidade", "fonte": "qualidade"},
    {"id": "metalmecanica", "rotulo": "Sobressalentes Metalmecânica", "fonte": "estacao", "estacao": "SOBRESSALENTE METAL MECANICA"},
    {"id": "pig_mandril", "rotulo": "PIG Mandril", "fonte": "estacao", "estacao": "MANDRIL"},
    {"id": "borracha", "rotulo": "Sobressalentes Borracha", "fonte": "estacao", "estacao": "SOBRESSALENTE BORRACHA"},
    {"id": "silicone", "rotulo": "Silicone", "fonte": "estacao", "estacao": "SILICONE"},
    {"id": "pu", "rotulo": "PU", "fonte": "estacao", "estacao": "PU"},
    {"id": "pcp", "rotulo": "PCP / Planejamento", "fonte": "pcp"},
    {"id": "pd", "rotulo": "P&D", "fonte": "pd"},
]

PAPEIS_COM_ACESSO = ("ADMIN", "PCP", "GESTAO", "LIDER")


def classificar(abertos, atrasados, limite_pct=LIMITE_CRITICO_PCT):
    """Regra única: nada atrasado = normal; algum atraso = atenção; mais de `limite_pct`% da fila atrasada = crítico."""
    abertos, atrasados = int(abertos or 0), int(atrasados or 0)
    if atrasados <= 0:
        return "normal"
    abertos = max(abertos, atrasados)   # atrasado sem fila registrada = 100% atrasado
    return "critico" if 100.0 * atrasados / abertos > limite_pct else "atencao"


def pior_status(*status):
    ordem = {"sem_dados": -1, "normal": 0, "atencao": 1, "critico": 2}
    return max(status, key=lambda s: ordem.get(s, -1)) if status else "sem_dados"


# ---------------------------------------------------------------------------------------------
# Mini gestão de risco de prazo de entrega (Bruno, 02/12/2026) — mostrada em cada janela da PLANTA 360°.
# Regra única, em dias; mexa só aqui para mudar a sensibilidade.
# ---------------------------------------------------------------------------------------------
DIAS_RISCO_LIBERACAO = 3    # liberação prevista (PCP) em até 3 dias = risco
DIAS_RISCO_ENTREGA = 7      # entrega ao cliente em até 7 dias (e ainda não liberado) = risco
DIAS_RISCO_RNC = 7          # prazo da ação corretiva da RNC em até 7 dias = risco
DIAS_RISCO_PD = 14          # previsão do projeto de P&D em até 14 dias (e menos de 70% pronto) = risco

EMOJI_CLASSE = {"atrasado": "🔴", "risco": "🟡", "sem_data": "⚪", "ok": "🟢", "liberado": "✅"}


def _dias_txt(d, hoje_txt, futuro_txt):
    return hoje_txt if d <= 0 else futuro_txt.format(d=d)


def classe_prazo(prev, ent, hoje, concluido=False):
    """Classifica UM item/pedido pelo prazo. `prev` = liberação prevista (PCP), `ent` = entrega ao cliente.
    Devolve {"r": classe, "m": motivo curto, "k": [tipos de alerta], "d": dias (atraso ou antecedência)}.
    Classes: liberado (verde bandeira) · atrasado (vermelho) · risco (amarelo) · sem_data (cinza) · ok."""
    if concluido:
        return {"r": "liberado", "m": "Liberado", "k": [], "d": 0}
    if prev and prev < hoje:
        d = (hoje - prev).days
        return {"r": "atrasado", "m": f"Liberação vencida há {d} d", "k": ["lib_vencida"], "d": d}
    if ent and ent < hoje:
        d = (hoje - ent).days
        return {"r": "atrasado", "m": f"Entrega ao cliente vencida há {d} d", "k": ["ent_vencida"], "d": d}
    ks, motivos, dd = [], [], 0
    if prev and ent and prev > ent:
        ks.append("lib_depois_entrega"); dd = max(dd, (prev - ent).days)
        motivos.append(f"Liberação ({prev:%d/%m}) depois da entrega ({ent:%d/%m})")
    if prev and (prev - hoje).days <= DIAS_RISCO_LIBERACAO:
        d = (prev - hoje).days
        ks.append("lib_proxima"); dd = max(dd, d)
        motivos.append(_dias_txt(d, "Libera hoje", "Libera em {d} d"))
    if ent and (ent - hoje).days <= DIAS_RISCO_ENTREGA:
        d = (ent - hoje).days
        ks.append("ent_proxima"); dd = max(dd, d)
        motivos.append(_dias_txt(d, "Entrega ao cliente hoje", "Entrega ao cliente em {d} d"))
    if ks:
        return {"r": "risco", "m": " · ".join(motivos), "k": ks, "d": dd}
    if not prev:
        return {"r": "sem_data", "m": "Sem data de liberação", "k": ["sem_data"], "d": 0}
    return {"r": "ok", "m": "No prazo", "k": [], "d": (prev - hoje).days}


# tipo de alerta -> (nível, ícone, texto). {n} {itens} {pvs} {pior}
MENSAGENS = {
    "lib_vencida": ("critico", "🚨", "{n} {itens} com liberação vencida — mais antigo: {pior}"),
    "ent_vencida": ("critico", "🚨", "{n} {itens} com entrega ao cliente vencida — mais antigo: {pior}"),
    "parado_critico": ("critico", "🚨", "{n} {itens} parados há 5 dias ou mais na expedição — mais antigo: {pior}"),
    "rnc_vencida": ("critico", "🚨", "{n} {itens} com ação corretiva vencida — mais antiga: {pior}"),
    "pd_atrasado": ("critico", "🚨", "{n} {itens} atrasados — mais atrasado: {pior}"),
    "lib_depois_entrega": ("atencao", "⚠️", "{n} {itens} com liberação prevista DEPOIS da entrega ao cliente — renegociar prazo ({pvs})"),
    "lib_proxima": ("atencao", "⏰", f"{{n}} {{itens}} para liberar em até {DIAS_RISCO_LIBERACAO} dias ({{pvs}})"),
    "ent_proxima": ("atencao", "📅", f"{{n}} {{itens}} com entrega ao cliente em até {DIAS_RISCO_ENTREGA} dias ({{pvs}})"),
    "parado_atencao": ("atencao", "⚠️", "{n} {itens} parados de 2 a 4 dias na expedição ({pvs})"),
    "sem_nf": ("atencao", "🧾", "{n} {itens} parados sem nota fiscal — faturar ({pvs})"),
    "rnc_proxima": ("atencao", "⏰", f"{{n}} {{itens}} com ação corretiva vencendo em até {DIAS_RISCO_RNC} dias ({{pvs}})"),
    "pd_proximo": ("atencao", "⏰", f"{{n}} {{itens}} com previsão em até {DIAS_RISCO_PD} dias e menos de 70% prontos ({{pvs}})"),
    "sem_data": ("info", "📝", "{n} {itens} sem data de liberação prevista — o PCP precisa informar ({pvs})"),
    "rnc_sem_prazo": ("info", "📝", "{n} {itens} sem prazo de ação corretiva ({pvs})"),
    "pd_sem_data": ("info", "📝", "{n} {itens} sem previsão de conclusão ({pvs})"),
}
_ORDEM_NIVEL = {"critico": 0, "atencao": 1, "info": 2}


def brl(valor):
    return "R$ " + "{:,.2f}".format(valor or 0).replace(",", "X").replace(".", ",").replace("X", ".")


def resumo_risco(linhas, unidade=("item", "itens"), limite_pct=LIMITE_CRITICO_PCT, rotulo_valor="em risco"):
    """Resumo do mini painel de risco. `linhas` = lista de dicts {"r","k","d","p"(identificação),"v"(valor, opcional)}."""
    cont = {"atrasado": 0, "risco": 0, "sem_data": 0, "ok": 0, "liberado": 0}
    for l in linhas:
        cont[l["r"]] = cont.get(l["r"], 0) + 1
    total = len(linhas)
    abertos = total - cont["liberado"]
    pct = round(100.0 * cont["atrasado"] / abertos, 1) if abertos else 0.0
    if cont["atrasado"] == 0 and cont["risco"] == 0 and cont["sem_data"] == 0:
        nivel, humor, titulo = "ok", "😊", "Tudo no prazo"
    elif cont["atrasado"] == 0 and cont["risco"] == 0:
        nivel, humor, titulo = "atencao", "🙂", "Em dia, mas faltam datas"
    elif cont["atrasado"] == 0:
        nivel, humor, titulo = "atencao", "😐", "Atenção: prazos apertando"
    elif pct <= limite_pct:
        nivel, humor, titulo = "atencao", "😟", "Preocupante: há atrasos"
    else:
        nivel, humor, titulo = "critico", "😡", "Crítico: muitos atrasos"
    alertas = []
    for tipo, (niv, icone, texto) in MENSAGENS.items():
        sel = sorted((l for l in linhas if tipo in l.get("k", [])), key=lambda l: -(l.get("d") or 0))
        if not sel:
            continue
        pior = sel[0]
        pvs = ", ".join(str(l.get("p")) for l in sel[:4]) + ("…" if len(sel) > 4 else "")
        itens = unidade[0] if len(sel) == 1 else unidade[1]
        alertas.append({"nivel": niv, "icone": icone, "tipo": tipo, "n": len(sel),
                        "texto": texto.format(n=len(sel), itens=itens, pvs=pvs, pior=f"{pior.get('p')} ({pior.get('d') or 0} d)")})
    if nivel == "critico":
        alertas.insert(0, {"nivel": "critico", "icone": "🔥", "tipo": "pct", "n": cont["atrasado"],
                           "texto": f"{pct:.0f}% dos itens em aberto estão atrasados (limite crítico: {limite_pct:.0f}%)"})
    valor = sum((l.get("v") or 0) for l in linhas if l["r"] in ("atrasado", "risco"))
    if valor:
        alertas.append({"nivel": "atencao", "icone": "💰", "tipo": "valor", "n": 0, "texto": f"{brl(valor)} {rotulo_valor}"})
    alertas.sort(key=lambda a: _ORDEM_NIVEL.get(a["nivel"], 9))
    if not alertas:
        alertas = [{"nivel": "ok", "icone": "✅", "tipo": "ok", "n": 0, "texto": "Nenhum alerta: tudo dentro do prazo."}]
    return {"nivel": nivel, "humor": humor, "titulo": titulo, "total": total, "contagem": cont, "pct_atraso": pct,
            "valor_risco": round(valor, 2), "alertas": alertas}
