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
