from calendar import monthrange
from datetime import date, datetime, timedelta

from flask_login import UserMixin
from werkzeug.security import check_password_hash, generate_password_hash

from extensions import db

# ---------------------------------------------------------------------------
# Opções fixas usadas nos formulários (dropdowns). Ajuste livremente aqui —
# o resto do sistema lê sempre destas listas.
# ---------------------------------------------------------------------------
ESTACOES = [
    "CORTE",
    "MANDRIL",
    "ESPUMAGEM",
    "SILICONE",
    # "PU" representa aqui a estação "SOBRESSALENTE PU" da planilha de
    # controle (pedido do Bruno, 03/09/2026: "considere exatamente as mesmas
    # estações da planilha") — mantido com este nome de propósito, sem virar
    # "SOBRESSALENTE PU", porque RDIM_ESTACOES_OPCOES (Qualidade, que não
    # pode ser tocado) já espera literalmente "PU" pra liberar inspeção RDIM.
    "PU",
    "SOBRESSALENTE METAL MECANICA",
    "SOBRESSALENTE BORRACHA",
    "MANUTENÇÃO",
    "PROJETO ESPECIAL",
    "OUTROS",
]
# "REFORMA" e "REVENDA" saíram da lista de vez (pedido do Bruno, 03/09/2026,
# em duas etapas: primeiro só desativadas no cadastro — junto com a
# reconciliação com a planilha de controle — depois, no mesmo dia, excluídas
# de verdade a pedido explícito dele). Ver _organizar_estacoes_03_09_2026 em
# app.py — como ItemPedido.estacao é texto solto (sem FK, ver docstring de
# Estacao), excluir a linha do cadastro não quebra nenhum pedido antigo que
# porventura tenha usado esses nomes.
# "MANUTENÇÃO / DEVOLUÇÃO" virou só "MANUTENÇÃO" (mesmo pedido, 03/09/2026)
# — _organizar_estacoes_03_09_2026 renomeia tanto o cadastro quanto qualquer
# ItemPedido.estacao já gravado com o nome antigo.

# Rótulos de exibição usados SÓ na tela de monitoramento de Estações
# (/estacoes, ver ESTACOES_GRUPOS_MONITORAMENTO e a rota estacoes_lista/
# estacao_kanban em app.py) — pedido do Bruno (03/09/2026). O nome
# GRAVADO/oficial da estação (cadastro, dropdowns de pedido, Listagem Geral,
# Consulta Pedido etc.) continua o de ESTACOES acima; só o texto mostrado
# nessa tela específica muda. "MANDRIL" em especial NUNCA pode virar "PIG
# MANDRIL" de verdade no valor gravado — RDIM_ESTACOES_OPCOES (Qualidade, que
# não pode ser tocado) depende do texto exato "MANDRIL" pra liberar inspeção
# RDIM; renomear o valor de verdade quebraria esse fluxo mesmo sem tocar em
# nenhum arquivo de Qualidade. Mesma lógica (mais leve) pra "Corte de
# Espumas" e "Sobressalente Itens em Borracha" — o Bruno não pediu
# explicitamente pra renomear essas duas em todo o site, só descreveu como
# quer que apareçam nessa tela.
ESTACOES_ROTULOS_EXIBICAO = {
    "CORTE": "Corte de Espumas",
    "MANDRIL": "Pig Mandril",
    "SOBRESSALENTE BORRACHA": "Sobressalente Itens em Borracha",
}


def rotulo_estacao(nome):
    """Nome "bonito" de exibição de uma estação (ver ESTACOES_ROTULOS_EXIBICAO)
    — devolve o próprio nome quando não há rótulo especial cadastrado."""
    return ESTACOES_ROTULOS_EXIBICAO.get(nome, nome)


# 3 colunas fixas da tela de monitoramento /estacoes (pedido do Bruno,
# 03/09/2026: "quero esse espaço bem intuitivo, didático e claro" — líderes,
# PCP e gestores usam essa tela pra acompanhar a fila/criticidade/lead time
# de cada estação de um jeito rápido, agrupado por processo). Estação ativa
# no cadastro que não aparecer em nenhuma lista abaixo cai numa coluna extra
# "Outras estações" (ver estacoes_lista em app.py) — nunca some em silêncio.
ESTACOES_GRUPOS_MONITORAMENTO = [
    {"titulo": "Espumagem/Silicone", "estacoes": ["ESPUMAGEM", "CORTE", "SILICONE"]},
    {"titulo": "Poliuretano Cast", "estacoes": ["PU", "MANDRIL"]},
    {
        "titulo": "Outros",
        "estacoes": [
            "SOBRESSALENTE METAL MECANICA",
            "SOBRESSALENTE BORRACHA",
            "MANUTENÇÃO",
            "PROJETO ESPECIAL",
            "OUTROS",
        ],
    },
]

STATUS_OPCOES = ["PENDENTE", "EM TRATATIVA", "ANDAMENTO", "FINALIZADO"]

# Status de CHÃO DE FÁBRICA — usado só no Kanban da tela Estações. Pedido do
# Bruno (25/08/2026): só 3 colunas, lidas DIRETO de status_producao (o mesmo
# campo "confiável" que a Listagem Geral usa) — antes esse status era
# calculado a partir de inicio_inspecao/termino_inspecao/liberacao_faturamento,
# datas que na prática quase nunca são preenchidas (a planilha de referência
# nem tem essas colunas), então itens já FINALIZADO na Listagem apareciam como
# "Pendente" no Kanban. Ver ItemPedido.status_chao (abaixo) — não duplica
# nenhum campo novo, só lê status_producao com um rótulo diferente.
STATUS_CHAO_OPCOES = ["PENDENTE", "EM_PRODUCAO", "FINALIZADO"]
STATUS_CHAO_LABELS = {
    "PENDENTE": "Pendente",
    "EM_PRODUCAO": "Em produção",
    "FINALIZADO": "Finalizado",
}
STATUS_CHAO_CORES = {
    "PENDENTE": "secondary",
    "EM_PRODUCAO": "primary",
    "FINALIZADO": "success",
}

# Região de cada UF, usada só para o filtro "Região" da listagem — a planilha
# original não tem uma coluna de região separada, então agrupamos a partir do
# estado (Pedido.estado) já existente.
REGIAO_POR_UF = {
    "AC": "Norte", "AP": "Norte", "AM": "Norte", "PA": "Norte", "RO": "Norte", "RR": "Norte", "TO": "Norte",
    "AL": "Nordeste", "BA": "Nordeste", "CE": "Nordeste", "MA": "Nordeste", "PB": "Nordeste",
    "PE": "Nordeste", "PI": "Nordeste", "RN": "Nordeste", "SE": "Nordeste",
    "DF": "Centro-Oeste", "GO": "Centro-Oeste", "MT": "Centro-Oeste", "MS": "Centro-Oeste",
    "ES": "Sudeste", "MG": "Sudeste", "RJ": "Sudeste", "SP": "Sudeste",
    "PR": "Sul", "RS": "Sul", "SC": "Sul",
}
REGIOES_OPCOES = ["Norte", "Nordeste", "Centro-Oeste", "Sudeste", "Sul"]
UFS_BRASIL = sorted(REGIAO_POR_UF.keys())

# Cadastro "Lead time Transportadora" (pedido do Bruno, 11/09/2026): prazo de
# entrega por UF/modalidade, pra simular frete saindo de Pindamonhangaba-SP.
LEAD_TIME_MODALIDADE_OPCOES = ["Rodoviário", "Aéreo"]
LEAD_TIME_UNIDADE_OPCOES = ["Dias úteis", "Horas"]

PRIORIDADE_OPCOES = ["BAIXA", "MÉDIA", "ALTA"]

FRETE_OPCOES = ["CIF", "FOB", "SEM FRETE", "EXPORTAÇÃO", "OUTRO"]

STATUS_CORES = {
    "PENDENTE": "secondary",
    "EM TRATATIVA": "warning",
    "ANDAMENTO": "info",
    "FINALIZADO": "success",
}

PRIORIDADE_CORES = {
    "BAIXA": "secondary",
    "MÉDIA": "info",
    "ALTA": "danger",
}

# Pedido do Bruno (01/09/2026): na tela de Novo Pedido (Gestão Produção),
# "Tipo de pedido" e "Status do pedido (informações)" — dois campos
# comerciais de Gestão Operação preenchidos já na inclusão — deixam de ser
# texto livre e viram listas fechadas, pra padronizar o que é digitado (e,
# no caso do status, colorir igual às outras badges de status do sistema).
GO_TIPO_PEDIDO_OPCOES = ["Pedido Padrão", "Reforma", "Serviço", "Emergencial"]

GO_STATUS_PEDIDO_INFO_OPCOES = ["OK", "EM TRATATIVA", "PENDENTE"]

GO_STATUS_PEDIDO_INFO_CORES = {
    "OK": "success",
    "EM TRATATIVA": "warning",
    "PENDENTE": "danger",
}

# ---------------------------------------------------------------------------
# Semáforo de prazo: compara a liberação prevista com hoje.
#   verde    -> ainda falta bastante tempo
#   amarelo  -> vencendo (dentro de PRAZO_ALERTA_DIAS dias)
#   vermelho -> já passou do prazo
#   cinza    -> não dá pra saber (sem data prevista, ou item já finalizado)
# ---------------------------------------------------------------------------
PRAZO_ALERTA_DIAS = 3  # ajuste este número se quiser um limite diferente de "vencendo"

SEMAFORO_CORES = {"verde": "success", "amarelo": "warning", "vermelho": "danger", "cinza": "secondary"}
SEMAFORO_LABELS = {"verde": "No prazo", "amarelo": "Vencendo", "vermelho": "Atrasado", "cinza": "Sem prazo"}
_SEMAFORO_PRIORIDADE = {"vermelho": 0, "amarelo": 1, "verde": 2, "cinza": 3}  # menor = mais urgente

# ---------------------------------------------------------------------------
# Gestão Operação (Fase 13) — meta mínima de OTD (On-Time Delivery), pedida
# pelo Bruno. Ajuste este número se a meta mudar — todo o resto lê daqui.
# ---------------------------------------------------------------------------
GO_OTD_META_PERCENTUAL = 78

# ---------------------------------------------------------------------------
# Qualidade — RNC (Relatório de Não Conformidade). Vieram da planilha
# "Controle RNC" que o Bruno enviou (aba "Listas"), servem só como sugestão
# nos <select> dos formulários — o campo no banco é texto livre (String), não
# um Enum, porque a própria planilha original do Bruno já tinha valores fora
# dessas listas em alguns RNCs reais (ex.: "Documental (OP)" no Tipo de NC).
# Controle 100% manual, então o sistema nunca deve travar/rejeitar um valor
# digitado que não esteja aqui — só oferecer como atalho.
# ---------------------------------------------------------------------------
RNC_EMITENTE_OPCOES = ["Qualidade", "Engenharia", "Produção"]
RNC_SETOR_OPCOES = ["Qualidade", "Engenharia", "Produção", "Metrologia", "Almoxarifado"]
RNC_ORIGEM_OPCOES = [
    "Inspeção Interna",
    "Reclamação de Cliente",
    "Auditoria Interna",
    "Auditoria Externa",
    "Reunião Análise Crítica da Direção",
]
RNC_LOCAL_SETOR_OPCOES = [
    "PU", "Usinagem", "Montagem", "Solda", "Pintura", "Almoxarifado",
    "Expedição", "Recebimento", "Metrologia", "Injeção", "PCP", "Mecânica", "Espumagem",
]
RNC_TIPO_NC_OPCOES = [
    "Dimensional",
    "Dureza / Material",
    "Visual / Estética",
    "Funcional",
    "Documentação",
    "Embalagem",
    "Identificação / Rastreabilidade",
    "Processo",
    "Fornecedor",
    "Outro",
]
RNC_SEVERIDADE_OPCOES = ["Crítica", "Maior", "Menor"]
RNC_FERRAMENTA_ANALISE_OPCOES = [
    "5 Porquês", "Ishikawa (Espinha de Peixe)", "Pareto", "FMEA", "Diagrama de Dispersão", "Outro",
]
RNC_DISPOSICAO_OPCOES = [
    "Retrabalhar", "Reparar", "Uso sob Concessão", "Devolução ao Fornecedor", "Sucatear", "Reciclar",
]
RNC_STATUS_ACAO_OPCOES = ["Não Iniciada", "Em Andamento", "Concluída", "Atrasada"]
RNC_EFICACIA_OPCOES = ["Eficaz", "Não Eficaz", "Pendente"]
RNC_SIM_NAO_OPCOES = ["Sim", "Não"]
RNC_STATUS_GERAL_OPCOES = [
    "Aberto", "Em Análise", "Em Ação Corretiva", "Aguardando Verificação", "Fechado", "Cancelado",
]
RNC_STATUS_GERAL_ABERTOS = ["Aberto", "Em Análise", "Em Ação Corretiva", "Aguardando Verificação"]

RNC_SEVERIDADE_CORES = {"Crítica": "danger", "Maior": "warning", "Menor": "secondary"}
RNC_STATUS_GERAL_CORES = {
    "Aberto": "danger",
    "Em Análise": "warning",
    "Em Ação Corretiva": "info",
    "Aguardando Verificação": "primary",
    "Fechado": "success",
    "Cancelado": "secondary",
}
RNC_EFICACIA_CORES = {"Eficaz": "success", "Não Eficaz": "danger", "Pendente": "secondary"}

# ---------------------------------------------------------------------------
# Qualidade — Inspeção Final / RDIM (Relatório de Inspeção Dimensional e
# Dureza), pedido do Bruno em 02/09/2026. Digitaliza a inspeção final hoje
# feita em planilha/papel nas estações MANDRIL, PU e SILICONE. Diferente da
# RNC (que não tem FK com nada), a InspecaoFinal usa FK real pra ItemPedido —
# "OP", nesta base, É o próprio ItemPedido (o sistema nunca teve um número de
# Ordem de Produção separado; confirmado por busca completa no código antes
# de desenhar esta área).
# ---------------------------------------------------------------------------
RDIM_ESTACOES_OPCOES = ["MANDRIL", "PU", "SILICONE"]

RDIM_RESULTADO_OPCOES = ["APROVADO", "REPROVADO", "APROVADO_COM_DESVIO"]
RDIM_RESULTADO_LABELS = {
    "APROVADO": "Aprovado",
    "REPROVADO": "Reprovado",
    "APROVADO_COM_DESVIO": "Aprovado com desvio",
}
RDIM_RESULTADO_CORES = {"APROVADO": "success", "REPROVADO": "danger", "APROVADO_COM_DESVIO": "warning"}

RDIM_INSPECAO_VISUAL_OPCOES = ["OK", "Não OK"]

# Nasce da própria distinção que o modelo oficial já faz na aprovação com
# desvio ("Estético" vs. "Dimensional/Dureza") — é o que alimenta "principais
# tipos de desvio" e "ranking de causas" no dashboard.
RDIM_CATEGORIA_DESVIO_OPCOES = ["Dimensional", "Dureza", "Estético/Visual", "Outro"]

# Subcategoria — pedido do Bruno (02/09/2026, depois de já usar a área):
# mais granular que a categoria acima, aponta exatamente QUAL característica
# desviou (alimenta "principais características do desvio" no dashboard).
RDIM_SUBCATEGORIA_DESVIO_OPCOES = [
    "Espessura", "Diâmetro Externo", "Diâmetro Interno", "Comprimento", "Deformação/Ranhura",
]

# Sugestões pré-preenchidas na tela de Nova Inspeção — o operador pode editar,
# remover ou adicionar outras (grandeza é texto livre em RdimMedicao), então
# esta lista não trava nada, só acelera o preenchimento.
RDIM_GRANDEZAS_PADRAO = [
    "Diâmetro Externo (mm)",
    "Diâmetro Interno (mm)",
    "Espessura/Altura (mm)",
    "Dureza Shore A",
]

# Tipo de produto a ser inspecionado — pedido do Bruno (11/09/2026, RDIM Fase
# 5): Discos e FlexPig (HLFlex/Discflex) continuam no modelo já existente
# (categoria/subcategoria de desvio + apontamento peça a peça, acima); PIG
# LBD/LUN/SUPERFLEX é montado por vários componentes (disco selo, disco guia,
# bumper etc.) e o desvio precisa ser apontado POR COMPONENTE, não só pro lote
# como um todo — daí a tela de Nova Inspeção mudar de modelo conforme este
# campo (ver RDIM_COMPONENTE_LBD_OPCOES/RdimComponenteDesvio abaixo). Default
# "DISCOS" no formulário (não no banco: inspeções antigas ficam com esse
# campo em branco, não é feito backfill).
RDIM_TIPO_PRODUTO_OPCOES = ["DISCOS", "FLEXPIG", "PIG_LBD_LUN_SUPERFLEX"]
RDIM_TIPO_PRODUTO_LABELS = {
    "DISCOS": "Discos",
    "FLEXPIG": "FlexPig (HLFlex/Discflex)",
    "PIG_LBD_LUN_SUPERFLEX": "PIG LBD/LUN/SUPERFLEX",
}

# Componentes do PIG LBD/LUN/SUPERFLEX — lista fechada passada pelo Bruno
# (11/09/2026): "preciso apontar desvios... porém o desvio se encontra
# somente no disco selo e não no disco guia... quero a possibilidade de
# inserir para a inspeção e apontamento somente o componente em específico".
# Ordem preservada exatamente como o Bruno mandou (usada também pra ordenar
# a tela de Nova Inspeção e o dashboard).
RDIM_COMPONENTE_LBD_OPCOES = [
    "DISCO SELO",
    "DISCO GUIA",
    "DISCO ESPAÇADOR",
    "BUMPER",
    "ESCOVA ELC (AÇO CARBONO)",
    "ESCOVA PP (POLIPROPILENO)",
    "PLACA CALIBRADORA",
    "CINTA MAGNÉTICA",
    "COPO PISTÃO",
    "COPO CÔNICO",
    "EIXO PU",
]

# ---------------------------------------------------------------------------
# P&D — Pesquisa e Desenvolvimento (Fase 14, 01/09/2026). Nova área pedida
# pelo Bruno: "Central de Gestão de Projetos de Desenvolvimento, Inovação e
# Melhoria", usada principalmente por ele (Coordenador de Operações
# Industriais) e por Gustavo Fugita (Líder de P&D/Desenvolvimento).
# ---------------------------------------------------------------------------
PD_CATEGORIA_OPCOES = [
    "Inovação",
    "Redução de custos",
    "Desenvolvimento de matéria-prima",
    "Desenvolvimento de produto",
    "Desenvolvimento tecnológico",
    "Desenvolvimento de fornecedor",
    "Melhoria de processo",
    "Melhoria de qualidade",
    "Novas soluções",
    "Projetos específicos para clientes",
]

# Ciclo de vida padrão pedido pelo Bruno — pode "andar pra trás" (ex.: Teste
# reprovado -> volta pra Desenvolvimento -> novo Teste), o que é permitido
# livremente (etapa_atual é só um texto de lista, não uma máquina de estados
# travada) — cada mudança de etapa gera uma linha em HistoricoAlteracao.
PD_ETAPA_OPCOES = [
    "Ideia", "Planejamento", "Desenvolvimento", "Teste",
    "Validação", "Homologação", "Implementação", "Concluído",
]
PD_ETAPA_CORES = {
    "Ideia": "secondary",
    "Planejamento": "info",
    "Desenvolvimento": "primary",
    "Teste": "warning",
    "Validação": "warning",
    "Homologação": "info",
    "Implementação": "primary",
    "Concluído": "success",
}

# "Resultado esperado" é multi-seleção (o Bruno listou várias opções que um
# projeto pode combinar ao mesmo tempo) — guardado como texto único (lista
# separada por "; "), no mesmo espírito dos campos de texto livre do resto
# do app: simples de somar/buscar, sem precisar de tabela auxiliar nova.
PD_RESULTADO_ESPERADO_OPCOES = [
    "Redução de custo",
    "Aumento de produtividade",
    "Melhoria de qualidade",
    "Redução de desperdício",
    "Redução de lead time",
    "Ganho tecnológico",
    "Novo produto",
    "Substituição de matéria-prima",
    "Desenvolvimento de fornecedor",
    "Outros",
]

PD_TIPO_EVENTO_OPCOES = [
    "Visita a fornecedor", "Visita a cliente", "Reunião técnica",
    "Reunião interna", "Validação", "Homologação",
]

# Status de cada Teste — cores e emoji seguem exatamente o que o Bruno pediu
# (🟡🔵🟣🟢🔴🟠), usados juntos (emoji + badge) nos templates.
PD_TESTE_RESULTADO_OPCOES = [
    "Planejado", "Agendado", "Realizado", "Aprovado", "Reprovado", "Novo teste necessário",
]
PD_TESTE_RESULTADO_INFO = {
    "Planejado": {"emoji": "🟡", "cor": "warning"},
    "Agendado": {"emoji": "🔵", "cor": "info"},
    "Realizado": {"emoji": "🟣", "cor": "primary"},
    "Aprovado": {"emoji": "🟢", "cor": "success"},
    "Reprovado": {"emoji": "🔴", "cor": "danger"},
    "Novo teste necessário": {"emoji": "🟠", "cor": "warning"},
}

_MESES_ABREV_PCP = ["JAN", "FEV", "MAR", "ABR", "MAI", "JUN", "JUL", "AGO", "SET", "OUT", "NOV", "DEZ"]


def gerar_semanas_pcp(meses_atras=1, meses_frente=6, hoje=None):
    """Gera as opções de "semana" pro campo Término Semanal PCP, no mesmo
    formato usado na planilha importada: "SEMANA NN / MÊS / ANO" — onde a
    semana do mês é ceil(dia/7) (semana 1 = dias 1-7, semana 2 = 8-14, ...,
    semana 5 = 29-31). Cobre de `meses_atras` meses atrás até `meses_frente`
    meses à frente do mês atual, sempre em ordem cronológica (útil tanto pro
    dropdown do formulário quanto pra ordenar o gráfico de projeção do Painel).
    """
    hoje = hoje or date.today()
    ano, mes = hoje.year, hoje.month
    mes -= meses_atras
    while mes <= 0:
        mes += 12
        ano -= 1

    opcoes = []
    for _ in range(meses_atras + meses_frente + 1):
        dias_no_mes = monthrange(ano, mes)[1]
        n_semanas = -(-dias_no_mes // 7)  # ceil(dias_no_mes / 7)
        for semana in range(1, n_semanas + 1):
            opcoes.append(f"SEMANA {semana:02d} / {_MESES_ABREV_PCP[mes - 1]} / {ano}")
        mes += 1
        if mes > 12:
            mes = 1
            ano += 1
    return opcoes


def _primeira_quarta(ano, mes):
    d = date(ano, mes, 1)
    return d + timedelta(days=(2 - d.weekday()) % 7)


def domingo_semana_01(ano, mes):
    """Domingo que abre a SEMANA 01 do planejamento PCP do mês.

    Regra do Bruno (30/10/2026): a semana de trabalho (segunda a sexta)
    pertence ao mês em que cai a QUARTA-FEIRA — i.e., o mês que tem 3 dos 5
    dias úteis (seg-qua num mês e qui-sex no outro => mês da segunda/quarta).
    Logo a semana 01 do mês é a que contém a 1ª quarta-feira do mês, e a
    janela (domingo a sábado) começa 3 dias antes dessa quarta. Isso dá 4 ou
    5 semanas por mês (nov/26 = 4, dez/26 = 5, jan/27 = 4, mar/27 = 5...)."""
    return _primeira_quarta(ano, mes) - timedelta(days=3)


def numero_semanas_pcp(ano, mes):
    """4 ou 5: quantas quartas-feiras o mês tem (= quantas semanas PCP)."""
    q = _primeira_quarta(ano, mes)
    return 5 if q.day + 28 <= monthrange(ano, mes)[1] else 4


def semanas_pcp_do_mes(ano, mes):
    """[(n, domingo, sábado)] das semanas PCP oficiais do mês (regra da quarta;
    semanas de domingo a sábado, pedido do Bruno 30/10/2026: 01/11 a 07/11 =
    SEMANA 01/NOV, 29/11 a 05/12 = SEMANA 01/DEZ)."""
    dom1 = domingo_semana_01(ano, mes)
    return [
        (n, dom1 + timedelta(days=7 * (n - 1)), dom1 + timedelta(days=7 * (n - 1) + 6))
        for n in range(1, numero_semanas_pcp(ano, mes) + 1)
    ]


_MESES_EXT_PCP = ["JANEIRO", "FEVEREIRO", "MARÇO", "ABRIL", "MAIO", "JUNHO", "JULHO",
                  "AGOSTO", "SETEMBRO", "OUTUBRO", "NOVEMBRO", "DEZEMBRO"]


def semanas_pcp_agrupadas(inicio=(2026, 1), fim=(2027, 12), hoje=None):
    """Lista do dropdown "Planejamento semanal (PCP)", organizada por mês:
    [{"titulo": "NOVEMBRO/26 — 4 semanas", "semanas": [{"valor": "SEMANA 01 / NOV / 2026",
    "texto": "Semana 01 · 02/11 a 06/11"}, ...]}, ...] em ordem cronológica.
    `fim` se estende sozinho se hoje + 6 meses passar de dez/2027."""
    hoje = hoje or date.today()
    ano, mes = inicio
    fa, fm = fim
    lim = (hoje.year * 12 + hoje.month - 1) + 6
    if lim > fa * 12 + fm - 1:
        fa, fm = divmod(lim, 12)
        fm += 1
    grupos = []
    while (ano, mes) <= (fa, fm):
        sem = semanas_pcp_do_mes(ano, mes)
        grupos.append({
            "ano": ano,
            "titulo": f"{_MESES_EXT_PCP[mes - 1]}/{str(ano)[2:]} — {len(sem)} semanas",
            "semanas": [
                {"valor": f"SEMANA {n:02d} / {_MESES_ABREV_PCP[mes - 1]} / {ano}",
                 "texto": f"Semana {n:02d} · {ini.strftime('%d/%m')} a {fim_.strftime('%d/%m')}"}
                for n, ini, fim_ in sem
            ],
        })
        mes += 1
        if mes > 12:
            mes, ano = 1, ano + 1
    return grupos


def semaforo_prazo(liberacao_prevista, finalizado=False, hoje=None):
    """Retorna (cor, dias) comparando a liberação prevista com hoje.

    dias negativo = atrasado; dias positivo = quanto falta.
    """
    hoje = hoje or date.today()
    if finalizado or not liberacao_prevista:
        return ("cinza", None)
    dias = (liberacao_prevista - hoje).days
    if dias < 0:
        return ("vermelho", dias)
    if dias <= PRAZO_ALERTA_DIAS:
        return ("amarelo", dias)
    return ("verde", dias)


class Usuario(UserMixin, db.Model):
    __tablename__ = "usuarios"

    id = db.Column(db.Integer, primary_key=True)
    nome = db.Column(db.String(120), nullable=False)
    username = db.Column(db.String(80), unique=True, nullable=False)
    senha_hash = db.Column(db.String(255), nullable=False)

    # ---- Papéis de acesso (ADMIN / PCP / LIDER / GESTAO) ----
    # ADMIN e PCP podem cadastrar/editar pedidos e programação.
    # LIDER só edita a produção da própria estação (campo "setor").
    # GESTAO acompanha tudo, mas não edita pedidos/produção.
    role = db.Column(db.String(20), nullable=False, default="PCP")
    setor = db.Column(db.String(40), nullable=True)  # usado só quando role == "LIDER"
    ativo = db.Column(db.Boolean, nullable=False, default=True)
    # Só para role == "EXECUTIVO" (executivo de vendas, 16/12/2026): nome(s) do
    # vendedor como aparece em Pedido.vendedor / PedidoOperacao.vendedor —
    # vários nomes separados por ";" (ex.: "JOÃO SILVA; JOAO S."). É o que
    # limita a carteira dele aos próprios pedidos.
    vendedor_vinculo = db.Column(db.String(300), nullable=True)
    # Último acesso (18/12/2026): horário (Brasília, sem fuso) do último login e da última
    # atividade no sistema. "Online" = atividade nos últimos minutos (ver app.py).
    ultimo_login = db.Column(db.DateTime, nullable=True)
    ultimo_acesso = db.Column(db.DateTime, nullable=True)
    # True quando ultimo_acesso NÃO é um acesso medido e sim a última atividade encontrada no
    # histórico antigo do sistema (alterações, apontamentos…), usada para quem já usava o app
    # antes do registro de acesso existir. Vira False no primeiro acesso medido.
    acesso_estimado = db.Column(db.Boolean, nullable=True)

    def set_senha(self, senha):
        self.senha_hash = generate_password_hash(senha)

    def checar_senha(self, senha):
        return check_password_hash(self.senha_hash, senha)

    @property
    def is_active(self):
        # Sobrescreve o padrão do Flask-Login (que assume sempre True) para que
        # usuários desativados não consigam mais entrar, sem precisar apagá-los.
        return self.ativo


class VendedorAlias(db.Model):
    """Regra de unificação de vendedor (16/12/2026): grafia -> nome único. Aplicada sozinha a todo
    Pedido/PedidoOperacao salvo (ver vendedores.registrar_listeners), pra planilha/digitação nunca
    recriar a duplicata ("JOSE", "JOSÉ CARLOS" -> "José Carlos Esmeraldo")."""

    __tablename__ = "vendedor_aliases"

    id = db.Column(db.Integer, primary_key=True)
    alias_norm = db.Column(db.String(200), unique=True, nullable=False)  # grafia sem acento/maiúscula
    canonico = db.Column(db.String(120), nullable=False)                  # nome único
    criado_em = db.Column(db.DateTime, default=datetime.utcnow)


class Estacao(db.Model):
    """Estação de produção — antes era só uma lista fixa (ESTACOES) em Python,
    agora é uma tabela de verdade, o que permite ordenar, desativar e (no
    futuro) guardar meta de lead time por estação sem mexer em código.

    Os itens continuam guardando a estação pelo NOME (ItemPedido.estacao é
    texto, não uma chave estrangeira) — assim nenhum pedido existente perde a
    referência quando esta tabela é criada."""

    __tablename__ = "estacoes"

    id = db.Column(db.Integer, primary_key=True)
    nome = db.Column(db.String(40), unique=True, nullable=False)
    ordem_exibicao = db.Column(db.Integer, nullable=False, default=0)
    meta_lead_time_dias = db.Column(db.Integer, nullable=True)
    ativo = db.Column(db.Boolean, nullable=False, default=True)


class ColaboradorPlanta(db.Model):
    """Quadro de colaboradores mostrado como avatares na PLANTA 360° (05/10/2026).
    `area` = id da área da planta (ver colaboradores_planta.AREAS_COLAB); `lider` = destaque (capacete dourado)."""

    __tablename__ = "colaboradores_planta"

    id = db.Column(db.Integer, primary_key=True)
    nome = db.Column(db.String(120), nullable=False)
    area = db.Column(db.String(40), nullable=False, default="geral")
    lider = db.Column(db.Boolean, nullable=False, default=False)
    ordem = db.Column(db.Integer, nullable=False, default=0)
    criado_em = db.Column(db.DateTime, default=datetime.utcnow)


class Transportadora(db.Model):
    """Cadastro de transportadoras — dado 100% novo, não existe nada parecido
    na planilha original (só o "Modelo Frete"/incoterm, que é outra coisa)."""

    __tablename__ = "transportadoras"

    id = db.Column(db.Integer, primary_key=True)
    nome = db.Column(db.String(120), unique=True, nullable=False)
    ativo = db.Column(db.Boolean, nullable=False, default=True)


class LeadTimeTransportadora(db.Model):
    """Cadastro "Lead time Transportadora" (pedido do Bruno, 11/09/2026): uma
    tabela de referência de prazo de entrega por UF/modalidade — ele mandou
    uma tabela de um parceiro logístico (saindo de São Paulo capital) e pediu
    pra cadastrar/parametrizar tudo aqui, simulando frete saindo de
    Pindamonhangaba-SP. Ele avisou que tem "outra ideia" pra usar isso em
    breve — por isso 1 linha por UF/modalidade (não texto solto agrupado por
    região como na tabela original), pra dar pra consultar/calcular
    automaticamente depois sem precisar remodelar.

    `regiao` é sempre derivada de `uf` via REGIAO_POR_UF (nunca digitada à
    mão), pra nunca divergir. `prazo_maximo` fica None quando o prazo é um
    valor fixo (não faixa) — só as 3 linhas de faixa da tabela original
    (RJ/SP, MG/ES e SC/PR/RS por Rodoviário) usam os dois campos."""

    __tablename__ = "lead_time_transportadora"
    __table_args__ = (
        db.UniqueConstraint("origem", "uf", "modalidade", name="uq_lead_time_transportadora_rota"),
    )

    id = db.Column(db.Integer, primary_key=True)
    origem = db.Column(db.String(120), nullable=False, default="Pindamonhangaba - SP")
    uf = db.Column(db.String(2), nullable=False)
    regiao = db.Column(db.String(20), nullable=False)
    modalidade = db.Column(db.String(20), nullable=False)
    prazo_minimo = db.Column(db.Float, nullable=False)
    prazo_maximo = db.Column(db.Float, nullable=True)
    unidade_prazo = db.Column(db.String(20), nullable=False, default="Dias úteis")
    observacao = db.Column(db.String(200), nullable=True)
    ativo = db.Column(db.Boolean, nullable=False, default=True)

    @property
    def prazo_formatado(self):
        def fmt(n):
            return str(int(n)) if float(n).is_integer() else str(n).replace(".", ",")

        sufixo = "h" if self.unidade_prazo == "Horas" else None
        if sufixo:
            if self.prazo_maximo and self.prazo_maximo != self.prazo_minimo:
                return f"{fmt(self.prazo_minimo)}{sufixo} – {fmt(self.prazo_maximo)}{sufixo}"
            return f"{fmt(self.prazo_minimo)}{sufixo}"
        if self.prazo_maximo and self.prazo_maximo != self.prazo_minimo:
            return f"{fmt(self.prazo_minimo)} – {fmt(self.prazo_maximo)} dias úteis"
        rotulo = "dia útil" if self.prazo_minimo == 1 else "dias úteis"
        return f"{fmt(self.prazo_minimo)} {rotulo}"


class LeadTimeProducao(db.Model):
    """Lead time PARAMETRIZADO de produção por Produto + Estação (pedido do
    Bruno, 11/09/2026) — base pra comparar "prazo comercial x parametrizado"
    (Simulado A, na Gestão de Risco) sem depender do PCP já ter planejado o
    pedido, e pra futuramente alimentar a Torre de Controle/simulador "E SE".

    O "LT padrão" aqui é o parâmetro OFICIAL definido pela operação. O
    histórico real (média/melhor/pior/tendência) NUNCA é guardado nesta
    tabela — é sempre CALCULADO AO VIVO a partir das OPs finalizadas (ver
    _estatisticas_lead_time_producao em app.py), assim nunca fica
    desatualizado e não precisa de job/cron pra recalcular.

    `produto` é texto livre (não existe catálogo de produto no sistema —
    ItemPedido.descricao_produto também é texto livre) e casa por "contém"
    (ILIKE) com a descrição real dos itens, igual ao padrão de busca já
    usado no resto do sistema — não exige digitação idêntica.

    `estacao_id` aponta pra Estacao de verdade (dropdown no formulário),
    diferente de ItemPedido.estacao (que é só texto) — como esta é uma
    tabela nova de cadastro (não uma alteração em tabela existente), dá pra
    usar FK de verdade sem risco pra dados já gravados."""

    __tablename__ = "lead_time_producao"
    __table_args__ = (
        db.UniqueConstraint("produto", "estacao_id", name="uq_lead_time_producao_produto_estacao"),
    )

    id = db.Column(db.Integer, primary_key=True)
    produto = db.Column(db.String(120), nullable=False)
    familia = db.Column(db.String(60), nullable=True)
    estacao_id = db.Column(db.Integer, db.ForeignKey("estacoes.id"), nullable=False)
    lt_padrao_dias = db.Column(db.Float, nullable=False)
    # Snapshot do nome (sobrevive se o usuário for desativado depois) — mesmo
    # padrão de HistoricoAlteracao.usuario_nome.
    responsavel_revisao = db.Column(db.String(120), nullable=True)
    data_ultima_revisao = db.Column(db.Date, nullable=True)
    ativo = db.Column(db.Boolean, nullable=False, default=True)
    criado_em = db.Column(db.DateTime, default=datetime.utcnow)
    atualizado_em = db.Column(db.DateTime, default=datetime.utcnow, onupdate=datetime.utcnow)

    @property
    def estacao(self):
        return db.session.get(Estacao, self.estacao_id)


class LeadTimeProducaoHistorico(db.Model):
    """Histórico de revisão do LT padrão de produção (pedido do Bruno,
    11/09/2026 — item 4: "registrar valor anterior, novo valor, data,
    responsável e motivo da alteração"). Tabela dedicada, não reaproveita
    HistoricoAlteracao (usado em runtime bem mais amplo, pedido/item) porque
    aqui o motivo da alteração é parte central do fluxo de revisão."""

    __tablename__ = "lead_time_producao_historico"

    id = db.Column(db.Integer, primary_key=True)
    lead_time_producao_id = db.Column(db.Integer, db.ForeignKey("lead_time_producao.id"), nullable=False)
    valor_anterior = db.Column(db.Float, nullable=True)
    valor_novo = db.Column(db.Float, nullable=False)
    motivo = db.Column(db.String(300), nullable=True)
    usuario_nome = db.Column(db.String(120), nullable=True)
    criado_em = db.Column(db.DateTime, default=datetime.utcnow)


class Pedido(db.Model):
    __tablename__ = "pedidos"

    id = db.Column(db.Integer, primary_key=True)

    # ---------------- Dados BASE (inclusão manual do pedido) ----------------
    data_cliente = db.Column(db.Date, nullable=True)
    data_inclusao_pedido = db.Column(db.Date, nullable=True)
    cliente = db.Column(db.String(200), nullable=False)
    cnpj = db.Column(db.String(30), nullable=True)
    cidade = db.Column(db.String(120), nullable=True)
    estado = db.Column(db.String(60), nullable=True)
    pais = db.Column(db.String(60), nullable=True, default="Brasil")
    frete = db.Column(db.String(30), nullable=True)
    vendedor = db.Column(db.String(120), nullable=True)
    pedido_venda = db.Column(db.String(40), nullable=True)

    # Um pedido pode ter vários produtos diferentes (itens)
    itens = db.relationship(
        "ItemPedido",
        backref="pedido",
        cascade="all, delete-orphan",
        order_by="ItemPedido.id",
    )

    # Todo o histórico de auditoria ligado a este pedido — tanto edições do
    # pedido em si quanto dos itens/inspeções dele, já que
    # HistoricoAlteracao.pedido_id vem preenchido nos três casos (ver
    # comentário na classe HistoricoAlteracao). cascade="all, delete-orphan"
    # (bug corrigido 03/09/2026, pedido do Bruno "não consigo apagar nenhum
    # pedido"): sem isso, excluir_pedido batia em ForeignKeyViolation assim
    # que o pedido tinha qualquer histórico de alteração — ou seja,
    # basicamente todo pedido já editado ao menos uma vez.
    historico = db.relationship(
        "HistoricoAlteracao",
        backref="pedido",
        cascade="all, delete-orphan",
    )

    # ------------- Dados do pedido como um todo -------------
    prioridade = db.Column(db.String(20), default="MÉDIA")
    obs = db.Column(db.Text, nullable=True)

    # Estação, status, datas de produção e RNC ficam em cada ITEM (ItemPedido),
    # já que produtos diferentes do mesmo pedido podem estar em etapas diferentes.

    # ---------------------------------------------------------------------
    # Gestão Operação (Fase 13) — fluxo comercial completo do PEDIDO (não do
    # item), em 4 blocos que espelham a planilha "Gestão de Fluxo Produtivo":
    # Comercial (azul) -> PCP (cinza) -> Logística/NF (amarelo) -> Resultados
    # e OTD (verde). Campos 100% novos e opcionais — não substituem nada que
    # já existe; onde já havia um campo equivalente em Pedido (cliente,
    # vendedor, pedido_venda, data_inclusao_pedido, prioridade, frete, pais,
    # estado, cidade) ele é reaproveitado, não duplicado aqui.
    # ---------------------------------------------------------------------

    # -- Comercial (azul) --
    go_tipo_pedido = db.Column(db.String(60), nullable=True)
    go_contrato = db.Column(db.String(60), nullable=True)
    go_pedido_compra_cliente = db.Column(db.String(60), nullable=True)
    go_proposta = db.Column(db.String(60), nullable=True)
    go_data_solicitada_entrega = db.Column(db.Date, nullable=True)
    go_status_pedido_info = db.Column(db.String(120), nullable=True)
    go_valor_pedido_operacao = db.Column(db.Float, nullable=True)

    # -- PCP (cinza) --
    go_previsao_liberacao_pcp = db.Column(db.Date, nullable=True)
    go_data_efetiva_liberacao_pcp = db.Column(db.Date, nullable=True)
    go_data_solicitada_cliente_retira = db.Column(db.Date, nullable=True)
    go_custo_producao_real = db.Column(db.Float, nullable=True)
    go_termino_semanal_pcp = db.Column(db.String(40), nullable=True)

    # -- Logística / NF (amarelo) --
    go_data_emissao_nf = db.Column(db.Date, nullable=True)
    go_valor_nf_emitida = db.Column(db.Float, nullable=True)
    go_numero_nf = db.Column(db.String(30), nullable=True)
    go_status_logistica = db.Column(db.String(60), nullable=True)
    go_data_pedido_expedido = db.Column(db.Date, nullable=True)
    # Mesmo padrão do ItemPedido.transportadora_id (sem FK de banco de verdade
    # — validado na aplicação, não no banco).
    go_transportadora_id = db.Column(db.Integer, nullable=True)
    go_custo_frete_previsto = db.Column(db.Float, nullable=True)
    go_custo_frete_final = db.Column(db.Float, nullable=True)
    go_custo_frete_sobre_nota = db.Column(db.Float, nullable=True)
    go_data_prevista_entrega = db.Column(db.Date, nullable=True)
    go_data_real_entrega = db.Column(db.Date, nullable=True)

    # -- Resultados / OTD (verde) --
    go_otd_realizado = db.Column(db.String(10), nullable=True)  # "SIM" / "NÃO"
    go_data_solicitada_cliente_final = db.Column(db.Date, nullable=True)
    go_data_entregue_cliente = db.Column(db.Date, nullable=True)
    go_obs_operacao = db.Column(db.Text, nullable=True)
    go_status_final_alinhamento = db.Column(db.String(60), nullable=True)

    criado_em = db.Column(db.DateTime, default=datetime.utcnow)
    atualizado_em = db.Column(db.DateTime, default=datetime.utcnow, onupdate=datetime.utcnow)

    # ---------------------------------------------------------------------
    # Campos 100% calculados — nunca editados diretamente pelo usuário
    # ---------------------------------------------------------------------
    @property
    def valor_total(self):
        return round(sum((item.valor_total for item in self.itens), 0.0), 2)

    @property
    def quantidade_total(self):
        return sum((item.quantidade or 0) for item in self.itens)

    @property
    def descricao_resumo(self):
        """Texto curto para listagens: primeiro produto + contagem dos demais."""
        if not self.itens:
            return "—"
        primeiro = self.itens[0].descricao_produto
        if len(self.itens) > 1:
            return f"{primeiro} (+{len(self.itens) - 1} item(ns))"
        return primeiro

    @property
    def estacao_resumo(self):
        """Texto curto para listagens: estação, ou aviso se os itens estão em estações diferentes."""
        estacoes = {item.estacao for item in self.itens if item.estacao}
        if not estacoes:
            return "—"
        if len(estacoes) == 1:
            return next(iter(estacoes))
        return f"{len(estacoes)} estações"

    @property
    def status_producao(self):
        """Status do pedido como um todo, calculado a partir do status de cada item.

        Regras:
          - Algum item "EM TRATATIVA"          -> pedido "EM TRATATIVA" (precisa de atenção)
          - Todos os itens "FINALIZADO"        -> pedido "FINALIZADO"
          - Todos os itens "PENDENTE"          -> pedido "PENDENTE"
          - Qualquer outra mistura de status   -> pedido "ANDAMENTO"
        """
        if not self.itens:
            return "PENDENTE"
        status_itens = {item.status_producao for item in self.itens}
        if "EM TRATATIVA" in status_itens:
            return "EM TRATATIVA"
        if status_itens == {"FINALIZADO"}:
            return "FINALIZADO"
        if status_itens == {"PENDENTE"}:
            return "PENDENTE"
        return "ANDAMENTO"

    @property
    def lt_comercial_dias(self):
        if self.data_cliente and self.data_inclusao_pedido:
            return (self.data_inclusao_pedido - self.data_cliente).days
        return None

    @property
    def prazo_total_dias(self):
        """Prazo do pedido inteiro: da data do cliente até o item que terminar por último
        (ou até hoje, se ainda tiver item em aberto)."""
        if not self.data_cliente:
            return None
        if self.itens and all(item.termino_inspecao for item in self.itens):
            fim = max(item.termino_inspecao for item in self.itens)
        else:
            fim = date.today()
        return (fim - self.data_cliente).days

    @property
    def semaforo(self):
        """Pior semáforo de prazo entre os itens do pedido (o mais urgente manda)."""
        if not self.itens:
            return ("cinza", None)
        piores = sorted((item.semaforo for item in self.itens), key=lambda s: _SEMAFORO_PRIORIDADE[s[0]])
        return piores[0]

    # ---------------------------------------------------------------------
    # Gestão Operação — calculados, nunca editados diretamente (mesmo padrão
    # de lt_comercial_dias/prazo_total_dias acima).
    # ---------------------------------------------------------------------
    @property
    def go_transportadora(self):
        if not self.go_transportadora_id:
            return None
        return db.session.get(Transportadora, self.go_transportadora_id)

    @property
    def go_lead_time_frete_dias(self):
        """Saída (expedição) até chegada (entrega/coleta real)."""
        if self.go_data_pedido_expedido and self.go_data_real_entrega:
            return (self.go_data_real_entrega - self.go_data_pedido_expedido).days
        return None

    @property
    def go_lead_time_operacao_dias(self):
        """Inclusão do pedido até a entrega efetiva no cliente."""
        if self.data_inclusao_pedido and self.go_data_entregue_cliente:
            return (self.go_data_entregue_cliente - self.data_inclusao_pedido).days
        return None

    @property
    def go_dias_atraso_antecipacao(self):
        """Positivo = entregue depois do solicitado (atraso); negativo = antes (antecipação)."""
        if self.go_data_solicitada_cliente_final and self.go_data_entregue_cliente:
            return (self.go_data_entregue_cliente - self.go_data_solicitada_cliente_final).days
        return None


class ItemPedido(db.Model):
    """Um produto dentro de um pedido. Um pedido pode ter vários itens, e cada
    item avança pela produção de forma independente (estação, status, datas)."""

    __tablename__ = "itens_pedido"

    id = db.Column(db.Integer, primary_key=True)
    pedido_id = db.Column(db.Integer, db.ForeignKey("pedidos.id"), nullable=False)

    descricao_produto = db.Column(db.String(300), nullable=False)
    quantidade = db.Column(db.Float, nullable=False, default=0)
    custo_unitario = db.Column(db.Float, nullable=False, default=0)

    # ------------- Dados PARAMETRIZADOS (evoluem durante a produção deste item) -------------
    estacao = db.Column(db.String(40), nullable=True)
    status_producao = db.Column(db.String(20), default="PENDENTE")
    # quando True, o status foi definido manualmente como "EM TRATATIVA" e o
    # cálculo automático não deve sobrescrevê-lo até que as datas de término existam
    status_manual = db.Column(db.Boolean, default=False)

    inicio_producao = db.Column(db.Date, nullable=True)
    inicio_inspecao = db.Column(db.Date, nullable=True)
    termino_inspecao = db.Column(db.Date, nullable=True)
    liberacao_faturamento = db.Column(db.Date, nullable=True)
    liberacao_prevista = db.Column(db.Date, nullable=True)
    # Preenchida manualmente (não é calculada a partir da liberação prevista
    # nem de nenhuma outra data) — a data em que o item foi liberado de
    # verdade, pra comparar com a liberação prevista.
    liberacao_real = db.Column(db.Date, nullable=True)
    # Preenchido manualmente pelo PCP, junto com a liberação prevista — não é
    # calculado a partir dela. Guarda o rótulo de semana no mesmo formato de
    # gerar_semanas_pcp() (ex.: "SEMANA 03 / AGO / 2026").
    planejamento_semanal = db.Column(db.String(40), nullable=True)

    rnc = db.Column(db.String(120), nullable=True)

    # ------------- Faturamento (dados novos — a planilha original não tinha isso) -------------
    numero_nota_fiscal = db.Column(db.String(30), nullable=True)
    valor_faturado = db.Column(db.Float, nullable=True)

    # ------------- Logística (dados novos) -------------
    # transportadora_id NÃO usa db.ForeignKey de propósito: essa coluna é
    # adicionada numa tabela que já existe (via ALTER TABLE), e SQLite não
    # aplica chave estrangeira de verdade nesse caso — então validamos na
    # aplicação (rota) em vez de depender do banco pra isso.
    transportadora_id = db.Column(db.Integer, nullable=True)
    data_envio = db.Column(db.Date, nullable=True)

    # Carimbo de "última alteração" — o SQLAlchemy atualiza sozinho
    # (onupdate) toda vez que o item é salvo, seja editando o pedido ou
    # clicando em "Avançar" no Kanban das Estações. Usado pra ordenar o
    # Kanban sempre com os itens mais novos/recém movimentados no topo de
    # cada coluna, sem precisar de nenhuma lógica extra no código de rota.
    atualizado_em = db.Column(db.DateTime, default=datetime.utcnow, onupdate=datetime.utcnow)

    @property
    def transportadora(self):
        if not self.transportadora_id:
            return None
        return db.session.get(Transportadora, self.transportadora_id)

    @property
    def valor_faturamento_realizado(self):
        """Valor a considerar como "realizado" no previsto × realizado: usa o
        valor faturado de verdade quando preenchido, senão cai pro valor do
        item (comportamento antigo, antes deste campo existir)."""
        return self.valor_faturado if self.valor_faturado is not None else self.valor_total

    @property
    def valor_total(self):
        return round((self.quantidade or 0) * (self.custo_unitario or 0), 2)

    @property
    def tempo_espera_dias(self):
        if self.pedido and self.pedido.data_inclusao_pedido and self.inicio_producao:
            return (self.inicio_producao - self.pedido.data_inclusao_pedido).days
        return None

    @property
    def lt_producao_dias(self):
        if self.inicio_producao and self.termino_inspecao:
            return (self.termino_inspecao - self.inicio_producao).days
        return None

    @property
    def prazo_total_dias(self):
        if not (self.pedido and self.pedido.data_cliente):
            return None
        fim = self.termino_inspecao or date.today()
        return (fim - self.pedido.data_cliente).days

    @property
    def semaforo(self):
        return semaforo_prazo(self.liberacao_prevista, finalizado=(self.status_producao == "FINALIZADO"))

    @property
    def status_chao(self):
        """Status de chão de fábrica pro Kanban da tela Estações — só 3
        colunas, lidas direto de status_producao (mesmo campo que a Listagem
        Geral usa, então os dois nunca mais divergem). "EM TRATATIVA" entra
        junto com "ANDAMENTO" na coluna "Em produção" — não tem coluna própria
        pra ele no Kanban."""
        if self.status_producao == "FINALIZADO":
            return "FINALIZADO"
        if self.status_producao == "PENDENTE":
            return "PENDENTE"
        return "EM_PRODUCAO"

    def atualizar_status_automatico(self):
        """Recalcula status_producao deste item a partir das datas preenchidas.

        Regras:
          - Término de inspeção + liberação de faturamento preenchidos -> FINALIZADO
          - Início de produção preenchido (mas ainda sem término)      -> ANDAMENTO
          - Nada preenchido                                            -> PENDENTE
          - "EM TRATATIVA" é um estado manual: uma vez selecionado pelo
            usuário ele fica travado até o item ser finalizado.
        """
        if self.termino_inspecao and self.liberacao_faturamento:
            self.status_producao = "FINALIZADO"
            self.status_manual = False
            return

        if self.status_manual and self.status_producao == "EM TRATATIVA":
            return

        if self.inicio_producao:
            self.status_producao = "ANDAMENTO"
        else:
            self.status_producao = "PENDENTE"


class Programacao(db.Model):
    """Um agendamento de produção: "este item vai ser trabalhado na estação X,
    no dia Y". Reprogramar NUNCA sobrescreve a data antiga — marca o registro
    velho como REPROGRAMADA e cria um novo ATIVO, então o histórico de
    reagendamentos fica registrado automaticamente, sem precisar duplicar isso
    no histórico de alterações."""

    __tablename__ = "programacoes"

    id = db.Column(db.Integer, primary_key=True)
    item_pedido_id = db.Column(db.Integer, db.ForeignKey("itens_pedido.id"), nullable=False)
    # cascade="all, delete-orphan" no backref (bug corrigido 03/09/2026, pedido
    # do Bruno "não consigo apagar nenhum pedido"): sem isso, apagar um item
    # com programação (ou o pedido inteiro, via cascade de Pedido.itens)
    # batia em ForeignKeyViolation na hora do commit, porque o item era
    # excluído sem antes excluir as Programacao que ainda apontavam pra ele.
    item = db.relationship("ItemPedido", backref=db.backref("programacoes", cascade="all, delete-orphan"))

    data_programada = db.Column(db.Date, nullable=False)
    estacao = db.Column(db.String(40), nullable=False)  # snapshot — pode divergir do item se ele for reatribuído depois
    prioridade_producao = db.Column(db.String(20), nullable=True)  # independente da prioridade comercial do pedido
    observacao = db.Column(db.Text, nullable=True)

    responsavel_id = db.Column(db.Integer, db.ForeignKey("usuarios.id"), nullable=True)
    responsavel = db.relationship("Usuario", foreign_keys=[responsavel_id])

    status = db.Column(db.String(20), nullable=False, default="ATIVA")  # ATIVA / REPROGRAMADA / CANCELADA

    criado_por_id = db.Column(db.Integer, db.ForeignKey("usuarios.id"), nullable=True)
    criado_por = db.relationship("Usuario", foreign_keys=[criado_por_id])
    criado_em = db.Column(db.DateTime, default=datetime.utcnow)


class PedidoOperacao(db.Model):
    """Gestão Operação — fluxo comercial completo de um pedido (Comercial -> PCP
    -> Logística/NF -> Resultados/OTD). TOTALMENTE INDEPENDENTE de Pedido/ItemPedido
    (Gestão Produção) — tabela própria, id próprio, sem FK nem relação nenhuma com
    a tabela `pedidos`. Cada linha aqui é um pedido comercial, sem a duplicação por
    linha-de-planilha que o histórico legado de Produção tinha.

    Antes (Fase 13) esses mesmos campos viviam como colunas `go_*` dentro de
    `Pedido` — a pedido do Bruno, os dois grupos do site passaram a ser
    independentes um do outro. Essa tabela nasce vazia e é populada uma única vez
    por um backfill a partir dos dados antigos (ver
    _migrar_dados_go_para_pedidos_operacao em app.py); dali em diante, pelo
    formulário "Novo pedido" da Gestão Operação e pelo importador de planilha
    (importar_gestao_operacao.py). Mantém o prefixo "go_" dos campos (mesmo nome de
    antes) só pra minimizar mudança nos templates — não tem mais nenhum significado
    de "coluna extra dentro de Pedido".
    """

    __tablename__ = "pedidos_operacao"

    id = db.Column(db.Integer, primary_key=True)

    # ---------------- Identidade do pedido (antes era reaproveitada de Pedido) ----------------
    pedido_venda = db.Column(db.String(40), nullable=True)
    cliente = db.Column(db.String(200), nullable=False)
    vendedor = db.Column(db.String(120), nullable=True)
    data_inclusao_pedido = db.Column(db.Date, nullable=True)
    prioridade = db.Column(db.String(20), default="MÉDIA")  # Criticidade
    frete = db.Column(db.String(30), nullable=True)
    pais = db.Column(db.String(60), nullable=True, default="Brasil")
    estado = db.Column(db.String(60), nullable=True)
    cidade = db.Column(db.String(120), nullable=True)

    # -- Comercial (azul) --
    go_tipo_pedido = db.Column(db.String(60), nullable=True)
    go_contrato = db.Column(db.String(60), nullable=True)
    go_pedido_compra_cliente = db.Column(db.String(60), nullable=True)
    go_proposta = db.Column(db.String(60), nullable=True)
    go_data_solicitada_entrega = db.Column(db.Date, nullable=True)
    go_status_pedido_info = db.Column(db.String(120), nullable=True)
    go_valor_pedido_operacao = db.Column(db.Float, nullable=True)

    # -- PCP (cinza) --
    go_previsao_liberacao_pcp = db.Column(db.Date, nullable=True)
    go_data_efetiva_liberacao_pcp = db.Column(db.Date, nullable=True)
    go_data_solicitada_cliente_retira = db.Column(db.Date, nullable=True)
    go_custo_producao_real = db.Column(db.Float, nullable=True)
    go_termino_semanal_pcp = db.Column(db.String(40), nullable=True)

    # -- Logística / NF (amarelo) --
    go_data_emissao_nf = db.Column(db.Date, nullable=True)
    go_valor_nf_emitida = db.Column(db.Float, nullable=True)
    go_numero_nf = db.Column(db.String(30), nullable=True)
    go_status_logistica = db.Column(db.String(60), nullable=True)
    # Aposentado do formulário em 23/09/2026 (feature Expedição/Logística — pedido do
    # Bruno): campo livre digitado à mão, substituído pelo Kanban de 3 colunas
    # automáticas + pelos campos estruturados abaixo. Coluna mantida (sem DROP) só
    # por causa do histórico já gravado; nenhum ponto novo do app escreve nela.
    go_data_prevista_coleta = db.Column(db.Date, nullable=True)  # "Expectativa de Coleta/Embarque"
    go_data_pedido_expedido = db.Column(db.Date, nullable=True)
    # Mesmo padrão do ItemPedido.transportadora_id — sem FK de banco de verdade,
    # validado na aplicação.
    go_transportadora_id = db.Column(db.Integer, nullable=True)
    go_custo_frete_previsto = db.Column(db.Float, nullable=True)
    go_custo_frete_final = db.Column(db.Float, nullable=True)
    go_custo_frete_sobre_nota = db.Column(db.Float, nullable=True)
    go_data_prevista_entrega = db.Column(db.Date, nullable=True)
    go_data_real_entrega = db.Column(db.Date, nullable=True)

    # -- Resultados / OTD (verde) --
    go_otd_realizado = db.Column(db.String(10), nullable=True)  # "SIM" / "NÃO"
    go_data_solicitada_cliente_final = db.Column(db.Date, nullable=True)
    go_data_entregue_cliente = db.Column(db.Date, nullable=True)
    go_obs_operacao = db.Column(db.Text, nullable=True)
    # Baixa manual (Bruno, 12/11/2026): quando preenchida, Expedição/Entrega reais do pedido valem
    # o que foi lançado na baixa e a sincronização com a Logística NÃO as sobrescreve.
    go_baixa_manual_em = db.Column(db.DateTime, nullable=True)
    go_baixa_manual_por = db.Column(db.String(120), nullable=True)
    # Embarque manual (Bruno, 12/11/2026): Expedição real lançada por pessoa enquanto a Logística ainda
    # não registrou. Vale até a Logística mandar a data dela (aí a dela assume e a marca some).
    go_embarque_manual_em = db.Column(db.DateTime, nullable=True)
    go_embarque_manual_por = db.Column(db.String(120), nullable=True)
    go_status_final_alinhamento = db.Column(db.String(60), nullable=True)

    criado_em = db.Column(db.DateTime, default=datetime.utcnow)
    atualizado_em = db.Column(db.DateTime, default=datetime.utcnow, onupdate=datetime.utcnow)

    # ---------------------------------------------------------------------
    # Calculados — mesmo padrão de Pedido, nunca editados diretamente.
    # ---------------------------------------------------------------------
    @property
    def go_transportadora(self):
        if not self.go_transportadora_id:
            return None
        return db.session.get(Transportadora, self.go_transportadora_id)

    @property
    def go_lead_time_frete_dias(self):
        """Saída (expedição) até chegada (entrega/coleta real)."""
        if self.go_data_pedido_expedido and self.go_data_real_entrega:
            return (self.go_data_real_entrega - self.go_data_pedido_expedido).days
        return None

    @property
    def go_lead_time_operacao_dias(self):
        """Inclusão do pedido até a entrega efetiva no cliente."""
        if self.data_inclusao_pedido and self.go_data_entregue_cliente:
            return (self.go_data_entregue_cliente - self.data_inclusao_pedido).days
        return None

    @property
    def go_dias_atraso_antecipacao(self):
        """Positivo = entregue depois do solicitado (atraso); negativo = antes (antecipação)."""
        if self.go_data_solicitada_cliente_final and self.go_data_entregue_cliente:
            return (self.go_data_entregue_cliente - self.go_data_solicitada_cliente_final).days
        return None

    @property
    def go_custo_total(self):
        """Custo produção + custo frete final — pedido do Bruno (03/09/2026,
        planilha "Gestão de Fluxo Produtivo"): lá existe uma coluna "CUSTO
        TOTAL = PRODUÇÃO + HH + FRETE" na aba Resultados. Não existe HH ainda
        no site (a coluna correspondente na planilha está sempre vazia), e
        conferimos que esta soma bate 100% com o "CUSTO TOTAL" da planilha
        nas linhas em que os dois existem — então fica como propriedade
        calculada (nunca gravada), igual a go_lead_time_frete_dias, em vez de
        um campo próprio: sempre em dia com go_custo_producao_real/
        go_custo_frete_final, sem precisar sincronizar um terceiro valor.
        None só quando os dois lados estão vazios (não dá pra distinguir
        "custo zero" de "sem dado")."""
        if self.go_custo_producao_real is None and self.go_custo_frete_final is None:
            return None
        return (self.go_custo_producao_real or 0) + (self.go_custo_frete_final or 0)

    @property
    def prazo_total_dias_corridos(self):
        """Prazo total combinado com o cliente, em dias corridos: da inclusão
        do pedido até a data solicitada de entrega (bloco Comercial) — usado
        na tela "Listagem Geral" de Gestão Operação. Não é o mesmo que
        go_dias_atraso_antecipacao (que compara solicitado x entregue de
        verdade, lá em Resultados) — este é só o prazo combinado em si."""
        if self.data_inclusao_pedido and self.go_data_solicitada_entrega:
            return (self.go_data_solicitada_entrega - self.data_inclusao_pedido).days
        return None

    @property
    def status_producao(self):
        """Status calculado só a partir de dados da própria Gestão Operação — sem
        depender de ItemPedido/estação (isso é Gestão Produção, mundo à parte).

        Regras:
          - Já entregue ao cliente (go_data_entregue_cliente) -> "FINALIZADO"
          - Já tem alguma data de PCP ou logística      -> "ANDAMENTO"
          - Só tem dado comercial preenchido ainda      -> "PENDENTE"

        Até 23/09/2026 o teste de "FINALIZADO" era `go_otd_realizado`
        (SIM/NÃO digitado à mão) — trocado pra `go_data_entregue_cliente`
        quando o OTD virou automático (pedido do Bruno: "otd totalmente
        automático"), já que o SIM/NÃO deixou de ser um campo digitado.
        """
        if self.go_data_entregue_cliente:
            return "FINALIZADO"
        if self.go_data_efetiva_liberacao_pcp or self.go_data_pedido_expedido or self.go_data_real_entrega:
            return "ANDAMENTO"
        return "PENDENTE"


class RncQualidade(db.Model):
    """Qualidade — RNC (Relatório de Não Conformidade). Réplica da planilha
    "Controle RNC" do Bruno (aba "Controle RNC - Agosto" + aba "Dashboard",
    calculada aqui a partir destas linhas). TOTALMENTE INDEPENDENTE de
    Pedido/ItemPedido e de PedidoOperacao — tabela própria, id próprio, sem
    FK com nenhuma outra tabela, mesmo padrão de PedidoOperacao. Controle
    100% manual (Bruno: "controle manual com entrada de números e textos") —
    nenhum campo aqui é calculado a partir de Gestão Produção/Operação.

    `numero_rnc` é texto (não sequencial automático) porque a planilha usa um
    formato "NN/AA" (ex.: "07/26") escolhido por quem abre o RNC, e o Bruno
    pode querer manter essa numeração ao migrar RNCs futuros.
    """

    __tablename__ = "rnc_qualidade"

    id = db.Column(db.Integer, primary_key=True)

    # ---------------- Identificação ----------------
    numero_rnc = db.Column(db.String(20), nullable=True)
    revisao = db.Column(db.Integer, nullable=True, default=0)
    data_emissao = db.Column(db.Date, nullable=True)
    emitente = db.Column(db.String(60), nullable=True)
    setor = db.Column(db.String(60), nullable=True)
    origem = db.Column(db.String(80), nullable=True)

    # ---------------- Origem da não conformidade ----------------
    cliente_projeto = db.Column(db.String(200), nullable=True)
    numero_pedido_contrato = db.Column(db.String(60), nullable=True)
    produto_equipamento = db.Column(db.String(200), nullable=True)
    numero_op = db.Column(db.String(30), nullable=True)
    local_setor = db.Column(db.String(60), nullable=True)
    data_identificacao = db.Column(db.Date, nullable=True)
    responsavel_identificacao = db.Column(db.String(120), nullable=True)

    # ---------------- Descrição da não conformidade ----------------
    descricao_nc = db.Column(db.Text, nullable=True)
    qtd_nao_conforme = db.Column(db.Integer, nullable=True)
    requisito_nao_atendido = db.Column(db.String(200), nullable=True)
    tipo_nc = db.Column(db.String(60), nullable=True)
    severidade = db.Column(db.String(20), nullable=True)
    acao_contencao_imediata = db.Column(db.Text, nullable=True)

    # ---------------- Análise de causa raiz (5 Porquês) ----------------
    porque_1 = db.Column(db.Text, nullable=True)
    porque_2 = db.Column(db.Text, nullable=True)
    porque_3 = db.Column(db.Text, nullable=True)
    porque_4 = db.Column(db.Text, nullable=True)
    porque_5 = db.Column(db.Text, nullable=True)
    causa_raiz = db.Column(db.Text, nullable=True)
    ferramenta_analise = db.Column(db.String(60), nullable=True)
    disposicao_produto = db.Column(db.String(60), nullable=True)

    # ---------------- Ação corretiva ----------------
    acao_corretiva_descricao = db.Column(db.Text, nullable=True)
    responsavel_acao_corretiva = db.Column(db.String(120), nullable=True)
    prazo_acao_corretiva = db.Column(db.Date, nullable=True)
    data_realizacao = db.Column(db.Date, nullable=True)
    status_acao_corretiva = db.Column(db.String(30), nullable=True)

    # ---------------- Verificação de eficácia ----------------
    data_verificacao_eficacia = db.Column(db.Date, nullable=True)
    eficacia_acao = db.Column(db.String(20), nullable=True)
    obs_verificacao = db.Column(db.Text, nullable=True)
    reincidencia = db.Column(db.String(10), nullable=True)  # "Sim" / "Não"
    numero_rnc_relacionada = db.Column(db.String(20), nullable=True)

    # ---------------- Encerramento ----------------
    custo_estimado = db.Column(db.Float, nullable=True)
    status_geral = db.Column(db.String(30), nullable=True, default="Aberto")
    responsavel_qualidade = db.Column(db.String(120), nullable=True)
    data_fechamento = db.Column(db.Date, nullable=True)
    evidencias_anexos = db.Column(db.Text, nullable=True)
    observacoes_gerais = db.Column(db.Text, nullable=True)

    criado_por_id = db.Column(db.Integer, db.ForeignKey("usuarios.id"), nullable=True)
    criado_por = db.relationship("Usuario", foreign_keys=[criado_por_id])
    criado_em = db.Column(db.DateTime, default=datetime.utcnow)
    atualizado_em = db.Column(db.DateTime, default=datetime.utcnow, onupdate=datetime.utcnow)

    @property
    def dias_em_aberto(self):
        """Dias desde a identificação até o fechamento — ou até hoje, se ainda
        aberto. Calculado (não guardado) para nunca ficar desatualizado
        enquanto o RNC segue em aberto, ao contrário da planilha original
        (coluna "Dias em Aberto" fixa, congelada no dia da exportação)."""
        if not self.data_identificacao:
            return None
        fim = self.data_fechamento or date.today()
        return (fim - self.data_identificacao).days

    @property
    def esta_aberto(self):
        return (self.status_geral or "Aberto") in RNC_STATUS_GERAL_ABERTOS


class InspecaoFinal(db.Model):
    """Qualidade — Inspeção Final / RDIM (pedido do Bruno, 02/09/2026).

    Diferente da RncQualidade (que não tem FK com nada), esta tabela usa FK
    real pra ItemPedido: cada registro É a inspeção final de um item de
    pedido — "OP", nesta base, é o próprio ItemPedido, já que o sistema nunca
    teve um número de Ordem de Produção separado. Cliente/Nº Pedido/Produto
    nunca são duplicados aqui — sempre lidos através de `item` (properties
    abaixo)."""

    __tablename__ = "inspecoes_finais"

    id = db.Column(db.Integer, primary_key=True)

    item_pedido_id = db.Column(db.Integer, db.ForeignKey("itens_pedido.id"), nullable=False)
    # cascade="all, delete-orphan" no backref (bug corrigido 03/09/2026,
    # pedido do Bruno "não consigo apagar nenhum pedido"): sem isso, apagar
    # um item que já tinha inspeção RDIM (ou o pedido inteiro, via cascade de
    # Pedido.itens) batia em ForeignKeyViolation, porque o item era excluído
    # sem antes excluir as InspecaoFinal que ainda apontavam pra ele —
    # RdimMedicao/RdimPecaDesvio já tinham cascade certo a partir daqui, só
    # faltava este elo entre ItemPedido e InspecaoFinal.
    item = db.relationship(
        "ItemPedido", foreign_keys=[item_pedido_id],
        backref=db.backref("inspecoes_finais", cascade="all, delete-orphan"),
    )

    # Copiada do item no momento da criação — não é recalculada depois (se o
    # item mudar de estação mais tarde, esta inspeção continua contando a
    # estação de quando foi realmente inspecionada).
    estacao = db.Column(db.String(40), nullable=True)

    data_inspecao = db.Column(db.Date, nullable=True)
    responsavel_id = db.Column(db.Integer, db.ForeignKey("usuarios.id"), nullable=True)
    responsavel = db.relationship("Usuario", foreign_keys=[responsavel_id])

    numero_rif = db.Column(db.String(30), nullable=True)
    procedimento = db.Column(db.String(60), nullable=True)
    norma = db.Column(db.String(60), nullable=True)
    instrucao_trabalho = db.Column(db.String(60), nullable=True)

    inspecao_visual = db.Column(db.String(20), nullable=True)
    desvio_encontrado = db.Column(db.Text, nullable=True)
    categoria_desvio = db.Column(db.String(30), nullable=True)
    # Subcategoria (característica específica que desviou) — pedido do Bruno
    # (02/09/2026), mais granular que categoria_desvio. Coluna nova em tabela
    # que já existe em produção -> precisa de _migrar_rdim_inspecao_final em
    # app.py (ALTER TABLE), não é coberta só por db.create_all().
    subcategoria_desvio = db.Column(db.String(40), nullable=True)
    observacao = db.Column(db.Text, nullable=True)
    resultado = db.Column(db.String(24), nullable=True)

    # Tipo de produto inspecionado (Discos / FlexPig / PIG LBD-LUN-SUPERFLEX)
    # — pedido do Bruno (11/09/2026, RDIM Fase 5). Decide qual modelo de tela
    # a Nova Inspeção mostra (ver RDIM_TIPO_PRODUTO_OPCOES em models.py).
    # Coluna nova em tabela que já existe em produção -> precisa de migração
    # em app.py (ALTER TABLE), mesmo caso de subcategoria_desvio antes.
    # Nullable e sem valor no banco pra inspeções antigas (nenhum backfill) —
    # a tela sempre pede a escolha em toda inspeção NOVA daqui pra frente.
    tipo_produto_inspecionado = db.Column(db.String(30), nullable=True)

    # Quantitativo de peças do lote (item.quantidade) que apresentaram
    # desvio — pedido do Bruno (02/09/2026): "lote total contém 5 peças, mas
    # dessas 2 unidades ficou com desvio". Sempre em relação ao lote inteiro
    # (decisão confirmada com Bruno) — não existe campo separado de
    # "quantidade inspecionada"; a % de desvio é sempre quantidade_com_desvio
    # / item.quantidade. Float (não Integer) pra bater com o tipo de
    # ItemPedido.quantidade.
    quantidade_com_desvio = db.Column(db.Float, nullable=True)

    criado_por_id = db.Column(db.Integer, db.ForeignKey("usuarios.id"), nullable=True)
    criado_por = db.relationship("Usuario", foreign_keys=[criado_por_id])
    criado_em = db.Column(db.DateTime, default=datetime.utcnow)
    atualizado_em = db.Column(db.DateTime, default=datetime.utcnow, onupdate=datetime.utcnow)

    medicoes = db.relationship(
        "RdimMedicao",
        backref="inspecao",
        cascade="all, delete-orphan",
        order_by="RdimMedicao.ordem",
    )

    # Detalhamento peça a peça do desvio — pedido do Bruno (02/09/2026, RDIM
    # Fase 3): "quantidade_com_desvio" acima é só o total do lote; aqui fica
    # o apontamento individual (nº da peça + característica + valor medido
    # daquela peça específica). Tabela nova (não coluna em tabela
    # existente) -> criada sozinha pelo db.create_all(), sem precisar de
    # migração em app.py, mesmo caso de RdimMedicao na Fase 1.
    pecas_desvio = db.relationship(
        "RdimPecaDesvio",
        backref="inspecao",
        cascade="all, delete-orphan",
        order_by="RdimPecaDesvio.ordem",
    )

    # Apontamento por componente — só usado quando tipo_produto_inspecionado
    # == "PIG_LBD_LUN_SUPERFLEX" (pedido do Bruno, 11/09/2026, RDIM Fase 5):
    # "duplicar e agrupar as áreas de preenchimento" por componente (disco
    # selo, disco guia, bumper etc.), já que o desvio pode estar só em 1 ou 2
    # componentes específicos do conjunto, não no lote como um todo. Tabela
    # nova -> criada sozinha pelo db.create_all(), sem precisar de migração
    # em app.py (mesmo caso de RdimMedicao/RdimPecaDesvio antes).
    componentes_desvio = db.relationship(
        "RdimComponenteDesvio",
        backref="inspecao",
        cascade="all, delete-orphan",
        order_by="RdimComponenteDesvio.ordem",
    )

    @property
    def quantidade_com_desvio_total(self):
        """quantidade_com_desvio (lote inteiro) quando preenchida — modelo
        clássico (Discos/FlexPig); senão, soma das quantidades com desvio
        POR COMPONENTE (modelo PIG LBD/LUN/SUPERFLEX) — pra "peças com
        desvio" continuar fazendo sentido como indicador único nas telas de
        listagem/dashboard, independente de qual modelo a inspeção usou.
        None quando nenhum dos dois tem dado."""
        if self.quantidade_com_desvio is not None:
            return self.quantidade_com_desvio
        if self.componentes_desvio:
            return sum(c.quantidade_com_desvio or 0 for c in self.componentes_desvio)
        return None

    @property
    def resumo_componentes_desvio(self):
        """Texto curto tipo "Disco Selo; Cinta Magnética" a partir de
        componentes_desvio — mesmo espírito de resumo_pecas_desvio, usado
        como tooltip/indicador rápido na listagem RDIM."""
        return "; ".join(c.componente for c in self.componentes_desvio)

    @property
    def pedido(self):
        return self.item.pedido if self.item else None

    @property
    def cliente(self):
        return self.pedido.cliente if self.pedido else None

    @property
    def pedido_venda(self):
        return self.pedido.pedido_venda if self.pedido else None

    @property
    def produto(self):
        return self.item.descricao_produto if self.item else None

    @property
    def tem_desvio_fora_tolerancia(self):
        """True se alguma medição registrada estourou a especificação — usado
        pra sinalização visual e pros KPIs do dashboard, sempre recalculado a
        partir das medições reais (nunca guardado como campo à parte).
        Também olha as medições POR COMPONENTE (modelo PIG LBD/LUN/SUPERFLEX,
        RdimComponenteMedicao) além das medições "clássicas" do lote inteiro
        — uma inspeção pode usar só um dos dois modelos, nunca os dois."""
        if any(m.dentro_da_tolerancia is False for m in self.medicoes):
            return True
        return any(
            m.dentro_da_tolerancia is False
            for c in self.componentes_desvio
            for m in c.medicoes
        )

    @property
    def todas_pecas_desvio(self):
        """Combina o detalhamento peça a peça do modelo clássico
        (pecas_desvio, lote inteiro) com o de cada componente
        (RdimComponenteDesvio.pecas_desvio) do modelo PIG LBD/LUN/SUPERFLEX
        — pedido do Bruno (30/09/2026, RDIM Fase 6): "incluir esse
        detalhamento do apontamento dentro do item apontado... dentro do
        guia, selo, copo ou qualquer item listado". Uma inspeção usa só um
        dos dois modelos por vez, nunca os dois ao mesmo tempo, mas os
        resumos usados na listagem (resumo_pecas_desvio/contexto_pecas_
        desvio/pior_apontamento_peca) continuam funcionando pros dois sem
        precisar saber qual modelo está em uso."""
        pecas = list(self.pecas_desvio)
        for c in self.componentes_desvio:
            pecas.extend(c.pecas_desvio)
        return pecas

    @property
    def resumo_pecas_desvio(self):
        """Texto curto tipo "1: Espessura; 2: Espessura; 3: Diâmetro
        Externo" a partir de todas_pecas_desvio — usado só como tooltip na
        listagem RDIM, pra dar uma prévia do detalhamento peça a peça sem
        precisar abrir a inspeção. Peça de um componente específico vem
        prefixada com o nome do componente (ex.: "DISCO SELO 1: Espessura")
        pra não confundir com a de outro componente."""
        partes = []
        for p in self.todas_pecas_desvio:
            rotulo = p.peca_numero or "—"
            if p.caracteristica:
                rotulo += ": " + p.caracteristica
            if getattr(p, "componente_desvio_id", None):
                rotulo = f"{p.componente_desvio.componente} {rotulo}"
            partes.append(rotulo)
        return "; ".join(partes)

    @property
    def contexto_pecas_desvio(self):
        """Texto multi-linha com o "contexto do desvio" de cada peça
        apontada (espec. x medido x variação) — pedido do Bruno (02/09/2026,
        RDIM Fase 4): "medida solicitada X junto com a medida inspecionada X
        junto com a variação que teve da peça". Usado como tooltip completo
        na listagem RDIM (complementa o resumo compacto de
        pior_apontamento_peca, que mostra só a pior linha na própria
        célula). Inclui também o detalhamento por componente (RDIM Fase 6)."""
        linhas = []
        for p in self.todas_pecas_desvio:
            rotulo = p.peca_numero or "—"
            if p.caracteristica:
                rotulo += ": " + p.caracteristica
            if getattr(p, "componente_desvio_id", None):
                rotulo = f"{p.componente_desvio.componente} {rotulo}"
            if p.especificado_min is not None or p.especificado_max is not None:
                espec = f"{p.especificado_min if p.especificado_min is not None else '—'} a {p.especificado_max if p.especificado_max is not None else '—'}"
            else:
                espec = "—"
            medido = p.valor_medido if p.valor_medido is not None else "—"
            if p.variacao is None:
                variacao_txt = ""
            elif p.variacao == 0:
                variacao_txt = " (dentro da tolerância)"
            elif p.acima_da_tolerancia:
                variacao_txt = f" (+{p.variacao} acima da tolerância)"
            else:
                variacao_txt = f" (-{p.variacao} abaixo da tolerância)"
            linhas.append(f"{rotulo} — espec. {espec} x medido {medido}{variacao_txt}")
        return "; ".join(linhas)

    @property
    def pior_apontamento_peca(self):
        """A linha de todas_pecas_desvio com a MAIOR variação em relação à
        tolerância — pedido do Bruno (02/09/2026, RDIM Fase 4): na listagem
        de inspeções, mostrar o "contexto do desvio" (medida solicitada x
        medida inspecionada x variação), exemplo dele: "tolerância era de
        0,5mm, peça inspecionada com 0,7mm, peça ficou 0,2mm acima da
        tolerância". Com várias peças apontadas numa mesma inspeção (lote
        inteiro e/ou por componente, RDIM Fase 6), mostra a pior (maior
        variacao) como resumo rápido na linha da tabela; o detalhamento
        completo continua disponível ao abrir a inspeção. None se não há
        nenhum apontamento com variação calculável (falta espec. ou valor
        medido)."""
        pior = None
        for p in self.todas_pecas_desvio:
            v = p.variacao
            if v is None:
                continue
            if pior is None or v > pior.variacao:
                pior = p
        return pior


class RdimMedicao(db.Model):
    """Uma linha = uma grandeza medida dentro de uma InspecaoFinal (diâmetro
    externo, diâmetro interno, espessura/altura, dureza Shore A, ou qualquer
    outra que o inspetor adicionar). Grandezas flexíveis por inspeção — não 4
    colunas fixas — porque Mandril, PU e Silicone medem coisas diferentes."""

    __tablename__ = "rdim_medicoes"

    id = db.Column(db.Integer, primary_key=True)
    inspecao_final_id = db.Column(db.Integer, db.ForeignKey("inspecoes_finais.id"), nullable=False)

    grandeza = db.Column(db.String(60), nullable=False)
    especificado_min = db.Column(db.Float, nullable=True)
    especificado_max = db.Column(db.Float, nullable=True)
    # Faixa (mín/máx) encontrada no lote inspecionado — igual ao modelo
    # oficial, não um valor único.
    medido_min = db.Column(db.Float, nullable=True)
    medido_max = db.Column(db.Float, nullable=True)
    ordem = db.Column(db.Integer, nullable=False, default=0)

    @property
    def dentro_da_tolerancia(self):
        """True/False, ou None quando falta dado suficiente pra comparar (sem
        especificação, ou sem medição ainda) — usado pra sinalização visual
        na tela e pros KPIs do dashboard. Nunca guardado como coluna: sempre
        recalculado a partir de especificado_*/medido_* para não poder ficar
        desatualizado."""
        if self.especificado_min is None and self.especificado_max is None:
            return None
        if self.medido_min is None and self.medido_max is None:
            return None
        if self.especificado_min is not None:
            if self.medido_min is not None and self.medido_min < self.especificado_min:
                return False
            if self.medido_max is not None and self.medido_max < self.especificado_min:
                return False
        if self.especificado_max is not None:
            if self.medido_max is not None and self.medido_max > self.especificado_max:
                return False
            if self.medido_min is not None and self.medido_min > self.especificado_max:
                return False
        return True


class RdimPecaDesvio(db.Model):
    """Uma linha = uma peça com desvio numa característica específica,
    dentro de uma InspecaoFinal — pedido do Bruno (02/09/2026, RDIM Fase 3):
    "lote total contém 10 peças, mas 5 tiveram desvio na espessura" não era
    detalhado o suficiente; ele quer registrar a variação peça a peça. Uma
    peça com desvio em 2 características vira 2 linhas (decisão confirmada
    com o Bruno) — mesmo espírito de "grandezas flexíveis" de RdimMedicao,
    só que por peça em vez de por lote. NÃO recalcula nem substitui
    quantidade_com_desvio (InspecaoFinal): esse continua sendo digitado à
    mão, separado — por decisão dele, os dois números podem não bater 1:1,
    esta lista é só um detalhamento complementar."""

    __tablename__ = "rdim_pecas_desvio"

    id = db.Column(db.Integer, primary_key=True)
    inspecao_final_id = db.Column(db.Integer, db.ForeignKey("inspecoes_finais.id"), nullable=False)

    # Número/identificação da peça dentro do lote (ex.: 1, 2, 3...) — texto
    # livre (não Integer) pra também caber uma identificação tipo "peça 3B"
    # ou uma tag/serial, caso o Bruno numere as peças de outro jeito.
    peca_numero = db.Column(db.String(20), nullable=True)
    caracteristica = db.Column(db.String(40), nullable=True)
    valor_medido = db.Column(db.Float, nullable=True)

    # Especificação (tolerância) daquela característica, na própria peça —
    # pedido do Bruno (02/09/2026): "tolerância era de 0,5mm, peça
    # inspecionada com 0,7mm, peça ficou 0,2mm acima da tolerância". Campos
    # novos numa tabela que já existe em produção (rdim_pecas_desvio criada
    # na Fase 3) -> precisa de _migrar_rdim_pecas_desvio em app.py (ALTER
    # TABLE), mesmo caso de subcategoria_desvio/quantidade_com_desvio antes.
    especificado_min = db.Column(db.Float, nullable=True)
    especificado_max = db.Column(db.Float, nullable=True)

    ordem = db.Column(db.Integer, nullable=False, default=0)

    @property
    def variacao(self):
        """Quanto o valor medido ficou fora da tolerância — sempre positivo
        (não importa se estourou pra cima ou pra baixo), None quando não dá
        pra calcular (falta valor medido, ou nenhuma especificação
        informada). Ex.: espec. máx 0,5mm, medido 0,7mm -> 0,2 (peça ficou
        0,2mm ACIMA da tolerância). Dentro da tolerância -> 0.0. Nunca
        guardado como coluna: sempre recalculado a partir de
        especificado_*/valor_medido, mesmo espírito de
        RdimMedicao.dentro_da_tolerancia."""
        if self.valor_medido is None:
            return None
        if self.especificado_min is None and self.especificado_max is None:
            return None
        if self.especificado_max is not None and self.valor_medido > self.especificado_max:
            return round(self.valor_medido - self.especificado_max, 4)
        if self.especificado_min is not None and self.valor_medido < self.especificado_min:
            return round(self.especificado_min - self.valor_medido, 4)
        return 0.0

    @property
    def acima_da_tolerancia(self):
        """True se valor_medido > especificado_max, False se < especificado_min
        (abaixo), None se dentro da tolerância ou sem dado suficiente —
        usado só pra escolher a seta/sinal no texto ("+0,2mm acima" vs
        "-0,2mm abaixo")."""
        if self.valor_medido is None:
            return None
        if self.especificado_max is not None and self.valor_medido > self.especificado_max:
            return True
        if self.especificado_min is not None and self.valor_medido < self.especificado_min:
            return False
        return None


class RdimComponenteDesvio(db.Model):
    """Uma linha = um componente do conjunto PIG LBD/LUN/SUPERFLEX que
    apresentou desvio, dentro de uma InspecaoFinal — pedido do Bruno
    (11/09/2026, RDIM Fase 5): "tenho alto volume de produtos chamados LBD,
    LUN e SUPERFLEX... a inspeção necessita ser mais detalhada devido a
    quantidade de componentes que compõe o produto... preciso apontar
    desvios... porém o desvio se encontra somente no disco selo e não no
    disco guia". Só existe 1 linha por componente que REALMENTE teve desvio
    (o operador marca "Sim" pro componente na tela de Nova Inspeção) — os
    demais componentes da lista fechada (RDIM_COMPONENTE_LBD_OPCOES) que
    ficaram "Não" simplesmente não geram linha aqui, mesmo espírito de
    RdimPecaDesvio (só entra quem teve desvio).

    Reaproveita as MESMAS 4 informações que a tela clássica de Discos/FlexPig
    já pede pro desvio do lote inteiro (categoria, subcategoria, quantidade
    com desvio, desvio encontrado) — "duplicar e agrupar as áreas de
    preenchimento" por componente, nas palavras do Bruno — só que uma cópia
    por componente marcado, em vez de uma única cópia pro lote como um
    todo."""

    __tablename__ = "rdim_componentes_desvio"

    id = db.Column(db.Integer, primary_key=True)
    inspecao_final_id = db.Column(db.Integer, db.ForeignKey("inspecoes_finais.id"), nullable=False)

    # Sempre um dos valores de RDIM_COMPONENTE_LBD_OPCOES (validado em
    # app.py, não no banco — mesmo padrão de categoria_desvio/estacao acima).
    componente = db.Column(db.String(40), nullable=False)

    categoria_desvio = db.Column(db.String(30), nullable=True)
    subcategoria_desvio = db.Column(db.String(40), nullable=True)
    # Quantidade SOLICITADA/DO LOTE deste componente (digitada à mão) — pedido
    # do Bruno (05/10/2026): "tenho o pig LBD (2 unidades), mas dentro dele
    # tenho disco selo, total do lote com 8 unidades, mas na inspeção foi
    # verificado desvio em 3". A quantidade do topo da tela continua sendo a
    # do pig (item.quantidade); aqui é a do COMPONENTE, que não dá pra deduzir
    # da do pig. None nas inspeções antigas (anteriores a este campo) — nelas
    # a validação cai pra quantidade do item, como era antes.
    quantidade_lote = db.Column(db.Float, nullable=True)
    # Peças DESTE COMPONENTE, dentro do lote DO COMPONENTE (quantidade_lote
    # acima; nas inspeções antigas, item.quantidade), que apresentaram
    # desvio — mesmo conceito de InspecaoFinal.quantidade_com_desvio, só que
    # por componente.
    quantidade_com_desvio = db.Column(db.Float, nullable=True)
    desvio_encontrado = db.Column(db.Text, nullable=True)

    ordem = db.Column(db.Integer, nullable=False, default=0)

    medicoes = db.relationship(
        "RdimComponenteMedicao",
        backref="componente_desvio",
        cascade="all, delete-orphan",
        order_by="RdimComponenteMedicao.ordem",
    )

    # Detalhamento peça a peça do desvio DESTE COMPONENTE — pedido do Bruno
    # (30/09/2026, RDIM Fase 6): "incluir esse detalhamento do apontamento
    # dentro do item apontado... dentro do guia, selo, copo ou qualquer item
    # listado". Mesmo espírito de `medicoes` acima replicando RdimComponente
    # Medicao a partir de RdimMedicao — aqui é RdimComponentePecaDesvio
    # replicando RdimPecaDesvio, só que por componente em vez de pro lote
    # inteiro.
    pecas_desvio = db.relationship(
        "RdimComponentePecaDesvio",
        backref="componente_desvio",
        cascade="all, delete-orphan",
        order_by="RdimComponentePecaDesvio.ordem",
    )


class RdimComponenteMedicao(db.Model):
    """Uma linha = uma grandeza medida dentro de UM COMPONENTE específico do
    PIG LBD/LUN/SUPERFLEX (RdimComponenteDesvio) — pedido do Bruno
    (30/09/2026, RDIM Fase 6): "tenho produção de LBD onde dentro dele, tenho
    os itens disco selo e disco guia, sendo que ambos podem apresentar
    desvios... quero detalhar os apontamentos de cada componente com
    desvio". Mesmo espírito/estrutura de RdimMedicao (grandezas flexíveis
    por linha, não colunas fixas) — só que uma tabela de medições própria
    POR COMPONENTE em vez de uma única por inspeção inteira, porque cada
    componente (disco selo, disco guia, bumper...) tem suas próprias
    dimensões/tolerâncias e o desvio pode estar só em 1 ou 2 componentes do
    conjunto, não no lote inteiro. Só existe quando o componente-pai
    (RdimComponenteDesvio) foi marcado "Sim, teve desvio" — mesma regra de
    "só quem teve desvio gera registro" já usada no resto do RDIM."""

    __tablename__ = "rdim_componente_medicoes"

    id = db.Column(db.Integer, primary_key=True)
    componente_desvio_id = db.Column(db.Integer, db.ForeignKey("rdim_componentes_desvio.id"), nullable=False)

    grandeza = db.Column(db.String(60), nullable=False)
    especificado_min = db.Column(db.Float, nullable=True)
    especificado_max = db.Column(db.Float, nullable=True)
    medido_min = db.Column(db.Float, nullable=True)
    medido_max = db.Column(db.Float, nullable=True)
    ordem = db.Column(db.Integer, nullable=False, default=0)

    @property
    def dentro_da_tolerancia(self):
        """Mesma lógica de RdimMedicao.dentro_da_tolerancia — nunca guardado
        como coluna, sempre recalculado a partir de especificado_*/medido_*."""
        if self.especificado_min is None and self.especificado_max is None:
            return None
        if self.medido_min is None and self.medido_max is None:
            return None
        if self.especificado_min is not None:
            if self.medido_min is not None and self.medido_min < self.especificado_min:
                return False
            if self.medido_max is not None and self.medido_max < self.especificado_min:
                return False
        if self.especificado_max is not None:
            if self.medido_max is not None and self.medido_max > self.especificado_max:
                return False
            if self.medido_min is not None and self.medido_min > self.especificado_max:
                return False
        return True


class RdimComponentePecaDesvio(db.Model):
    """Uma linha = uma peça com desvio numa característica específica,
    DENTRO DE UM COMPONENTE do PIG LBD/LUN/SUPERFLEX (RdimComponenteDesvio)
    — pedido do Bruno (30/09/2026, RDIM Fase 6): "incluir esse detalhamento
    do apontamento dentro do item apontado... dentro do guia, selo, copo ou
    qualquer item listado". O detalhamento peça a peça que já existia só
    pro modelo clássico do lote inteiro (RdimPecaDesvio) passa a existir
    também por componente — mesmo espírito de RdimComponenteMedicao
    replicando RdimMedicao. Estrutura e propriedades idênticas a
    RdimPecaDesvio, só trocando a FK (componente em vez de inspeção)."""

    __tablename__ = "rdim_componente_pecas_desvio"

    id = db.Column(db.Integer, primary_key=True)
    componente_desvio_id = db.Column(db.Integer, db.ForeignKey("rdim_componentes_desvio.id"), nullable=False)

    peca_numero = db.Column(db.String(20), nullable=True)
    caracteristica = db.Column(db.String(40), nullable=True)
    valor_medido = db.Column(db.Float, nullable=True)
    especificado_min = db.Column(db.Float, nullable=True)
    especificado_max = db.Column(db.Float, nullable=True)

    ordem = db.Column(db.Integer, nullable=False, default=0)

    @property
    def variacao(self):
        """Mesma lógica de RdimPecaDesvio.variacao."""
        if self.valor_medido is None:
            return None
        if self.especificado_min is None and self.especificado_max is None:
            return None
        if self.especificado_max is not None and self.valor_medido > self.especificado_max:
            return round(self.valor_medido - self.especificado_max, 4)
        if self.especificado_min is not None and self.valor_medido < self.especificado_min:
            return round(self.especificado_min - self.valor_medido, 4)
        return 0.0

    @property
    def acima_da_tolerancia(self):
        """Mesma lógica de RdimPecaDesvio.acima_da_tolerancia."""
        if self.valor_medido is None:
            return None
        if self.especificado_max is not None and self.valor_medido > self.especificado_max:
            return True
        if self.especificado_min is not None and self.valor_medido < self.especificado_min:
            return False
        return None


class ProjetoPD(db.Model):
    """P&D — Central de Gestão de Projetos de Desenvolvimento, Inovação e
    Melhoria (Fase 14, pedido do Bruno em 01/09/2026). TOTALMENTE
    INDEPENDENTE de Pedido/ItemPedido/PedidoOperacao/RncQualidade — tabela
    própria, sem FK com nenhuma outra área do sistema, mesmo espírito de
    RncQualidade (controle manual, campos de texto livre onde a planilha do
    Bruno usava texto livre, sem inventar cadastros de Cliente/Produto/
    Fornecedor que não existem em nenhum outro lugar do app).

    "código" não é sequencial automático (mesma lógica do numero_rnc do
    RNC): texto livre, pra deixar o Bruno/Gustavo escolherem o formato deles.
    """

    __tablename__ = "projetos_pd"

    id = db.Column(db.Integer, primary_key=True)

    # ---------------- Informações gerais ----------------
    codigo = db.Column(db.String(30), nullable=True)
    nome = db.Column(db.String(200), nullable=False)
    descricao = db.Column(db.Text, nullable=True)
    objetivo = db.Column(db.Text, nullable=True)
    justificativa = db.Column(db.Text, nullable=True)
    categoria = db.Column(db.String(60), nullable=True)
    prioridade = db.Column(db.String(10), nullable=True)  # BAIXA/MÉDIA/ALTA — mesma lista de Pedido
    responsavel = db.Column(db.String(120), nullable=True)
    participantes = db.Column(db.Text, nullable=True)
    cliente = db.Column(db.String(200), nullable=True)
    produto = db.Column(db.String(200), nullable=True)
    fornecedor = db.Column(db.String(200), nullable=True)
    area_envolvida = db.Column(db.String(120), nullable=True)

    # ---------------- Cronograma ----------------
    etapa_atual = db.Column(db.String(30), nullable=False, default="Ideia")
    percentual_conclusao = db.Column(db.Integer, nullable=True, default=0)
    data_inicio = db.Column(db.Date, nullable=True)
    data_prevista_conclusao = db.Column(db.Date, nullable=True)
    data_real_conclusao = db.Column(db.Date, nullable=True)
    proxima_entrega = db.Column(db.String(200), nullable=True)
    data_proxima_entrega = db.Column(db.Date, nullable=True)
    responsavel_proxima_entrega = db.Column(db.String(120), nullable=True)

    # ---------------- Financeiro ----------------
    custo_previsto = db.Column(db.Float, nullable=True)
    custo_realizado = db.Column(db.Float, nullable=True)
    investimento_previsto = db.Column(db.Float, nullable=True)
    investimento_realizado = db.Column(db.Float, nullable=True)
    economia_prevista = db.Column(db.Float, nullable=True)
    economia_realizada = db.Column(db.Float, nullable=True)

    # ---------------- Resultado esperado / obtido ----------------
    resultado_esperado = db.Column(db.Text, nullable=True)  # lista separada por "; "
    resultado_obtido = db.Column(db.Text, nullable=True)

    # ---------------- Base de conhecimento (preenchido ao concluir) ----------------
    problema = db.Column(db.Text, nullable=True)
    solucao = db.Column(db.Text, nullable=True)
    licoes_aprendidas = db.Column(db.Text, nullable=True)

    observacoes_gerais = db.Column(db.Text, nullable=True)

    criado_por_id = db.Column(db.Integer, db.ForeignKey("usuarios.id"), nullable=True)
    criado_por = db.relationship("Usuario", foreign_keys=[criado_por_id])
    criado_em = db.Column(db.DateTime, default=datetime.utcnow)
    atualizado_em = db.Column(db.DateTime, default=datetime.utcnow, onupdate=datetime.utcnow)

    testes = db.relationship(
        "TesteProjetoPD", backref="projeto", order_by="TesteProjetoPD.id", cascade="all, delete-orphan",
    )
    eventos = db.relationship(
        "VisitaReuniaoPD", backref="projeto", order_by="VisitaReuniaoPD.data.desc()", cascade="all, delete-orphan",
    )

    @property
    def concluido(self):
        return self.etapa_atual == "Concluído"

    @property
    def dias_restantes(self):
        if not self.data_prevista_conclusao or self.concluido:
            return None
        return (self.data_prevista_conclusao - date.today()).days

    @property
    def atrasado(self):
        """Mesma regra usada em todo o resto do sistema: só "atrasado" se
        tiver data prevista, ainda não tiver concluído, e a data já tiver
        passado."""
        dias = self.dias_restantes
        return dias is not None and dias < 0

    @property
    def prazo_proximo(self):
        dias = self.dias_restantes
        return dias is not None and 0 <= dias <= PRAZO_ALERTA_DIAS

    @property
    def critico(self):
        return self.atrasado and self.prioridade == "ALTA"

    @property
    def roi_percentual(self):
        """(economia - investimento) / investimento, em %. None se não der
        pra calcular (sem investimento realizado lançado ainda)."""
        if not self.investimento_realizado:
            return None
        economia = self.economia_realizada or 0
        return round(((economia - self.investimento_realizado) / self.investimento_realizado) * 100, 1)

    @property
    def resultado_esperado_lista(self):
        return [r.strip() for r in (self.resultado_esperado or "").split(";") if r.strip()]


class TesteProjetoPD(db.Model):
    """Um projeto de P&D pode ter vários testes/validações (ex.: "Teste
    reprovado -> novo teste"). Cada linha é um teste independente — o
    histórico de tentativas fica visível listando todas as linhas do
    projeto, sem sobrescrever nada."""

    __tablename__ = "testes_projeto_pd"

    id = db.Column(db.Integer, primary_key=True)
    projeto_id = db.Column(db.Integer, db.ForeignKey("projetos_pd.id"), nullable=False)

    numero = db.Column(db.String(30), nullable=True)
    data_planejada = db.Column(db.Date, nullable=True)
    data_realizada = db.Column(db.Date, nullable=True)
    responsavel = db.Column(db.String(120), nullable=True)
    material_utilizado = db.Column(db.String(200), nullable=True)
    lote = db.Column(db.String(60), nullable=True)
    fornecedor = db.Column(db.String(200), nullable=True)
    condicoes = db.Column(db.Text, nullable=True)
    resultado = db.Column(db.String(30), nullable=True, default="Planejado")
    observacoes = db.Column(db.Text, nullable=True)
    # Sem infraestrutura de upload de arquivo no sistema ainda (nenhuma área
    # do app tem hoje) — igual a RncQualidade.evidencias_anexos, fica como
    # referência/link em texto por enquanto; upload real de foto/documento
    # fica pra um próximo incremento.
    anexos = db.Column(db.Text, nullable=True)

    criado_em = db.Column(db.DateTime, default=datetime.utcnow)


class VisitaReuniaoPD(db.Model):
    """Visitas a fornecedores/clientes e reuniões técnicas/internas/
    validações/homologações ligadas a um projeto de P&D."""

    __tablename__ = "visitas_reunioes_pd"

    id = db.Column(db.Integer, primary_key=True)
    projeto_id = db.Column(db.Integer, db.ForeignKey("projetos_pd.id"), nullable=False)

    data = db.Column(db.Date, nullable=True)
    tipo = db.Column(db.String(40), nullable=True)
    participantes = db.Column(db.Text, nullable=True)
    local = db.Column(db.String(200), nullable=True)
    objetivo = db.Column(db.Text, nullable=True)
    resultado = db.Column(db.Text, nullable=True)
    proximas_acoes = db.Column(db.Text, nullable=True)
    responsavel = db.Column(db.String(120), nullable=True)
    anexos = db.Column(db.Text, nullable=True)

    criado_em = db.Column(db.DateTime, default=datetime.utcnow)


class ControleSistema(db.Model):
    """Tabela bem pequena, chave-valor, usada só como marcador de "isso já
    rodou uma vez" para migrações/importações que não podem usar o padrão
    "só roda se a tabela estiver vazia" (ex.: sincronizar uma planilha
    específica por cima de dados que já existem em produção — precisa rodar
    exatamente uma vez, mesmo com o banco já povoado)."""

    __tablename__ = "controle_sistema"

    id = db.Column(db.Integer, primary_key=True)
    chave = db.Column(db.String(80), unique=True, nullable=False)
    aplicado_em = db.Column(db.DateTime, default=datetime.utcnow)


class HistoricoAlteracao(db.Model):
    """Registro de auditoria: quem mudou o quê, quando, e qual era o valor antes.

    Gravado manualmente nos pontos onde o pedido/item é salvo (não usa eventos
    automáticos do SQLAlchemy) — assim cada rota escolhe exatamente quais
    campos importam registrar, sem "mágica" escondida.
    """

    __tablename__ = "historico_alteracoes"

    id = db.Column(db.Integer, primary_key=True)
    entidade_tipo = db.Column(db.String(20), nullable=False)  # "pedido" ou "item_pedido"
    entidade_id = db.Column(db.Integer, nullable=False)
    # pedido_id fica preenchido mesmo quando a mudança é de um item, para que o
    # histórico completo de um pedido (itens inclusos) seja uma única consulta.
    pedido_id = db.Column(db.Integer, db.ForeignKey("pedidos.id"), nullable=True)
    usuario_id = db.Column(db.Integer, db.ForeignKey("usuarios.id"), nullable=True)
    usuario_nome = db.Column(db.String(120), nullable=True)  # snapshot, sobrevive se o usuário for desativado
    campo = db.Column(db.String(60), nullable=False)
    valor_anterior = db.Column(db.Text, nullable=True)
    valor_novo = db.Column(db.Text, nullable=True)
    criado_em = db.Column(db.DateTime, default=datetime.utcnow)


class KpiGerencialMensal(db.Model):
    """KPIs gerenciais de preenchimento MANUAL, controlados mês a mês
    (pedido do Bruno, reconstrução da tela /kpis, 17-18/09/2026) — 1 linha
    por mês (ano+mes), guardando:

      - Aderência ao planejamento: planejado × realizado (item 6).
      - Consumo total de matéria-prima (item 7) — a unidade (kg, toneladas
        etc.) fica a critério do Bruno, não é travada no banco, só no rótulo
        da tela.
      - Perdas / refugos / descartes (item 8) — 3 campos separados, porque
        são 3 conceitos distintos que o próprio Bruno nomeou separadamente;
        "um valor único por mês" (confirmado por ele) se aplica a CADA um
        desses 3, não os funde num índice só.
      - 2 observações de texto livre (itens 4 e 5): causas do aumento do
        tempo de fila/lead time, e causas/plano de ação dos gargalos — os
        RANKINGS desses 2 itens são automáticos (calculados ao vivo, nunca
        guardados aqui); só o comentário/plano de ação é manual.

    Todos os campos são opcionais (nullable) — a linha do mês pode ser
    criada só com o que já foi preenchido até agora, sem exigir tudo de uma
    vez. Tabela nova (não mexe em nenhuma tabela existente), então é coberta
    automaticamente por db.create_all() no próximo deploy, sem precisar de
    migração manual."""

    __tablename__ = "kpis_gerenciais_mensais"

    id = db.Column(db.Integer, primary_key=True)
    ano = db.Column(db.Integer, nullable=False)
    mes = db.Column(db.Integer, nullable=False)  # 1-12

    aderencia_planejado = db.Column(db.Float, nullable=True)
    aderencia_realizado = db.Column(db.Float, nullable=True)

    consumo_materia_prima = db.Column(db.Float, nullable=True)

    indice_perdas = db.Column(db.Float, nullable=True)
    indice_refugos = db.Column(db.Float, nullable=True)
    indice_descartes = db.Column(db.Float, nullable=True)

    obs_causas_fila_lead_time = db.Column(db.Text, nullable=True)
    obs_gargalos_plano_acao = db.Column(db.Text, nullable=True)

    atualizado_em = db.Column(db.DateTime, default=datetime.utcnow, onupdate=datetime.utcnow)
    atualizado_por = db.Column(db.String(120), nullable=True)


# =====================================================================
# GESTÃO DE CUSTOS (pedido do Bruno, 20/09/2026) — módulo novo, Fase 1
# (grupo PIG MANDRIL: LBD, LUN, PU CAST, CORPO MANDRIL, ELC_MG_PC, PIGS EM
# BORRACHA). Plano completo em /root/.claude/plans/joyful-knitting-hoare.md.
#
# Nenhuma tabela abaixo mexe em cadastro existente — tudo novo, coberto
# automaticamente por db.create_all() no próximo deploy.
# =====================================================================


class MateriaPrima(db.Model):
    """Catálogo centralizado de matéria-prima (item 3 do pedido). Espelha o
    padrão de LeadTimeProducao/LeadTimeProducaoHistorico (linha 545 acima):
    cadastro simples + tabela de histórico separada, gravada só quando o
    custo muda de verdade.

    Um componente que varia de preço por DN na planilha original (tubo,
    flange, parafuso, disco de borracha...) vira uma linha própria por DN
    aqui (ex.: código "TUBO-DN6-LBD", "TUBO-DN8-LBD") — na prática é um
    insumo comprado diferente por diâmetro, não uma "mesma" matéria-prima
    com preço variável; por isso não força nenhuma modelagem especial de
    "preço por faixa" — cada linha tem UM custo_atual, como qualquer outra
    matéria-prima."""

    __tablename__ = "materias_primas"

    id = db.Column(db.Integer, primary_key=True)
    codigo = db.Column(db.String(40), unique=True, nullable=False)
    descricao = db.Column(db.String(200), nullable=False)
    categoria = db.Column(db.String(60), nullable=True)  # texto livre: "Química", "Componente DN", "Acessório"...
    unidade = db.Column(db.String(20), nullable=False, default="kg")
    custo_atual = db.Column(db.Float, nullable=False, default=0)
    fornecedor = db.Column(db.String(120), nullable=True)
    data_atualizacao_fornecedor = db.Column(db.Date, nullable=True)
    # "PARAMETROS" = corresponde a uma linha validada de verdade na aba
    # PARÂMETROS da planilha original (pedido do Bruno, 21/09/2026: não
    # misturar produto acabado com matéria-prima na tela principal).
    # "DERIVADO" = produto acabado/custo consolidado modelado como
    # matéria-prima só pra entrar nas fórmulas (Placa Calibradora, Cinta
    # Magnética, ELC/ELP, Alojamento, Calandra...) — continua no banco,
    # fica de fora da tela principal. Classificado/mantido em dia por
    # `_migrar_materia_prima_origem_planilha` (app.py), não editável aqui.
    origem_planilha = db.Column(db.String(20), nullable=True)
    ativo = db.Column(db.Boolean, nullable=False, default=True)
    criado_em = db.Column(db.DateTime, default=datetime.utcnow)
    atualizado_em = db.Column(db.DateTime, default=datetime.utcnow, onupdate=datetime.utcnow)


class MateriaPrimaHistorico(db.Model):
    """Histórico de custo de matéria-prima (itens 3 e 11 do pedido: "quando
    o custo muda, identificar quais produtos usam" + "não apagar custos
    anteriores"). Gravado só quando custo_atual muda de verdade, nunca em
    todo save — mesmo padrão de LeadTimeProducaoHistorico."""

    __tablename__ = "materias_primas_historico"

    id = db.Column(db.Integer, primary_key=True)
    materia_prima_id = db.Column(db.Integer, db.ForeignKey("materias_primas.id"), nullable=False)
    custo_anterior = db.Column(db.Float, nullable=True)
    custo_novo = db.Column(db.Float, nullable=False)
    motivo = db.Column(db.String(300), nullable=True)
    usuario_nome = db.Column(db.String(120), nullable=True)
    criado_em = db.Column(db.DateTime, default=datetime.utcnow)


class ParametroHoraHomem(db.Model):
    """Parâmetro central de hora-homem (item 4 do pedido) — singleton: só
    deve existir 1 linha (id=1), criada com seed de R$ 40,00/h na primeira
    subida do app. Nenhum cálculo do módulo tem o valor de HH hardcoded —
    todos leem esta tabela (_hora_homem_atual() em app.py)."""

    __tablename__ = "parametro_hora_homem"

    id = db.Column(db.Integer, primary_key=True)
    valor = db.Column(db.Float, nullable=False, default=40.0)
    atualizado_em = db.Column(db.DateTime, default=datetime.utcnow, onupdate=datetime.utcnow)
    atualizado_por = db.Column(db.String(120), nullable=True)


class ParametroHoraHomemHistorico(db.Model):
    """Histórico de revisão do valor de hora-homem (itens 4 e 11 do
    pedido)."""

    __tablename__ = "parametro_hora_homem_historico"

    id = db.Column(db.Integer, primary_key=True)
    valor_anterior = db.Column(db.Float, nullable=True)
    valor_novo = db.Column(db.Float, nullable=False)
    motivo = db.Column(db.String(300), nullable=True)
    usuario_nome = db.Column(db.String(120), nullable=True)
    criado_em = db.Column(db.DateTime, default=datetime.utcnow)


class Produto(db.Model):
    """Catálogo de produtos de Gestão de Custos (item 1 do pedido) — NÃO é o
    mesmo conceito de ItemPedido.descricao_produto (que continua texto
    livre, sem alteração nenhuma): este catálogo é a base de custo/estrutura
    do produto, relacionado ao PCP por correspondência de texto
    (`chave_busca`, ILIKE contra descricao_produto) — mesmo padrão já usado
    em LeadTimeProducao.produto, decisão confirmada com o Bruno em
    20/09/2026."""

    __tablename__ = "custos_produtos"

    id = db.Column(db.Integer, primary_key=True)
    familia = db.Column(db.String(40), nullable=False)  # LBD, LUN, PU CAST, CORPO MANDRIL, ELC_MG_PC, PIGS EM BORRACHA...
    codigo = db.Column(db.String(80), nullable=False)  # ex. "LBD-DG2-DS4", "PIG LUN-CP3 EPDM", "EC (AÇO)"
    descricao = db.Column(db.String(200), nullable=True)
    categoria = db.Column(db.String(30), nullable=True)  # PIG, Sobressalente, Acessório
    chave_busca = db.Column(db.String(120), nullable=True)
    ativo = db.Column(db.Boolean, nullable=False, default=True)
    criado_em = db.Column(db.DateTime, default=datetime.utcnow)
    atualizado_em = db.Column(db.DateTime, default=datetime.utcnow, onupdate=datetime.utcnow)

    estruturas = db.relationship(
        "EstruturaProduto",
        backref="produto",
        cascade="all, delete-orphan",
        order_by="EstruturaProduto.dn",
    )


class EstruturaProduto(db.Model):
    """A "ficha técnica" de um Produto numa DN específica (itens 1 e 2 do
    pedido) — 1 linha por (produto, DN). O custo NUNCA fica armazenado
    aqui — é sempre calculado ao vivo por _custo_estrutura_produto() em
    app.py, a partir dos EstruturaProdutoItem e dos valores CORRENTES de
    MateriaPrima/ParametroHoraHomem. Isso garante "recalcula
    automaticamente" (itens 3 e 4) sem precisar de job nenhum."""

    __tablename__ = "custos_estruturas_produto"
    __table_args__ = (
        db.UniqueConstraint("produto_id", "dn", name="uq_estrutura_produto_dn"),
    )

    id = db.Column(db.Integer, primary_key=True)
    produto_id = db.Column(db.Integer, db.ForeignKey("custos_produtos.id"), nullable=False)
    dn = db.Column(db.String(20), nullable=False)
    # Classificador de densidade/dureza (ex. "ALTA", "MÉDIA", "BAIXA") —
    # pedido do Bruno (22/09/2026): "Modelo produto: HLR, DENSIDADE: ALTA,
    # DN: 4''" — algumas famílias (H, HS, HL, HDISC, HLR e variações, HLB,
    # HLCC, HLCC PC) têm mais de uma estrutura pra MESMA dn, diferindo só
    # pela densidade (hoje embutida como texto dentro do próprio `dn`, ex.
    # "10'' MÉDIA" — mantido como está, sem quebrar nada já cadastrado).
    # Este campo é um classificador REDUNDANTE, derivado de `dn`, só pra
    # `_matching_produto_pcp` conseguir desambiguar ALTA x MÉDIA a partir do
    # texto do pedido em vez de casar com a estrutura errada às cegas —
    # nulo pra famílias sem essa ambiguidade (segue funcionando como antes).
    densidade = db.Column(db.String(30), nullable=True)
    ciclo_horas = db.Column(db.Float, nullable=False, default=0)
    escalonamento_padrao_pcs = db.Column(db.Integer, nullable=True)
    observacao = db.Column(db.Text, nullable=True)
    ativo = db.Column(db.Boolean, nullable=False, default=True)
    atualizado_em = db.Column(db.DateTime, default=datetime.utcnow, onupdate=datetime.utcnow)
    atualizado_por = db.Column(db.String(120), nullable=True)

    itens = db.relationship(
        "EstruturaProdutoItem",
        backref="estrutura",
        cascade="all, delete-orphan",
        order_by="EstruturaProdutoItem.ordem",
    )


class EstruturaProdutoItem(db.Model):
    """Uma linha da BOM (item 2 do pedido: matéria-prima + quantidade
    prevista). `tipo` "SUBPRODUTO" modela as dependências entre famílias
    descobertas na planilha (LUN usa componentes calculados na aba PU CAST;
    CORPO MANDRIL usa o custo calculado na aba LBD) de forma genérica —
    aponta pra outro Produto, resolvido recursivamente na MESMA dn por
    _custo_estrutura_produto()."""

    __tablename__ = "custos_estrutura_itens"

    id = db.Column(db.Integer, primary_key=True)
    estrutura_id = db.Column(db.Integer, db.ForeignKey("custos_estruturas_produto.id"), nullable=False)
    tipo = db.Column(db.String(20), nullable=False, default="MATERIA_PRIMA")  # MATERIA_PRIMA | SUBPRODUTO
    materia_prima_id = db.Column(db.Integer, db.ForeignKey("materias_primas.id"), nullable=True)
    subproduto_id = db.Column(db.Integer, db.ForeignKey("custos_produtos.id"), nullable=True)
    quantidade = db.Column(db.Float, nullable=False, default=0)
    observacao = db.Column(db.String(200), nullable=True)
    ordem = db.Column(db.Integer, nullable=False, default=0)

    materia_prima = db.relationship("MateriaPrima", foreign_keys=[materia_prima_id])
    subproduto = db.relationship("Produto", foreign_keys=[subproduto_id])


class CorrespondenciaManualCusto(db.Model):
    """Ferramenta de correlação manual pedida pelo Bruno (23/09/2026): "deixa
    uma ferramenta visivel onde de forma manual eu consiga correlacionar o
    produto para algum produto já cadastrado no banco de dados de custos de
    produtos.. ex: HS DN 5'' nao tem nada cadastrado, mas, eu consiga
    manualmente mencionar ele como base de HS 6''".

    Cobre os casos em que `_matching_produto_pcp` genuinamente não consegue
    (e nunca vai conseguir) casar sozinho — porque o cadastro que faria
    sentido simplesmente não existe (ex. nenhuma EstruturaProduto na DN do
    pedido) — em vez de forçar o Bruno a esperar uma nova fase de cadastro
    ou a aceitar "não identificado" pra sempre.

    `descricao_normalizada` é a chave de casamento: o texto de
    `ItemPedido.descricao_produto` já passado por
    `_normalizar_texto_matching_custos` (mesma normalização usada nos dois
    lados do casamento automático, pra continuar funcionando mesmo com
    pequenas variações de digitação — maiúscula/minúscula, acento, hífen).
    `_matching_produto_pcp` consulta esta tabela ANTES da heurística
    automática — uma correspondência manual cadastrada aqui sempre vence."""

    __tablename__ = "custos_correspondencias_manuais"

    id = db.Column(db.Integer, primary_key=True)
    descricao_normalizada = db.Column(db.String(200), nullable=False, unique=True, index=True)
    descricao_original = db.Column(db.String(200), nullable=False)
    produto_id = db.Column(db.Integer, db.ForeignKey("custos_produtos.id"), nullable=False)
    dn = db.Column(db.String(20), nullable=False)
    observacao = db.Column(db.Text, nullable=True)
    criado_por = db.Column(db.String(120), nullable=True)
    criado_em = db.Column(db.DateTime, default=datetime.utcnow)
    atualizado_em = db.Column(db.DateTime, default=datetime.utcnow, onupdate=datetime.utcnow)

    produto = db.relationship("Produto", foreign_keys=[produto_id])


class SolicitacaoRevisaoPrazo(db.Model):
    """Controle de "revisão de prazo solicitada ao comercial" (pedido do
    Bruno, 27/10/2026): a partir da Mini gestão de risco do Painel, o PCP
    "aponta" os pedidos em risco (atrasados/vencendo) para os quais JÁ pediu
    ao comercial a revisão do prazo com o cliente — mantendo o alinhamento
    produção x PCP x comercial. Ciclo simples (só "já solicitei"): 1 linha por
    pedido (unique); desfazer apaga a linha (o histórico fica em
    HistoricoAlteracao, campo "revisao_prazo_solicitada").

    Tabela NOVA — criada sozinha pelo db.create_all() no startup, sem ALTER."""

    __tablename__ = "solicitacoes_revisao_prazo"

    id = db.Column(db.Integer, primary_key=True)
    pedido_id = db.Column(db.Integer, db.ForeignKey("pedidos.id"), nullable=False, unique=True, index=True)
    solicitado_em = db.Column(db.DateTime, default=datetime.utcnow, nullable=False)
    solicitado_por = db.Column(db.String(120), nullable=True)
    # Snapshot do prazo do cliente / previsão PCP no momento do apontamento,
    # pra comparar depois mesmo que o pedido mude.
    prazo_cliente_na_epoca = db.Column(db.Date, nullable=True)
    previsao_pcp_na_epoca = db.Column(db.Date, nullable=True)
    novo_prazo_sugerido = db.Column(db.Date, nullable=True)
    motivo = db.Column(db.Text, nullable=True)

    pedido = db.relationship("Pedido", backref=db.backref("solicitacao_revisao_prazo", uselist=False, cascade="all, delete-orphan"))

    @property
    def solicitado_em_brt(self):
        """solicitado_em (gravado em UTC) no horário de Brasília (UTC-3)."""
        return self.solicitado_em - timedelta(hours=3) if self.solicitado_em else None


class RiscoPedidoOculto(db.Model):
    """Pedido OCULTO da Mini gestão de risco de prazos (pedido do Bruno,
    27/10/2026): pedidos cujo contexto é muito fora da curva da carteira
    (ex.: atraso/antecipação gigantesco, caso do pedido 845) e que o PCP não
    quer ver nos alertas nem nos totais. 1 linha por pedido (unique); reexibir
    apaga a linha. Histórico fica em HistoricoAlteracao ("risco_prazo_oculto").

    Tabela NOVA — criada sozinha pelo db.create_all() no startup."""

    __tablename__ = "risco_pedidos_ocultos"

    id = db.Column(db.Integer, primary_key=True)
    pedido_id = db.Column(db.Integer, db.ForeignKey("pedidos.id"), nullable=False, unique=True, index=True)
    oculto_em = db.Column(db.DateTime, default=datetime.utcnow, nullable=False)
    oculto_por = db.Column(db.String(120), nullable=True)
    motivo = db.Column(db.Text, nullable=True)

    pedido = db.relationship("Pedido", backref=db.backref("risco_oculto", uselist=False, cascade="all, delete-orphan"))


class RiscoParadoOculto(db.Model):
    """Pedido ou OP/produto OCULTO da gestão de risco de PARADOS do Painel
    (pedido do Bruno: pedidos sem movimentação e OP/produto parado em fila e
    espera, 5/10/20 dias). tipo = "pedido" | "item"; ref_id = id do Pedido ou
    do ItemPedido. 1 linha por (tipo, ref_id); reexibir apaga a linha.
    Histórico fica em HistoricoAlteracao ("risco_parado_oculto").

    Tabela NOVA — criada sozinha pelo db.create_all() no startup."""

    __tablename__ = "risco_parados_ocultos"
    __table_args__ = (db.UniqueConstraint("tipo", "ref_id", name="uq_risco_parado_oculto"),)

    id = db.Column(db.Integer, primary_key=True)
    tipo = db.Column(db.String(10), nullable=False)
    ref_id = db.Column(db.Integer, nullable=False, index=True)
    oculto_em = db.Column(db.DateTime, default=datetime.utcnow, nullable=False)
    oculto_por = db.Column(db.String(120), nullable=True)
    motivo = db.Column(db.Text, nullable=True)


class LogisticaSync(db.Model):
    """Último dado recebido da Logística (API v1) para cada pedido de venda.

    Uma linha por pedido (chave = nº do pedido de venda normalizado, o mesmo
    critério que liga Produção e Operação). Guarda o JSON recebido — inclusive
    as remessas, para exibir "2 de 3 entregues" — e quando a Logística o
    alterou/quando o site o recebeu. Se existe linha (e não está cancelada), os
    campos de expedição/transporte do pedido ficam SOMENTE LEITURA no site."""

    __tablename__ = "logistica_sync"

    id = db.Column(db.Integer, primary_key=True)
    pedido_venda_norm = db.Column(db.String(60), unique=True, nullable=False, index=True)
    pedido_venda_logistica = db.Column(db.String(60), nullable=True)
    payload_json = db.Column(db.Text, nullable=False)
    atualizado_em_origem = db.Column(db.DateTime, nullable=True)  # UTC — quando a Logística alterou
    sincronizado_em = db.Column(db.DateTime, default=datetime.utcnow)  # UTC — quando o site recebeu
    cancelado = db.Column(db.Boolean, nullable=False, default=False)
    # True quando já foi gravado em pelo menos um PedidoOperacao (senão é tentado de novo
    # a cada sincronização — o pedido pode ser lançado no site depois de a Logística avisar).
    aplicado = db.Column(db.Boolean, nullable=False, default=False)


class LogisticaSyncEstado(db.Model):
    """Linha única (id=1) com o estado da sincronização: cursor incremental,
    última tentativa/sucesso/erro e "reserva" (lease) para só um worker do
    servidor sincronizar por vez."""

    __tablename__ = "logistica_sync_estado"

    id = db.Column(db.Integer, primary_key=True)
    cursor_atualizado_desde = db.Column(db.String(40), nullable=True)  # ISO UTC
    ultima_tentativa = db.Column(db.DateTime, nullable=True)
    ultimo_sucesso = db.Column(db.DateTime, nullable=True)
    ultimo_erro = db.Column(db.Text, nullable=True)
    ultimo_erro_em = db.Column(db.DateTime, nullable=True)
    lease_ate = db.Column(db.DateTime, nullable=True)
    ult_recebidos = db.Column(db.Integer, nullable=True)
    ult_aplicados = db.Column(db.Integer, nullable=True)
    ult_sem_pedido = db.Column(db.Integer, nullable=True)


# ---------------------------------------------------------------------------
# Chão de Fábrica — apontamento de início/fim de OP por setor (piloto: CORTE,
# Bruno 15/11/2026). Cada ITEM do pedido é uma Ordem de Produção. O líder do
# setor, no tablet, inicia/pausa/finaliza e informa quantas pessoas estão na
# OP; todo o resto (tempo líquido, hora-homem, tempo por peça) é CALCULADO
# dos eventos — nada é editado depois, só registrado.
# ---------------------------------------------------------------------------
APONTAMENTO_STATUS = ("EM_ANDAMENTO", "PAUSADO", "FINALIZADO")
APONTAMENTO_MOTIVOS_PAUSA = (
    "Falta de material",
    "Quebra / manutenção",
    "Almoço / intervalo",
    "Troca de prioridade",
    "Outro",
)


class Apontamento(db.Model):
    """Uma execução de uma OP (item do pedido) num setor. Pode haver mais de
    uma por item/setor (retrabalho), mas só UMA aberta (em andamento/pausada)."""

    __tablename__ = "apontamentos_producao"

    id = db.Column(db.Integer, primary_key=True)
    item_id = db.Column(db.Integer, db.ForeignKey("itens_pedido.id"), nullable=False, index=True)
    estacao = db.Column(db.String(40), nullable=False, index=True)
    status = db.Column(db.String(20), nullable=False, default="EM_ANDAMENTO", index=True)
    iniciado_em = db.Column(db.DateTime, nullable=False, default=datetime.utcnow)  # UTC
    finalizado_em = db.Column(db.DateTime, nullable=True)  # UTC
    quantidade_produzida = db.Column(db.Float, nullable=True)  # boas, NESTE apontamento (parcial é permitido)
    refugo = db.Column(db.Float, nullable=True)
    observacao = db.Column(db.String(300), nullable=True)
    # etapa do roteiro (ex.: "Corte"); o avanço da OP é somado por etapa
    etapa = db.Column(db.String(40), nullable=False, default="Corte", index=True)
    # True = o líder encerrou a OP nesta etapa mesmo sem atingir a quantidade pedida
    encerra_op = db.Column(db.Boolean, nullable=False, default=False)
    # como foi lançado: "TABLET" (cronômetro iniciar/finalizar) ou "RESUMO" (resumo do dia, no fim do expediente)
    origem = db.Column(db.String(10), nullable=False, default="TABLET")

    item = db.relationship("ItemPedido", backref=db.backref("apontamentos", lazy="select"))
    eventos = db.relationship("ApontamentoEvento", backref="apontamento", order_by="ApontamentoEvento.momento, ApontamentoEvento.id",
                              cascade="all, delete-orphan")

    # ---- cálculos a partir dos eventos ----
    def resumo(self, agora=None):
        """{'segundos_liquidos', 'segundos_pausa', 'hora_homem', 'hora_homem_extra', 'pessoas_atual', ...}.
        Tempo líquido = tempo trabalhando (sem pausas e SEM o almoço 12:00–13:00 BRT, que é descontado
        automaticamente nos apontamentos de cronômetro). Hora-homem = Σ tempo × pessoas. Hora EXTRA =
        o que cai fora de 08:00–17:00 em dia útil, ou qualquer horário de sábado/domingo."""
        agora = agora or datetime.utcnow()
        # OP esquecida aberta de um dia anterior: o relógio para às 17:00 (BRT) do dia em que começou,
        # senão o tempo/hora-homem explodiria durante a noite.
        dia_ini = (self.iniciado_em - timedelta(hours=3)).date() if self.iniciado_em else None
        if dia_ini and (agora - timedelta(hours=3)).date() > dia_ini:
            agora = min(agora, datetime.combine(dia_ini, datetime.min.time()) + timedelta(hours=20))
        # resumo do dia: as horas informadas já são as reais trabalhadas (não desconta almoço de novo)
        desconta_almoco = (self.origem or "TABLET") != "RESUMO"
        liquidos = 0.0
        extra_seg = 0.0
        pausa = 0.0
        hh_seg = 0.0
        hh_extra = 0.0
        pessoas = 1
        trabalhando_desde = None
        pausado_desde = None

        def fecha(t0, t1):
            nonlocal liquidos, extra_seg, hh_seg, hh_extra
            liq, ext = _segmento_trabalho(t0, t1, desconta_almoco)
            liquidos += liq
            extra_seg += ext
            hh_seg += liq * pessoas
            hh_extra += ext * pessoas

        for ev in self.eventos:
            t = ev.momento
            if ev.tipo in ("INICIO", "RETOMADA"):
                if pausado_desde is not None:
                    pausa += (t - pausado_desde).total_seconds()
                    pausado_desde = None
                if ev.pessoas:
                    pessoas = ev.pessoas
                trabalhando_desde = t
            elif ev.tipo == "PESSOAS":
                if trabalhando_desde is not None:
                    fecha(trabalhando_desde, t)
                    trabalhando_desde = t
                if ev.pessoas:
                    pessoas = ev.pessoas
            elif ev.tipo == "PAUSA":
                if trabalhando_desde is not None:
                    fecha(trabalhando_desde, t)
                    trabalhando_desde = None
                pausado_desde = t
            elif ev.tipo == "FIM":
                if trabalhando_desde is not None:
                    fecha(trabalhando_desde, t)
                    trabalhando_desde = None
                if pausado_desde is not None:
                    pausa += (t - pausado_desde).total_seconds()
                    pausado_desde = None
        if trabalhando_desde is not None and self.status == "EM_ANDAMENTO":
            fecha(trabalhando_desde, max(agora, trabalhando_desde))
        if pausado_desde is not None and self.status == "PAUSADO":
            pausa += max((agora - pausado_desde).total_seconds(), 0)
        return {
            "segundos_liquidos": liquidos, "segundos_pausa": pausa, "segundos_extra": extra_seg,
            "hora_homem": hh_seg / 3600.0, "hora_homem_extra": hh_extra / 3600.0,
            "pessoas_atual": pessoas, "pausado_desde": pausado_desde, "trabalhando_desde": trabalhando_desde,
        }


def _segmento_trabalho(t0, t1, desconta_almoco=True):
    """(segundos líquidos, segundos de hora extra) de um trecho trabalhado [t0, t1] em UTC.
    Regras da fábrica (BRT = UTC−3): expediente 08:00–17:00, almoço 12:00–13:00 (descontado),
    extra = fora do expediente em dia útil (17:00–19:00 etc.) e sábado/domingo inteiros."""
    if t1 <= t0:
        return 0.0, 0.0
    h = timedelta(hours=1)
    total = 0.0
    extra = 0.0
    d = (t0 - timedelta(hours=3)).date()
    ultimo = (t1 - timedelta(hours=3)).date()
    while d <= ultimo:
        base = datetime.combine(d, datetime.min.time()) + timedelta(hours=3)  # 00:00 BRT em UTC
        a, b = max(t0, base), min(t1, base + 24 * h)
        if b > a:
            partes = [(a, b)]
            if desconta_almoco:
                l0, l1 = base + 12 * h, base + 13 * h
                partes = []
                if a < l0:
                    partes.append((a, min(b, l0)))
                if b > l1:
                    partes.append((max(a, l1), b))
            fim_semana = d.weekday() >= 5
            for x0, x1 in partes:
                if x1 <= x0:
                    continue
                seg = (x1 - x0).total_seconds()
                total += seg
                if fim_semana:
                    extra += seg
                else:
                    n0, n1 = max(x0, base + 8 * h), min(x1, base + 17 * h)
                    extra += seg - max((n1 - n0).total_seconds(), 0.0)
        d += timedelta(days=1)
    return total, extra


class ApontamentoEvento(db.Model):
    """Linha do tempo do apontamento: INICIO, PAUSA, RETOMADA, PESSOAS (mudou o
    nº de pessoas), FIM. Só se acrescenta; nunca se edita."""

    __tablename__ = "apontamento_eventos"

    id = db.Column(db.Integer, primary_key=True)
    apontamento_id = db.Column(db.Integer, db.ForeignKey("apontamentos_producao.id"), nullable=False, index=True)
    tipo = db.Column(db.String(12), nullable=False)
    momento = db.Column(db.DateTime, nullable=False, default=datetime.utcnow)  # UTC
    pessoas = db.Column(db.Integer, nullable=True)
    motivo = db.Column(db.String(60), nullable=True)
    usuario_id = db.Column(db.Integer, db.ForeignKey("usuarios.id"), nullable=True)
    usuario_nome = db.Column(db.String(120), nullable=True)


class AutorizacaoFaturamento(db.Model):
    """Autorização de faturamento do pedido (Bruno, 26/11/2026): o documento
    impresso que leva a conclusão do pedido para a expedição. Uma por pedido
    (reimprimir/editar atualiza a mesma). A data de liberação efetiva NÃO é
    guardada aqui: vem do pedido (ItemPedido.liberacao_real), para nunca
    divergir da baixa."""

    __tablename__ = "autorizacoes_faturamento"

    id = db.Column(db.Integer, primary_key=True)
    pedido_id = db.Column(db.Integer, db.ForeignKey("pedidos.id"), nullable=False, unique=True, index=True)
    pedido = db.relationship("Pedido", backref=db.backref("autorizacao_faturamento", uselist=False, cascade="all, delete-orphan"))

    data_emissao = db.Column(db.Date, nullable=False)
    hora_emissao = db.Column(db.String(5), nullable=True)  # "HH:MM" (Brasília)
    # Coleta (v2, 26/11/2026): imediata, ou liberada a partir de dia + hora.
    coleta_imediata = db.Column(db.Boolean, nullable=False, default=True)
    coleta_data = db.Column(db.Date, nullable=True)
    coleta_hora = db.Column(db.String(5), nullable=True)
    cliente_doc = db.Column(db.String(160), nullable=True)  # nome como sai no documento (pode ser abreviado)
    observacoes = db.Column(db.Text, nullable=True)
    atualizado_por = db.Column(db.String(120), nullable=True)
    atualizado_em = db.Column(db.DateTime, default=datetime.utcnow, onupdate=datetime.utcnow)

    volumes = db.relationship(
        "AutorizacaoVolume", backref="autorizacao", cascade="all, delete-orphan",
        order_by="AutorizacaoVolume.ordem",
    )


class AutorizacaoVolume(db.Model):
    """Uma linha de volumes da autorização: "1X VOL. 500 X 360 X 360 — 3 KGS"
    (medidas em mm; pesos em kg, da linha toda)."""

    __tablename__ = "autorizacao_volumes"

    id = db.Column(db.Integer, primary_key=True)
    autorizacao_id = db.Column(db.Integer, db.ForeignKey("autorizacoes_faturamento.id"), nullable=False, index=True)
    ordem = db.Column(db.Integer, nullable=False, default=0)
    quantidade = db.Column(db.Integer, nullable=False, default=1)
    tipo = db.Column(db.String(30), nullable=False, default="VOL.")
    comprimento = db.Column(db.Float, nullable=True)
    largura = db.Column(db.Float, nullable=True)
    altura = db.Column(db.Float, nullable=True)
    peso_bruto = db.Column(db.Float, nullable=True)
    peso_liquido = db.Column(db.Float, nullable=True)


class FaturamentoRealizadoMes(db.Model):
    """Faturamento REALIZADO de um mês: a planilha do Fiscal que o Bruno envia no fim
    do mês na tela "Faturamento e Projeção" (02/12/2026). Uma por (ano, mês); enviar de
    novo substitui. Guarda o arquivo para poder trocar as colunas lidas sem reenviar."""

    __tablename__ = "faturamento_realizado_meses"
    __table_args__ = (db.UniqueConstraint("ano", "mes", name="uq_fat_realizado_ano_mes"),)

    id = db.Column(db.Integer, primary_key=True)
    ano = db.Column(db.Integer, nullable=False, index=True)
    mes = db.Column(db.Integer, nullable=False)
    arquivo_nome = db.Column(db.String(200), nullable=True)
    arquivo_bytes = db.Column(db.LargeBinary, nullable=True)
    colunas_json = db.Column(db.Text, nullable=True)  # {"mapa": {papel: idx}, "colunas": {papel: título}, "cabecalhos": [[idx, título]], "avisos": []}
    total = db.Column(db.Float, nullable=False, default=0.0)
    n_linhas = db.Column(db.Integer, nullable=False, default=0)
    n_nfs = db.Column(db.Integer, nullable=False, default=0)
    colunas_pendentes = db.Column(db.Boolean, nullable=False, default=False)  # valor não detectado: escolher colunas
    enviado_em = db.Column(db.DateTime, default=datetime.utcnow)
    enviado_por = db.Column(db.String(120), nullable=True)

    linhas = db.relationship("FaturamentoRealizadoLinha", backref="mes_ref", cascade="all, delete-orphan",
                             order_by="FaturamentoRealizadoLinha.id")


class FaturamentoRealizadoLinha(db.Model):
    __tablename__ = "faturamento_realizado_linhas"

    id = db.Column(db.Integer, primary_key=True)
    mes_id = db.Column(db.Integer, db.ForeignKey("faturamento_realizado_meses.id"), nullable=False, index=True)
    data = db.Column(db.Date, nullable=True)
    nf = db.Column(db.String(40), nullable=True)
    cliente = db.Column(db.String(200), nullable=True)
    pedido = db.Column(db.String(60), nullable=True)
    valor = db.Column(db.Float, nullable=False, default=0.0)


class FaturamentoRealizadoManual(db.Model):
    """Faturamento REALIZADO do mês digitado à mão (Bruno, 02/12/2026: "vou incluir manualmente o total do
    faturamento"). É o valor considerado no realizado; a planilha do Fiscal (FaturamentoRealizadoMes) passa a
    ser opcional e só serve para conferir as notas com a operação. Um por (ano, mês)."""

    __tablename__ = "faturamento_realizado_manual"
    __table_args__ = (db.UniqueConstraint("ano", "mes", name="uq_fat_manual_ano_mes"),)

    id = db.Column(db.Integer, primary_key=True)
    ano = db.Column(db.Integer, nullable=False, index=True)
    mes = db.Column(db.Integer, nullable=False)
    valor = db.Column(db.Float, nullable=False, default=0.0)
    atualizado_em = db.Column(db.DateTime, default=datetime.utcnow)
    atualizado_por = db.Column(db.String(120), nullable=True)


class FaturamentoComentarioMes(db.Model):
    """Comentário livre de um mês na tela "Faturamento e Projeção" (Bruno, 02/12/2026): explica o desvio entre o
    faturamento projetado e o realizado (ex.: "projetos especiais"). Um por (ano, mês); texto vazio remove."""

    __tablename__ = "faturamento_comentarios_mes"
    __table_args__ = (db.UniqueConstraint("ano", "mes", name="uq_fat_coment_ano_mes"),)

    id = db.Column(db.Integer, primary_key=True)
    ano = db.Column(db.Integer, nullable=False, index=True)
    mes = db.Column(db.Integer, nullable=False)
    texto = db.Column(db.Text, nullable=False, default="")
    atualizado_em = db.Column(db.DateTime, default=datetime.utcnow)
    atualizado_por = db.Column(db.String(120), nullable=True)
