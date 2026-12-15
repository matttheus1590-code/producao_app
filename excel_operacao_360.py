"""Excel gerencial da Operação 360 (Gestão Operação).

Pedido do Bruno (15/12/2026): "melhora visualmente o relatório que é gerado via Excel, quero que
detalhe mais as opções de gerar o relatório mês a mês, desde inclusão de pedido, projeção PCP, NFs
emitidas, lead time de toda a operação (PCP/produção, frete etc.)".

Este módulo só MONTA a planilha (openpyxl) a partir de linhas já calculadas pelo app.py — não toca
banco nem Flask, então dá pra testar isolado. Cada linha é um dict (ver `CAMPOS_LINHA`) com datas
como `datetime.date` e valores numéricos como número (nada de texto formatado), para que o Excel
continue filtrando, somando e ordenando normalmente.

Abas: Resumo · Mês a mês · Lead time mensal · Frete e transportadoras · Pedidos · Leia-me.
"""
import io
from datetime import date, datetime
from statistics import mean, median

from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.chart.series import SeriesLabel
from openpyxl.formatting.rule import CellIsRule, ColorScaleRule, DataBarRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.properties import PageSetupProperties

# ---------------------------------------------------------------- paleta (mesma da apresentação)
AZUL = "1B3A6B"
AZUL_MEDIO = "2F5597"
AZUL_CLARO = "DCE6F5"
LARANJA = "C84B1E"
LARANJA_CLARO = "FBE5DA"
VERDE = "1E8449"
VERDE_CLARO = "D5F0DD"
VERMELHO = "B03A2E"
VERMELHO_CLARO = "F8D7D3"
AMARELO_CLARO = "FFF4CC"
CINZA = "6B7280"
CINZA_CLARO = "F3F4F6"
CINZA_BORDA = "D1D5DB"
BRANCO = "FFFFFF"
FONTE = "Calibri"

_MESES = ("Jan", "Fev", "Mar", "Abr", "Mai", "Jun", "Jul", "Ago", "Set", "Out", "Nov", "Dez")

FMT_DATA = "dd/mm/yyyy"
FMT_INT = "#,##0"
FMT_DIAS = '#,##0.0" d"'
FMT_DIAS_INT = '#,##0" d"'
FMT_MOEDA = '"R$" #,##0.00'
FMT_MOEDA_INT = '"R$" #,##0'
FMT_PCT = "0.0%"

CAMPOS_LINHA = (
    "pedido", "cliente", "vendedor", "uf", "regiao", "status", "frete", "transportadora",
    "d_inclusao", "d_solicitada", "d_prev_pcp", "d_lib_pcp", "semana_pcp", "mes_pcp",
    "nf_numero", "d_nf", "valor_nf", "d_expedido", "d_prev_entrega", "d_entrega_transp", "d_entregue",
    "valor_pedido", "custo", "qualidade", "otd", "otd_dias",
)


def _fonte(**kw):
    kw.setdefault("name", FONTE)
    kw.setdefault("size", 10)
    return Font(**kw)


def _fill(hex_):
    return PatternFill("solid", start_color=hex_, end_color=hex_)


_FINA = Side(style="thin", color=CINZA_BORDA)
_BORDA = Border(left=_FINA, right=_FINA, top=_FINA, bottom=_FINA)


def _rotulo_mes(ym):
    return f"{_MESES[ym[1] - 1]}/{ym[0]}"


def _ym(d):
    return (d.year, d.month) if d else None


def _dias(a, b):
    """b − a em dias (None se faltar uma das datas)."""
    if a and b:
        return (b - a).days
    return None


def _media(valores):
    v = [x for x in valores if x is not None]
    return mean(v) if v else None


# ---------------------------------------------------------------- cálculo por linha
def enriquecer_linhas(linhas):
    """Acrescenta a cada linha os lead times de CADA etapa da operação (em dias corridos):

    comercial   inclusão → data solicitada pelo cliente (prazo concedido)
    pcp         inclusão → liberação PCP real (PCP/produção)
    desvio_pcp  liberação real − liberação prevista (+ = atrasou)
    faturamento liberação PCP → emissão da NF
    expedicao   emissão da NF → saída do pedido (expedido)
    frete       saída → chegada (confirmação da transportadora; sem ela, entrega ao cliente)
    ciclo       inclusão → entrega ao cliente (lead time total da operação)
    """
    for r in linhas:
        r["lt_comercial"] = _dias(r.get("d_inclusao"), r.get("d_solicitada"))
        r["lt_pcp"] = _dias(r.get("d_inclusao"), r.get("d_lib_pcp"))
        r["lt_desvio_pcp"] = _dias(r.get("d_prev_pcp"), r.get("d_lib_pcp"))
        r["lt_faturamento"] = _dias(r.get("d_lib_pcp"), r.get("d_nf"))
        r["lt_expedicao"] = _dias(r.get("d_nf"), r.get("d_expedido"))
        chegada = r.get("d_entrega_transp") or r.get("d_entregue")
        r["lt_frete"] = _dias(r.get("d_expedido"), chegada)
        r["lt_ciclo"] = _dias(r.get("d_inclusao"), r.get("d_entregue"))
    return linhas


ETAPAS = (
    ("lt_comercial", "Comercial", "Inclusão → data solicitada"),
    ("lt_pcp", "PCP / Produção", "Inclusão → liberação PCP"),
    ("lt_faturamento", "Faturamento", "Liberação PCP → emissão NF"),
    ("lt_expedicao", "Expedição", "Emissão NF → saída"),
    ("lt_frete", "Frete / Transporte", "Saída → chegada"),
    ("lt_ciclo", "Ciclo total", "Inclusão → entrega ao cliente"),
)


# ---------------------------------------------------------------- helpers visuais
def _banner(ws, titulo, subtitulo, ultima_col, filtros=None):
    ws.sheet_view.showGridLines = False
    ws.merge_cells(start_row=1, start_column=1, end_row=2, end_column=ultima_col)
    c = ws.cell(row=1, column=1, value=titulo)
    c.font = _fonte(size=20, bold=True, color=BRANCO)
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    for col in range(1, ultima_col + 1):
        for lin in (1, 2):
            ws.cell(row=lin, column=col).fill = _fill(AZUL)
    ws.row_dimensions[1].height = 22
    ws.row_dimensions[2].height = 22
    ws.merge_cells(start_row=3, start_column=1, end_row=3, end_column=ultima_col)
    s = ws.cell(row=3, column=1, value=subtitulo)
    s.font = _fonte(size=9, italic=True, color=CINZA)
    s.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    for col in range(1, ultima_col + 1):
        ws.cell(row=3, column=col).fill = _fill(CINZA_CLARO)
    ws.row_dimensions[3].height = 16
    proxima = 4
    if filtros:
        ws.merge_cells(start_row=4, start_column=1, end_row=4, end_column=ultima_col)
        f = ws.cell(row=4, column=1, value="🔎 Recorte: " + filtros)
        f.font = _fonte(size=9, color=AZUL)
        f.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)
        ws.row_dimensions[4].height = 30
        proxima = 5
    return proxima


def _secao(ws, linha, col_ini, col_fim, texto):
    ws.merge_cells(start_row=linha, start_column=col_ini, end_row=linha, end_column=col_fim)
    c = ws.cell(row=linha, column=col_ini, value=texto)
    c.font = _fonte(size=12, bold=True, color=LARANJA)
    c.alignment = Alignment(vertical="center")
    for col in range(col_ini, col_fim + 1):
        ws.cell(row=linha, column=col).border = Border(bottom=Side(style="medium", color=LARANJA))
    ws.row_dimensions[linha].height = 20


def _cabecalho(ws, linha, col_ini, rotulos, cor=AZUL, altura=32):
    for i, rot in enumerate(rotulos):
        c = ws.cell(row=linha, column=col_ini + i, value=rot)
        c.font = _fonte(bold=True, color=BRANCO, size=10)
        c.fill = _fill(cor)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = _BORDA
    ws.row_dimensions[linha].height = altura


def _grupo(ws, linha, col_ini, col_fim, texto, cor):
    if col_fim > col_ini:
        ws.merge_cells(start_row=linha, start_column=col_ini, end_row=linha, end_column=col_fim)
    c = ws.cell(row=linha, column=col_ini, value=texto)
    c.font = _fonte(bold=True, color=BRANCO, size=10)
    c.alignment = Alignment(horizontal="center", vertical="center")
    for col in range(col_ini, col_fim + 1):
        ws.cell(row=linha, column=col).fill = _fill(cor)
        ws.cell(row=linha, column=col).border = _BORDA
    ws.row_dimensions[linha].height = 20


def _celula(ws, linha, col, valor, fmt=None, zebra=False, negrito=False, alinhar=None, cor=None):
    c = ws.cell(row=linha, column=col, value=valor)
    c.font = _fonte(bold=negrito, color=cor) if cor else _fonte(bold=negrito)
    c.border = _BORDA
    if zebra:
        c.fill = _fill(CINZA_CLARO)
    if fmt:
        c.number_format = fmt
    if alinhar:
        c.alignment = Alignment(horizontal=alinhar, vertical="center")
    elif isinstance(valor, (int, float)):
        c.alignment = Alignment(horizontal="right", vertical="center")
    else:
        c.alignment = Alignment(vertical="center")
    return c


def _linha_total(ws, linha, col_ini, col_fim):
    for col in range(col_ini, col_fim + 1):
        c = ws.cell(row=linha, column=col)
        c.font = _fonte(bold=True, color=AZUL)
        c.fill = _fill(AZUL_CLARO)
        c.border = Border(left=_FINA, right=_FINA, bottom=_FINA, top=Side(style="medium", color=AZUL))


def _larguras(ws, larguras):
    for i, w in enumerate(larguras, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w


def _pagina(ws, paisagem=True):
    ws.page_setup.orientation = "landscape" if paisagem else "portrait"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws.print_options.horizontalCentered = True
    ws.page_margins.left = ws.page_margins.right = 0.4
    ws.page_margins.top = ws.page_margins.bottom = 0.5
    ws.oddFooter.center.text = "Operação 360 · página &P de &N"
    ws.oddFooter.center.size = 8


def _meses_do_intervalo(linhas, campos):
    """Todos os meses (ano, mês) entre o primeiro e o último evento encontrado — sem buracos,
    para o "mês a mês" mostrar também os meses vazios."""
    chaves = set()
    for r in linhas:
        for campo in campos:
            ym = r.get(campo) if campo == "mes_pcp" else _ym(r.get(campo))
            if ym:
                chaves.add(ym)
    if not chaves:
        return []
    ini, fim = min(chaves), max(chaves)
    meses, (a, m) = [], ini
    while (a, m) <= fim:
        meses.append((a, m))
        a, m = (a + 1, 1) if m == 12 else (a, m + 1)
    return meses[:240]


def _estat(valores):
    v = [x for x in valores if x is not None]
    if not v:
        return None
    return {"n": len(v), "media": mean(v), "mediana": median(v), "min": min(v), "max": max(v)}


# ---------------------------------------------------------------- aba Resumo
def _aba_resumo(wb, linhas, ctx):
    ws = wb.active
    ws.title = "Resumo"
    ws.sheet_properties.tabColor = AZUL
    N = 14
    _larguras(ws, [13.5] * N)
    base = _banner(ws, "Operação 360 — Relatório gerencial",
                   f"4Pipe Solutions · Gestão Operação · gerado em {ctx['gerado_em']}"
                   + (f" por {ctx['usuario']}" if ctx.get("usuario") else ""),
                   N, ctx.get("filtros_texto"))
    # navegação
    linha_nav = base
    ws.cell(row=linha_nav, column=1, value="Ir para →").font = _fonte(size=9, bold=True, color=CINZA)
    destinos = ["Mês a mês", "Lead time mensal", "Frete e transportadoras", "Pedidos", "Leia-me"]
    col = 2
    for nome in destinos:
        ws.merge_cells(start_row=linha_nav, start_column=col, end_row=linha_nav, end_column=col + 1)
        c = ws.cell(row=linha_nav, column=col, value=nome)
        c.hyperlink = f"#'{nome}'!A1"
        c.font = _fonte(size=10, bold=True, color=AZUL_MEDIO, underline="single")
        c.alignment = Alignment(horizontal="center")
        col += 2
    ws.row_dimensions[linha_nav].height = 20

    # KPIs
    total = len(linhas)
    valor_total = sum(r.get("valor_pedido") or 0 for r in linhas)
    com_nf = [r for r in linhas if r.get("d_nf")]
    valor_nf = sum(r.get("valor_nf") or 0 for r in com_nf)
    entregues = [r for r in linhas if r.get("d_entregue")]
    avaliados = [r for r in linhas if r.get("otd") in ("Sim", "Não")]
    no_prazo = sum(1 for r in avaliados if r["otd"] == "Sim")
    pct_otd = (no_prazo / len(avaliados)) if avaliados else None
    ciclo = _media(r["lt_ciclo"] for r in linhas)
    pcp = _media(r["lt_pcp"] for r in linhas)
    cards = [
        ("PEDIDOS NO RECORTE", total, FMT_INT, f"{len(entregues)} já entregues", AZUL),
        ("VALOR DOS PEDIDOS", valor_total, FMT_MOEDA_INT, "soma do valor de pedido", AZUL),
        ("FATURADO (NF EMITIDA)", valor_nf, FMT_MOEDA_INT, f"{len(com_nf)} NFs emitidas", LARANJA),
        ("NFs EMITIDAS", len(com_nf), FMT_INT,
         f"{(len(com_nf) / total):.0%} dos pedidos" if total else "—", LARANJA),
        ("OTD (NO PRAZO)", pct_otd, FMT_PCT,
         f"{no_prazo} de {len(avaliados)} entregas avaliadas" if avaliados else "sem entregas avaliadas", VERDE),
        ("PCP / PRODUÇÃO (MÉD.)", pcp, FMT_DIAS, "inclusão → liberação PCP", AZUL_MEDIO),
        ("CICLO TOTAL (MÉD.)", ciclo, FMT_DIAS, "inclusão → entrega ao cliente", AZUL_MEDIO),
    ]
    lin = linha_nav + 2
    for i, (rotulo, valor, fmt, sub, cor) in enumerate(cards):
        c0 = 1 + i * 2
        ws.merge_cells(start_row=lin, start_column=c0, end_row=lin, end_column=c0 + 1)
        ws.merge_cells(start_row=lin + 1, start_column=c0, end_row=lin + 2, end_column=c0 + 1)
        ws.merge_cells(start_row=lin + 3, start_column=c0, end_row=lin + 3, end_column=c0 + 1)
        a = ws.cell(row=lin, column=c0, value=rotulo)
        a.font = _fonte(size=8, bold=True, color=BRANCO)
        a.alignment = Alignment(horizontal="center", vertical="center")
        b = ws.cell(row=lin + 1, column=c0, value=valor if valor is not None else "—")
        b.font = _fonte(size=17 if fmt in (FMT_MOEDA_INT,) else 20, bold=True, color=cor)
        b.number_format = fmt
        b.alignment = Alignment(horizontal="center", vertical="center")
        d = ws.cell(row=lin + 3, column=c0, value=sub)
        d.font = _fonte(size=8, italic=True, color=CINZA)
        d.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        for rr in range(lin, lin + 4):
            for cc in (c0, c0 + 1):
                cel = ws.cell(row=rr, column=cc)
                if rr == lin:
                    cel.fill = _fill(cor)
                else:
                    cel.fill = _fill("F8FAFD")
                cel.border = Border(
                    left=Side(style="thin", color=CINZA_BORDA) if cc == c0 else None,
                    right=Side(style="thin", color=CINZA_BORDA) if cc == c0 + 1 else None,
                    bottom=Side(style="thin", color=CINZA_BORDA) if rr == lin + 3 else None,
                    top=Side(style="thin", color=CINZA_BORDA) if rr == lin else None,
                )
    ws.row_dimensions[lin].height = 18
    ws.row_dimensions[lin + 1].height = 20
    ws.row_dimensions[lin + 2].height = 20
    ws.row_dimensions[lin + 3].height = 24

    # funil por status
    lin += 5
    _secao(ws, lin, 1, 6, "Funil por status do pedido")
    _secao(ws, lin, 8, 14, "Lead time por etapa da operação (dias)")
    cab = lin + 1
    _cabecalho(ws, cab, 1, ["Status", "", "Pedidos", "% do total", "Valor (R$)", ""])
    ws.merge_cells(start_row=cab, start_column=1, end_row=cab, end_column=2)
    ws.merge_cells(start_row=cab, start_column=5, end_row=cab, end_column=6)
    ordem_status = []
    for r in linhas:
        if r.get("status") not in ordem_status:
            ordem_status.append(r.get("status"))
    ordem_status = sorted(ordem_status, key=lambda s: ctx.get("ordem_status", {}).get(s, 99))
    r0 = cab + 1
    for i, st in enumerate(ordem_status):
        sub = [r for r in linhas if r.get("status") == st]
        rr = r0 + i
        ws.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=2)
        ws.merge_cells(start_row=rr, start_column=5, end_row=rr, end_column=6)
        _celula(ws, rr, 1, st, zebra=i % 2 == 1)
        ws.cell(row=rr, column=2).border = _BORDA
        _celula(ws, rr, 3, len(sub), FMT_INT, zebra=i % 2 == 1)
        _celula(ws, rr, 4, len(sub) / total if total else 0, FMT_PCT, zebra=i % 2 == 1)
        _celula(ws, rr, 5, sum(x.get("valor_pedido") or 0 for x in sub), FMT_MOEDA_INT, zebra=i % 2 == 1)
        ws.cell(row=rr, column=6).border = _BORDA
    if ordem_status:
        ultimo = r0 + len(ordem_status) - 1
        ws.conditional_formatting.add(f"C{r0}:C{ultimo}", DataBarRule(
            start_type="num", start_value=0, end_type="max", color="5B9BD5", showValue=True))
        rt = ultimo + 1
        ws.merge_cells(start_row=rt, start_column=1, end_row=rt, end_column=2)
        ws.merge_cells(start_row=rt, start_column=5, end_row=rt, end_column=6)
        _celula(ws, rt, 1, "Total")
        _celula(ws, rt, 3, f"=SUM(C{r0}:C{ultimo})", FMT_INT)
        _celula(ws, rt, 4, f"=SUM(D{r0}:D{ultimo})", FMT_PCT)
        _celula(ws, rt, 5, f"=SUM(E{r0}:E{ultimo})", FMT_MOEDA_INT)
        _linha_total(ws, rt, 1, 6)
        fim_funil = rt
    else:
        fim_funil = cab

    # lead time por etapa
    _cabecalho(ws, cab, 8, ["Etapa", "", "Média", "Mediana", "Mínimo", "Máximo", "Pedidos"])
    ws.merge_cells(start_row=cab, start_column=8, end_row=cab, end_column=9)
    r_et0 = cab + 1
    for i, (campo, nome, desc) in enumerate(ETAPAS):
        e = _estat(r[campo] for r in linhas)
        rr = r_et0 + i
        ws.merge_cells(start_row=rr, start_column=8, end_row=rr, end_column=9)
        z = i % 2 == 1
        _celula(ws, rr, 8, nome, zebra=z, negrito=(campo == "lt_ciclo"))
        ws.cell(row=rr, column=9).border = _BORDA
        if e:
            _celula(ws, rr, 10, round(e["media"], 1), FMT_DIAS, z, negrito=True)
            _celula(ws, rr, 11, e["mediana"], FMT_DIAS, z)
            _celula(ws, rr, 12, e["min"], FMT_DIAS_INT, z)
            _celula(ws, rr, 13, e["max"], FMT_DIAS_INT, z)
            _celula(ws, rr, 14, e["n"], FMT_INT, z)
        else:
            for cc in range(10, 15):
                _celula(ws, rr, cc, "—", zebra=z, alinhar="center")
    r_et_fim = r_et0 + len(ETAPAS) - 1
    ws.conditional_formatting.add(f"J{r_et0}:J{r_et_fim - 1}", DataBarRule(
        start_type="num", start_value=0, end_type="max", color="F4B183", showValue=True))
    nota = r_et_fim + 1
    ws.merge_cells(start_row=nota, start_column=8, end_row=nota + 1, end_column=14)
    n = ws.cell(row=nota, column=8, value="Cada etapa considera só os pedidos que têm as duas datas "
                                          "daquela etapa. Definições na aba Leia-me.")
    n.font = _fonte(size=8, italic=True, color=CINZA)
    n.alignment = Alignment(wrap_text=True, vertical="top")

    # gráfico de lead time por etapa
    grafico_lin = max(fim_funil, nota + 1) + 2
    if any(_estat(r[c] for r in linhas) for c, _, _ in ETAPAS):
        # tabela auxiliar (escondida atrás do gráfico não — fica visível, discreta, na própria aba Lead time mensal)
        _secao(ws, grafico_lin, 1, 14, "Onde o tempo é gasto — média por etapa (dias)")
        aux_col = 17  # Q:R fora da área de impressão
        ws.cell(row=grafico_lin + 1, column=aux_col, value="Etapa").font = _fonte(size=8, color=CINZA)
        ws.cell(row=grafico_lin + 1, column=aux_col + 1, value="Média (dias)").font = _fonte(size=8, color=CINZA)
        k = 0
        for campo, nome, _ in ETAPAS:
            if campo == "lt_ciclo":
                continue
            e = _estat(r[campo] for r in linhas)
            ws.cell(row=grafico_lin + 2 + k, column=aux_col, value=nome).font = _fonte(size=8, color=CINZA)
            c = ws.cell(row=grafico_lin + 2 + k, column=aux_col + 1, value=round(e["media"], 1) if e else 0)
            c.font = _fonte(size=8, color=CINZA)
            k += 1
        ch = BarChart()
        ch.type = "bar"
        ch.style = 10
        ch.title = None
        ch.legend = None
        ch.y_axis.title = "dias (média)"
        ch.x_axis.scaling.orientation = "maxMin"
        ch.y_axis.majorGridlines = None
        ch.y_axis.delete = False
        ch.x_axis.delete = False
        dados = Reference(ws, min_col=aux_col + 1, min_row=grafico_lin + 1, max_row=grafico_lin + 1 + k)
        cats = Reference(ws, min_col=aux_col, min_row=grafico_lin + 2, max_row=grafico_lin + 1 + k)
        ch.add_data(dados, titles_from_data=True)
        ch.set_categories(cats)
        ch.series[0].graphicalProperties.solidFill = LARANJA
        ch.dataLabels = DataLabelList()
        ch.dataLabels.showVal = True
        ch.dataLabels.showSerName = False
        ch.dataLabels.showCatName = False
        ch.dataLabels.showLegendKey = False
        ch.gapWidth = 60
        ch.height = 7.5
        ch.width = 30
        ws.add_chart(ch, f"A{grafico_lin + 1}")
    _pagina(ws)
    ws.print_area = f"A1:N{grafico_lin + 18}"


# ---------------------------------------------------------------- aba Mês a mês
def _aba_mes_a_mes(wb, linhas, ctx):
    ws = wb.create_sheet("Mês a mês")
    ws.sheet_properties.tabColor = LARANJA
    N = 13
    _larguras(ws, [12, 10, 16, 10, 16, 10, 16, 14, 10, 10, 10, 13, 17])
    base = _banner(ws, "Mês a mês — inclusão, projeção PCP, NFs, expedição e entrega",
                   "Cada bloco conta o pedido no mês em que o evento acontece (ou está projetado). "
                   "Um mesmo pedido pode aparecer em meses diferentes em cada bloco.",
                   N, ctx.get("filtros_texto"))
    g, h = base + 1, base + 2
    _grupo(ws, g, 1, 1, "", AZUL)
    _grupo(ws, g, 2, 3, "📥 INCLUSÃO DO PEDIDO", AZUL)
    _grupo(ws, g, 4, 5, "🗓️ PROJEÇÃO PCP", AZUL_MEDIO)
    _grupo(ws, g, 6, 7, "🧾 NF EMITIDA", LARANJA)
    _grupo(ws, g, 8, 8, "🚚 EXPEDIÇÃO", "7F6000")
    _grupo(ws, g, 9, 11, "✅ ENTREGA AO CLIENTE", VERDE)
    _grupo(ws, g, 12, 13, "SALDO", CINZA)
    _cabecalho(ws, h, 1, ["Mês", "Pedidos", "Valor (R$)", "Pedidos", "Valor (R$)", "NFs", "Valor NF (R$)",
                          "Pedidos expedidos", "Entregues", "No prazo", "OTD %", "Nº de pedidos\n(incl. − NF)",
                          "Valor (R$)\n(incl. − NF)"], cor="374151", altura=34)
    meses = _meses_do_intervalo(linhas, ["d_inclusao", "mes_pcp", "d_nf", "d_expedido", "d_entregue"])
    r0 = h + 1
    for i, ym in enumerate(meses):
        rr = r0 + i
        z = i % 2 == 1
        inc = [r for r in linhas if _ym(r.get("d_inclusao")) == ym]
        pcp = [r for r in linhas if r.get("mes_pcp") == ym]
        nf = [r for r in linhas if _ym(r.get("d_nf")) == ym]
        exp = [r for r in linhas if _ym(r.get("d_expedido")) == ym]
        ent = [r for r in linhas if _ym(r.get("d_entregue")) == ym]
        aval = [r for r in ent if r.get("otd") in ("Sim", "Não")]
        prazo = sum(1 for r in aval if r["otd"] == "Sim")
        _celula(ws, rr, 1, _rotulo_mes(ym), zebra=z, negrito=True, alinhar="center")
        _celula(ws, rr, 2, len(inc), FMT_INT, z)
        _celula(ws, rr, 3, sum(r.get("valor_pedido") or 0 for r in inc), FMT_MOEDA_INT, z)
        _celula(ws, rr, 4, len(pcp), FMT_INT, z)
        _celula(ws, rr, 5, sum(r.get("valor_pedido") or 0 for r in pcp), FMT_MOEDA_INT, z)
        _celula(ws, rr, 6, len(nf), FMT_INT, z)
        _celula(ws, rr, 7, sum(r.get("valor_nf") or 0 for r in nf), FMT_MOEDA_INT, z)
        _celula(ws, rr, 8, len(exp), FMT_INT, z)
        _celula(ws, rr, 9, len(ent), FMT_INT, z)
        _celula(ws, rr, 10, prazo, FMT_INT, z)
        _celula(ws, rr, 11, (prazo / len(aval)) if aval else None, FMT_PCT, z)
        _celula(ws, rr, 12, f"=B{rr}-F{rr}", '#,##0;[Red]-#,##0', z)
        _celula(ws, rr, 13, f"=C{rr}-G{rr}", '"R$" #,##0;[Red]-"R$" #,##0', z)
    if meses:
        ult = r0 + len(meses) - 1
        rt = ult + 1
        _celula(ws, rt, 1, "TOTAL", alinhar="center")
        for col, fmt in ((2, FMT_INT), (3, FMT_MOEDA_INT), (4, FMT_INT), (5, FMT_MOEDA_INT), (6, FMT_INT),
                         (7, FMT_MOEDA_INT), (8, FMT_INT), (9, FMT_INT), (10, FMT_INT)):
            L = get_column_letter(col)
            _celula(ws, rt, col, f"=SUM({L}{r0}:{L}{ult})", fmt)
        _celula(ws, rt, 11, f"=IF(I{rt}>0,J{rt}/I{rt},\"\")", FMT_PCT)
        _celula(ws, rt, 12, f"=B{rt}-F{rt}", '#,##0;[Red]-#,##0')
        _celula(ws, rt, 13, f"=C{rt}-G{rt}", '"R$" #,##0;[Red]-"R$" #,##0')
        _linha_total(ws, rt, 1, N)
        for col_letra, cor in (("C", "9DC3E6"), ("E", "8EA9DB"), ("G", "F4B183")):
            ws.conditional_formatting.add(f"{col_letra}{r0}:{col_letra}{ult}", DataBarRule(
                start_type="num", start_value=0, end_type="max", color=cor, showValue=True))
        ws.conditional_formatting.add(f"K{r0}:K{ult}", ColorScaleRule(
            start_type="num", start_value=0.5, start_color="F8696B",
            mid_type="num", mid_value=0.85, mid_color="FFEB84",
            end_type="num", end_value=1, end_color="63BE7B"))
        ws.freeze_panes = ws.cell(row=r0, column=2)
        # gráficos
        gl = rt + 3
        _secao(ws, gl, 1, N, "Valor por mês: incluído × projetado PCP × faturado (NF)")
        ch = BarChart()
        ch.type = "col"
        ch.style = 10
        ch.grouping = "clustered"
        ch.y_axis.title = "R$"
        ch.y_axis.numFmt = '#,##0'
        ch.y_axis.delete = False
        ch.x_axis.delete = False
        ch.legend.position = "b"
        for col in (3, 5, 7):
            ref = Reference(ws, min_col=col, min_row=h, max_row=ult)
            ch.add_data(ref, titles_from_data=True)
        ch.set_categories(Reference(ws, min_col=1, min_row=r0, max_row=ult))
        for s, cor, nome in zip(ch.series, ("2F5597", "9DC3E6", LARANJA), ("Incluído", "Projeção PCP", "Faturado (NF)")):
            s.graphicalProperties.solidFill = cor
            s.graphicalProperties.line.solidFill = cor
            s.tx = SeriesLabel(v=nome)
        ch.gapWidth = 70
        ch.height = 8.5
        ch.width = 27
        ws.add_chart(ch, f"A{gl + 1}")
        gl2 = gl + 19
        _secao(ws, gl2, 1, N, "Pedidos por mês: incluídos × NFs emitidas × entregues")
        ch2 = LineChart()
        ch2.style = 12
        ch2.y_axis.title = "pedidos"
        ch2.y_axis.delete = False
        ch2.x_axis.delete = False
        ch2.legend.position = "b"
        for col in (2, 6, 9):
            ch2.add_data(Reference(ws, min_col=col, min_row=h, max_row=ult), titles_from_data=True)
        ch2.set_categories(Reference(ws, min_col=1, min_row=r0, max_row=ult))
        for s, cor, nome in zip(ch2.series, ("2F5597", LARANJA, VERDE), ("Incluídos", "NFs emitidas", "Entregues")):
            s.graphicalProperties.line.solidFill = cor
            s.graphicalProperties.line.width = 28000
            s.marker.symbol = "circle"
            s.marker.graphicalProperties.solidFill = cor
            s.tx = SeriesLabel(v=nome)
            s.smooth = False
        ch2.height = 8.5
        ch2.width = 27
        ws.add_chart(ch2, f"A{gl2 + 1}")
    else:
        ws.cell(row=r0, column=1, value="Sem datas suficientes no recorte para montar o mês a mês.").font = _fonte(italic=True, color=CINZA)
    _pagina(ws)


# ---------------------------------------------------------------- aba Lead time mensal
def _bloco_lead_mensal(ws, linha, titulo, linhas, meses, chave_mes, rotulo_n, com_otd=False):
    N = 11 if com_otd else 10
    _secao(ws, linha, 1, N, titulo)
    cab = linha + 1
    rotulos = ["Mês", rotulo_n, "Comercial\n(prazo concedido)", "PCP / Produção", "Atraso PCP\n(real − previsto)",
               "Faturamento", "Expedição", "Frete / Transporte", "Ciclo total"]
    if com_otd:
        rotulos.append("OTD %")
    rotulos.append("Valor dos\npedidos (R$)")
    _cabecalho(ws, cab, 1, rotulos, altura=44)
    campos = ["lt_comercial", "lt_pcp", "lt_desvio_pcp", "lt_faturamento", "lt_expedicao", "lt_frete", "lt_ciclo"]
    r0 = cab + 1
    for i, ym in enumerate(meses):
        rr = r0 + i
        z = i % 2 == 1
        sub = [r for r in linhas if chave_mes(r) == ym]
        _celula(ws, rr, 1, _rotulo_mes(ym), zebra=z, negrito=True, alinhar="center")
        _celula(ws, rr, 2, len(sub), FMT_INT, z)
        for j, campo in enumerate(campos):
            m = _media(r[campo] for r in sub)
            _celula(ws, rr, 3 + j, round(m, 1) if m is not None else None, FMT_DIAS, z,
                    negrito=(campo == "lt_ciclo"))
        col = 10
        if com_otd:
            aval = [r for r in sub if r.get("otd") in ("Sim", "Não")]
            _celula(ws, rr, col, (sum(1 for r in aval if r["otd"] == "Sim") / len(aval)) if aval else None, FMT_PCT, z)
            col += 1
        _celula(ws, rr, col, sum(r.get("valor_pedido") or 0 for r in sub), FMT_MOEDA_INT, z)
    ult = r0 + len(meses) - 1
    if meses:
        rt = ult + 1
        _celula(ws, rt, 1, "GERAL", alinhar="center")
        _celula(ws, rt, 2, f"=SUM(B{r0}:B{ult})", FMT_INT)
        for j, campo in enumerate(campos):
            m = _media(r[campo] for r in linhas if chave_mes(r) in set(meses))
            _celula(ws, rt, 3 + j, round(m, 1) if m is not None else None, FMT_DIAS)
        col = 10
        if com_otd:
            aval = [r for r in linhas if chave_mes(r) in set(meses) and r.get("otd") in ("Sim", "Não")]
            _celula(ws, rt, col, (sum(1 for r in aval if r["otd"] == "Sim") / len(aval)) if aval else None, FMT_PCT)
            col += 1
        L = get_column_letter(col)
        _celula(ws, rt, col, f"=SUM({L}{r0}:{L}{ult})", FMT_MOEDA_INT)
        _linha_total(ws, rt, 1, N)
        for col_dados in range(3, 10):
            L = get_column_letter(col_dados)
            if col_dados == 5:  # atraso PCP: verde (adiantou) → vermelho (atrasou)
                ws.conditional_formatting.add(f"{L}{r0}:{L}{ult}", ColorScaleRule(
                    start_type="min", start_color="63BE7B", mid_type="num", mid_value=0, mid_color="FFFFFF",
                    end_type="max", end_color="F8696B"))
            else:
                ws.conditional_formatting.add(f"{L}{r0}:{L}{ult}", ColorScaleRule(
                    start_type="min", start_color="FFFFFF", end_type="max", end_color="F4B183"))
        if com_otd:
            ws.conditional_formatting.add(f"J{r0}:J{ult}", ColorScaleRule(
                start_type="num", start_value=0.5, start_color="F8696B",
                mid_type="num", mid_value=0.85, mid_color="FFEB84",
                end_type="num", end_value=1, end_color="63BE7B"))
        return r0, ult, rt + 2
    return r0, r0 - 1, r0 + 1


def _aba_lead_mensal(wb, linhas, ctx):
    ws = wb.create_sheet("Lead time mensal")
    ws.sheet_properties.tabColor = VERDE
    N = 11
    _larguras(ws, [12, 10, 15, 14, 14, 14, 13, 14, 12, 12, 17])
    base = _banner(ws, "Lead time de toda a operação — mês a mês",
                   "Média em dias corridos de cada etapa. Bloco 1 agrupa pelo mês em que o pedido foi INCLUÍDO; "
                   "bloco 2 pelo mês em que foi ENTREGUE ao cliente.", N, ctx.get("filtros_texto"))
    meses_inc = _meses_do_intervalo(linhas, ["d_inclusao"])
    r0, ult, prox = _bloco_lead_mensal(ws, base + 1, "1 · Por mês de inclusão do pedido (coorte)",
                                       linhas, meses_inc, lambda r: _ym(r.get("d_inclusao")), "Pedidos incluídos",
                                       com_otd=True)
    if meses_inc:
        gl = prox + 1
        ch = BarChart()
        ch.type = "col"
        ch.grouping = "stacked"
        ch.overlap = 100
        ch.style = 10
        ch.y_axis.title = "dias (média)"
        ch.y_axis.delete = False
        ch.x_axis.delete = False
        ch.legend.position = "b"
        for col, nome, cor in ((4, "PCP / Produção", "2F5597"), (6, "Faturamento", "9DC3E6"),
                               (7, "Expedição", "F4B183"), (8, "Frete / Transporte", LARANJA)):
            ch.add_data(Reference(ws, min_col=col, min_row=r0 - 1, max_row=ult), titles_from_data=True)
            s = ch.series[-1]
            s.tx = SeriesLabel(v=nome)
            s.graphicalProperties.solidFill = cor
        ch.set_categories(Reference(ws, min_col=1, min_row=r0, max_row=ult))
        ch.gapWidth = 60
        ch.height = 8.5
        ch.width = 27
        ws.add_chart(ch, f"A{gl}")
        prox = gl + 19
    meses_ent = _meses_do_intervalo(linhas, ["d_entregue"])
    if meses_ent:
        _, _, prox2 = _bloco_lead_mensal(ws, prox, "2 · Por mês de entrega ao cliente (realizado no mês)",
                                         linhas, meses_ent, lambda r: _ym(r.get("d_entregue")), "Pedidos entregues",
                                         com_otd=True)
    ws.freeze_panes = "B5"
    _pagina(ws)


# ---------------------------------------------------------------- aba Frete e transportadoras
def _bloco_frete(ws, linha, titulo, chave_nome, rotulo_chave, linhas, limite=40):
    N = 10
    _secao(ws, linha, 1, N, titulo)
    cab = linha + 1
    _cabecalho(ws, cab, 1, [rotulo_chave, "Pedidos", "Expedição\n(NF → saída)", "Frete\nmédio", "Frete\nmediana",
                            "Frete\nmín.", "Frete\nmáx.", "Ciclo total\n(médio)", "OTD %", "Valor (R$)"], altura=34)
    grupos = {}
    for r in linhas:
        nome = chave_nome(r) or "Não informado"
        grupos.setdefault(nome, []).append(r)
    ordenados = sorted(grupos.items(), key=lambda kv: (-len(kv[1]), kv[0]))[:limite]
    r0 = cab + 1
    for i, (nome, sub) in enumerate(ordenados):
        rr = r0 + i
        z = i % 2 == 1
        fr = _estat(r["lt_frete"] for r in sub)
        aval = [r for r in sub if r.get("otd") in ("Sim", "Não")]
        _celula(ws, rr, 1, nome, zebra=z, negrito=True)
        _celula(ws, rr, 2, len(sub), FMT_INT, z)
        m = _media(r["lt_expedicao"] for r in sub)
        _celula(ws, rr, 3, round(m, 1) if m is not None else None, FMT_DIAS, z)
        _celula(ws, rr, 4, round(fr["media"], 1) if fr else None, FMT_DIAS, z, negrito=True)
        _celula(ws, rr, 5, fr["mediana"] if fr else None, FMT_DIAS, z)
        _celula(ws, rr, 6, fr["min"] if fr else None, FMT_DIAS_INT, z)
        _celula(ws, rr, 7, fr["max"] if fr else None, FMT_DIAS_INT, z)
        m = _media(r["lt_ciclo"] for r in sub)
        _celula(ws, rr, 8, round(m, 1) if m is not None else None, FMT_DIAS, z)
        _celula(ws, rr, 9, (sum(1 for r in aval if r["otd"] == "Sim") / len(aval)) if aval else None, FMT_PCT, z)
        _celula(ws, rr, 10, sum(r.get("valor_pedido") or 0 for r in sub), FMT_MOEDA_INT, z)
    if ordenados:
        ult = r0 + len(ordenados) - 1
        ws.conditional_formatting.add(f"B{r0}:B{ult}", DataBarRule(
            start_type="num", start_value=0, end_type="max", color="9DC3E6", showValue=True))
        ws.conditional_formatting.add(f"D{r0}:D{ult}", ColorScaleRule(
            start_type="min", start_color="FFFFFF", end_type="max", end_color="F4B183"))
        ws.conditional_formatting.add(f"I{r0}:I{ult}", ColorScaleRule(
            start_type="num", start_value=0.5, start_color="F8696B",
            mid_type="num", mid_value=0.85, mid_color="FFEB84",
            end_type="num", end_value=1, end_color="63BE7B"))
        return ult + 2
    ws.cell(row=r0, column=1, value="Sem dados de frete no recorte.").font = _fonte(italic=True, color=CINZA)
    return r0 + 2


def _aba_frete(wb, linhas, ctx):
    ws = wb.create_sheet("Frete e transportadoras")
    ws.sheet_properties.tabColor = "7F6000"
    _larguras(ws, [30, 10, 14, 11, 11, 10, 10, 13, 10, 17])
    base = _banner(ws, "Frete e transportadoras — lead time de expedição e transporte",
                   "Expedição = emissão da NF → saída do pedido · Frete = saída → chegada. "
                   "Base: pedidos do recorte com as duas datas de cada etapa.", 10, ctx.get("filtros_texto"))
    prox = _bloco_frete(ws, base + 1, "Por transportadora", lambda r: r.get("transportadora"), "Transportadora", linhas)
    prox = _bloco_frete(ws, prox, "Por região de destino", lambda r: r.get("regiao"), "Região", linhas)
    prox = _bloco_frete(ws, prox, "Por estado (UF)", lambda r: r.get("uf"), "UF", linhas)
    prox = _bloco_frete(ws, prox, "Por modalidade de frete", lambda r: r.get("frete"), "Modalidade", linhas)
    _pagina(ws)


# ---------------------------------------------------------------- aba Pedidos
_COLUNAS_PEDIDOS = [
    # (grupo, cor, rótulo, campo, formato, largura)
    ("IDENTIFICAÇÃO", AZUL, "Pedido", "pedido", None, 11),
    ("IDENTIFICAÇÃO", AZUL, "Cliente", "cliente", None, 34),
    ("IDENTIFICAÇÃO", AZUL, "Vendedor", "vendedor", None, 18),
    ("IDENTIFICAÇÃO", AZUL, "UF", "uf", None, 5),
    ("IDENTIFICAÇÃO", AZUL, "Status", "status", None, 21),
    ("1 · INCLUSÃO E PRAZO", AZUL_MEDIO, "Inclusão do pedido", "d_inclusao", FMT_DATA, 12),
    ("1 · INCLUSÃO E PRAZO", AZUL_MEDIO, "Data solicitada pelo cliente", "d_solicitada", FMT_DATA, 12),
    ("2 · PCP / PRODUÇÃO", "5B7DB1", "Semana PCP (projeção)", "semana_pcp", None, 20),
    ("2 · PCP / PRODUÇÃO", "5B7DB1", "Previsão liberação PCP", "d_prev_pcp", FMT_DATA, 12),
    ("2 · PCP / PRODUÇÃO", "5B7DB1", "Liberação PCP real", "d_lib_pcp", FMT_DATA, 12),
    ("3 · FATURAMENTO", LARANJA, "Nº NF", "nf_numero", None, 10),
    ("3 · FATURAMENTO", LARANJA, "Emissão NF", "d_nf", FMT_DATA, 12),
    ("3 · FATURAMENTO", LARANJA, "Valor NF (R$)", "valor_nf", FMT_MOEDA, 15),
    ("4 · EXPEDIÇÃO E FRETE", "7F6000", "Transportadora", "transportadora", None, 20),
    ("4 · EXPEDIÇÃO E FRETE", "7F6000", "Modalidade frete", "frete", None, 10),
    ("4 · EXPEDIÇÃO E FRETE", "7F6000", "Expedido em", "d_expedido", FMT_DATA, 12),
    ("4 · EXPEDIÇÃO E FRETE", "7F6000", "Entrega prevista", "d_prev_entrega", FMT_DATA, 12),
    ("5 · ENTREGA", VERDE, "Entregue ao cliente", "d_entregue", FMT_DATA, 12),
    ("LEAD TIME (dias)", "374151", "Comercial", "lt_comercial", FMT_INT, 11),
    ("LEAD TIME (dias)", "374151", "PCP / Produção", "lt_pcp", FMT_INT, 11),
    ("LEAD TIME (dias)", "374151", "Atraso PCP", "lt_desvio_pcp", '0;[Red]-0;0', 9),
    ("LEAD TIME (dias)", "374151", "Faturamento", "lt_faturamento", FMT_INT, 11),
    ("LEAD TIME (dias)", "374151", "Expedição", "lt_expedicao", FMT_INT, 10),
    ("LEAD TIME (dias)", "374151", "Frete", "lt_frete", FMT_INT, 8),
    ("LEAD TIME (dias)", "374151", "Ciclo total", "lt_ciclo", FMT_INT, 10),
    ("RESULTADO", VERDE, "OTD", "otd", None, 10),
    ("RESULTADO", VERDE, "Dias atraso (+) / antec. (−)", "otd_dias", '+0;-0;0', 12),
    ("FINANCEIRO", CINZA, "Valor do pedido (R$)", "valor_pedido", FMT_MOEDA, 16),
]
_COLUNAS_RESTRITAS = [
    ("FINANCEIRO", CINZA, "Custo produção real (R$)", "custo", FMT_MOEDA, 16),
    ("QUALIDADE", CINZA, "Itens c/ desvio", "qualidade", FMT_INT, 10),
]


def _aba_pedidos(wb, linhas, ctx):
    ws = wb.create_sheet("Pedidos")
    ws.sheet_properties.tabColor = CINZA
    colunas = list(_COLUNAS_PEDIDOS)
    if ctx.get("ve_custos"):
        colunas += _COLUNAS_RESTRITAS
    N = len(colunas)
    base = _banner(ws, "Pedidos — uma linha por pedido, com todas as datas e lead times",
                   "Use o filtro de cada coluna. Verde = no prazo · vermelho = atrasado · "
                   "cinza = ainda sem entrega para avaliar.", N, ctx.get("filtros_texto"))
    g, h = base, base + 1
    ini = 1
    while ini <= N:
        fim = ini
        while fim + 1 <= N and colunas[fim][0] == colunas[ini - 1][0]:
            fim += 1
        _grupo(ws, g, ini, fim, colunas[ini - 1][0], colunas[ini - 1][1])
        ini = fim + 1
    _cabecalho(ws, h, 1, [c[2] for c in colunas], cor="374151", altura=42)
    for i, c in enumerate(colunas, start=1):
        ws.column_dimensions[get_column_letter(i)].width = c[5]
    r0 = h + 1
    for i, r in enumerate(linhas):
        rr = r0 + i
        z = i % 2 == 1
        for j, (_, _, _, campo, fmt, _) in enumerate(colunas, start=1):
            valor = r.get(campo)
            if valor == "":
                valor = None
            c = ws.cell(row=rr, column=j, value=valor)
            c.font = _fonte(size=9)
            c.border = _BORDA
            if z:
                c.fill = _fill(CINZA_CLARO)
            if fmt:
                c.number_format = fmt
            if isinstance(valor, (date, datetime)) or (isinstance(valor, (int, float)) and fmt):
                c.alignment = Alignment(horizontal="right" if isinstance(valor, (int, float)) else "center", vertical="center")
            elif campo in ("otd", "uf", "frete", "pedido", "nf_numero"):
                c.alignment = Alignment(horizontal="center", vertical="center")
            else:
                c.alignment = Alignment(vertical="center")
    if linhas:
        ult = r0 + len(linhas) - 1
        idx = {c[3]: get_column_letter(k) for k, c in enumerate(colunas, start=1)}
        L = idx["otd"]
        rng = f"{L}{r0}:{L}{ult}"
        ws.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=['"Sim"'], fill=_fill(VERDE_CLARO), font=Font(name=FONTE, size=9, bold=True, color=VERDE)))
        ws.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=['"Não"'], fill=_fill(VERMELHO_CLARO), font=Font(name=FONTE, size=9, bold=True, color=VERMELHO)))
        ws.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=['"Pendente"'], font=Font(name=FONTE, size=9, color=CINZA)))
        L = idx["otd_dias"]
        ws.conditional_formatting.add(f"{L}{r0}:{L}{ult}", CellIsRule(operator="greaterThan", formula=["0"], font=Font(name=FONTE, size=9, bold=True, color=VERMELHO)))
        ws.conditional_formatting.add(f"{L}{r0}:{L}{ult}", CellIsRule(operator="lessThanOrEqual", formula=["0"], font=Font(name=FONTE, size=9, color=VERDE)))
        L = idx["lt_desvio_pcp"]
        ws.conditional_formatting.add(f"{L}{r0}:{L}{ult}", CellIsRule(operator="greaterThan", formula=["0"], fill=_fill(VERMELHO_CLARO)))
        ws.conditional_formatting.add(f"{L}{r0}:{L}{ult}", CellIsRule(operator="lessThan", formula=["0"], fill=_fill(VERDE_CLARO)))
        L = idx["lt_ciclo"]
        ws.conditional_formatting.add(f"{L}{r0}:{L}{ult}", ColorScaleRule(
            start_type="min", start_color="FFFFFF", end_type="max", end_color="F4B183"))
        L = idx["valor_pedido"]
        ws.conditional_formatting.add(f"{L}{r0}:{L}{ult}", DataBarRule(
            start_type="num", start_value=0, end_type="max", color="9DC3E6", showValue=True))
        # linha de totais
        rt = ult + 1
        for j, (_, _, rot, campo, fmt, _) in enumerate(colunas, start=1):
            if j == 1:
                ws.cell(row=rt, column=1, value="TOTAL")
            elif campo in ("valor_nf", "valor_pedido", "custo"):
                Lc = get_column_letter(j)
                c = ws.cell(row=rt, column=j, value=f"=SUBTOTAL(109,{Lc}{r0}:{Lc}{ult})")
                c.number_format = fmt
            elif campo == "cliente":
                ws.cell(row=rt, column=j, value=f"=SUBTOTAL(103,B{r0}:B{ult})&\" pedidos\"")
        _linha_total(ws, rt, 1, N)
        ws.auto_filter.ref = f"A{h}:{get_column_letter(N)}{ult}"
    ws.freeze_panes = ws.cell(row=h + 1, column=3)
    _pagina(ws)
    ws.print_title_rows = f"{h}:{h}"


# ---------------------------------------------------------------- aba Leia-me
def _aba_leiame(wb, ctx):
    ws = wb.create_sheet("Leia-me")
    ws.sheet_properties.tabColor = "9CA3AF"
    _larguras(ws, [30, 70, 40])
    base = _banner(ws, "Leia-me — como ler este relatório", "Definições usadas em todas as abas.", 3)
    lin = base + 1
    _secao(ws, lin, 1, 3, "Abas")
    abas = [
        ("Resumo", "Painel com os números principais, funil por status e tempo médio de cada etapa.", ""),
        ("Mês a mês", "Contagem e valor por mês de: inclusão do pedido, projeção PCP, NF emitida, expedição e entrega.", ""),
        ("Lead time mensal", "Tempo médio de cada etapa por mês de inclusão e por mês de entrega.", ""),
        ("Frete e transportadoras", "Expedição e frete por transportadora, região, UF e modalidade.", ""),
        ("Pedidos", "Uma linha por pedido, com todas as datas, lead times e OTD. Tem filtro em cada coluna.", ""),
    ]
    lin += 1
    for i, (a, d, _) in enumerate(abas):
        _celula(ws, lin + i, 1, a, zebra=i % 2 == 1, negrito=True).hyperlink = f"#'{a}'!A1"
        c = _celula(ws, lin + i, 2, d, zebra=i % 2 == 1)
        c.alignment = Alignment(wrap_text=True, vertical="center")
        ws.merge_cells(start_row=lin + i, start_column=2, end_row=lin + i, end_column=3)
    lin += len(abas) + 1
    _secao(ws, lin, 1, 3, "Etapas do lead time (dias corridos)")
    lin += 1
    _cabecalho(ws, lin, 1, ["Etapa", "O que mede", "Datas usadas"], altura=22)
    defs = [
        ("Comercial (prazo concedido)", "Prazo que o cliente pediu a partir da inclusão do pedido.", "Inclusão → Data solicitada"),
        ("PCP / Produção", "Tempo até o PCP liberar o pedido para expedição.", "Inclusão → Liberação PCP real"),
        ("Atraso PCP", "Diferença entre a liberação real e a prevista. Positivo = atrasou; negativo = adiantou.", "Previsão PCP → Liberação real"),
        ("Faturamento", "Tempo entre a liberação do PCP e a emissão da NF.", "Liberação PCP → Emissão NF"),
        ("Expedição", "Tempo entre a emissão da NF e a saída do pedido da fábrica.", "Emissão NF → Expedido em"),
        ("Frete / Transporte", "Tempo de transporte. Usa a chegada confirmada pela transportadora; se não houver, a entrega ao cliente.", "Expedido em → Chegada"),
        ("Ciclo total", "Lead time total da operação, do pedido à entrega ao cliente.", "Inclusão → Entregue ao cliente"),
    ]
    for i, (e, d, dt) in enumerate(defs, start=1):
        z = i % 2 == 0
        _celula(ws, lin + i, 1, e, zebra=z, negrito=True)
        c = _celula(ws, lin + i, 2, d, zebra=z)
        c.alignment = Alignment(wrap_text=True, vertical="center")
        _celula(ws, lin + i, 3, dt, zebra=z)
        ws.row_dimensions[lin + i].height = 30
    lin += len(defs) + 2
    _secao(ws, lin, 1, 3, "Outras definições")
    outras = [
        ("Projeção PCP", "Mês do 'término semanal' que o PCP planejou para o pedido (ex.: SEMANA 03 / DEZ / 2026 → Dez/2026)."),
        ("OTD", "Entrega no prazo. 'Sim' se entregue até a data comprometida com o cliente; 'Não' se depois; 'Pendente' se ainda sem entrega ou sem prazo."),
        ("Valor NF", "Valor da nota fiscal emitida para o pedido. Valor do pedido ≠ faturamento."),
        ("Mês a mês", "Um pedido aparece em cada mês em que tem um evento: pode estar incluído em Out, projetado em Dez e faturado em Jan."),
        ("Recorte", "Todos os números respeitam os filtros escolhidos na tela (ver faixa 'Recorte' no topo de cada aba)."),
    ]
    lin += 1
    for i, (a, d) in enumerate(outras):
        z = i % 2 == 1
        _celula(ws, lin + i, 1, a, zebra=z, negrito=True)
        c = _celula(ws, lin + i, 2, d, zebra=z)
        c.alignment = Alignment(wrap_text=True, vertical="center")
        ws.merge_cells(start_row=lin + i, start_column=2, end_row=lin + i, end_column=3)
        ws.row_dimensions[lin + i].height = 30
    _pagina(ws, paisagem=False)


# ---------------------------------------------------------------- entrada principal
def gerar_excel(linhas, ctx):
    """Devolve os bytes do .xlsx. `ctx`: gerado_em (str), usuario, filtros_texto, ordem_status
    ({rótulo: posição}), ve_custos (bool)."""
    linhas = enriquecer_linhas(list(linhas))
    wb = Workbook()
    _aba_resumo(wb, linhas, ctx)
    _aba_mes_a_mes(wb, linhas, ctx)
    _aba_lead_mensal(wb, linhas, ctx)
    _aba_frete(wb, linhas, ctx)
    _aba_pedidos(wb, linhas, ctx)
    _aba_leiame(wb, ctx)
    wb.properties.title = "Operação 360 — Relatório gerencial"
    wb.properties.creator = "4Pipe · Gestão Operação"
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()
