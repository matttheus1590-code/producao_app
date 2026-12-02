"""Faturamento e Projeção (Bruno, 02/12/2026): projetado (Listagem Geral) × realizado (planilha do Fiscal)."""
import io
import json

import pytest

import faturamento_realizado as F
from conftest import entrar, token_do_html
from models import FaturamentoRealizadoMes, ItemPedido, Pedido, db

CSV_FISCAL = (
    "Nº NF;Data Emissão;Cliente;Pedido;Valor Total NF;Situação\n"
    "8100;03/12/2026;DELP;9101;3.000,00;Autorizada\n"
    "8101;05/12/2026;PRIO;9199;1.000,50;Autorizada\n"
    "8102;06/12/2026;CANCELADA SA;9102;50.000,00;Cancelada\n"
    "TOTAL;;;;54.000,50;\n"
).encode("utf-8")


@pytest.fixture()
def plano(app):
    """Dois pedidos planejados em DEZ/2026 na Listagem Geral: 9101 (R$ 4.000) e 9102 (R$ 6.000)."""
    with app.app_context():
        ItemPedido.query.filter(ItemPedido.planejamento_semanal.like("%DEZ / 2026")).delete(synchronize_session=False)
        for pv, cli, q, c in (("9101", "DELP", 2, 2000.0), ("9102", "OUTRO", 3, 2000.0)):
            p = Pedido.query.filter_by(pedido_venda=pv).first() or Pedido(pedido_venda=pv, cliente=cli)
            if p.id is None:
                db.session.add(p)
            p.itens.append(ItemPedido(descricao_produto="X", quantidade=q, custo_unitario=c, planejamento_semanal="SEMANA 01 / DEZ / 2026"))
        for r in FaturamentoRealizadoMes.query.filter_by(ano=2026, mes=12).all():
            db.session.delete(r)  # em cascata, leva as linhas junto (delete em massa deixaria linhas órfãs)
        db.session.commit()


def _post(c, url, **dados):
    t = token_do_html(c.get("/").get_data(as_text=True))
    return c.post(url, data=dict(dados, csrf_token=t), content_type="multipart/form-data")


def test_leitor_formatos_brasileiros():
    r = F.ler(CSV_FISCAL, "dez.csv")
    assert [x["nf"] for x in r["linhas"]] == ["8100", "8101"]   # cancelada e TOTAL ignoradas
    assert r["total"] == 4000.50 and r["colunas"]["valor"] == "Valor Total NF" and r["colunas"]["pedido"] == "Pedido"
    assert F.num_br("R$ 1.234,56") == 1234.56 and F.num_br("(10,00)") == -10 and F.num_br("abc") is None


def test_leitor_sem_coluna_de_valor_pede_escolha():
    with pytest.raises(F.SemColunaValor):
        F.ler("a;b\n1;2\n".encode(), "x.csv")
    r = F.ler("nota;qtd;vl liq\n1;2;10,50\n2;1;3,00\n".encode(), "x.csv", mapa={"valor": 2})
    assert r["total"] == 13.5


def test_leitor_recusa_arquivo_estranho():
    with pytest.raises(F.ErroPlanilha):
        F.ler(b"%PDF", "nota.pdf")


def test_tela_abre_e_mostra_projetado_do_mes(app, plano):
    c = app.test_client()
    entrar(c, "t_admin")
    r = c.get("/faturamento?ano=2026&mes=12")
    assert r.status_code == 200 and "Faturamento projetado" in r.get_data(as_text=True)
    d = c.get("/faturamento/mes.json?ano=2026&mes=12").get_json()
    assert d["projetado"] == 10000.0 and d["n_pedidos"] == 2 and d["realizado"] is None and d["pct"] is None


def test_envio_da_planilha_compara_com_o_projetado(app, plano):
    c = app.test_client()
    entrar(c, "t_pcp")
    r = _post(c, "/faturamento/realizado", ano="2026", mes="12", planilha=(io.BytesIO(CSV_FISCAL), "dez.csv"))
    assert r.status_code == 302
    d = c.get("/faturamento/mes.json?ano=2026&mes=12").get_json()
    assert d["realizado"] == 4000.5 and d["pct"] == 40.0 and d["diferenca"] == -5999.5
    # cruzamento por pedido: 9101 faturado, 9102 não; 9199 faturado fora do plano
    por_pv = {p["pedido_venda"]: p["faturado"] for p in d["projetados"]}
    assert por_pv == {"9101": True, "9102": False}
    assert d["nao_faturados_n"] == 1 and d["fora_do_plano_n"] == 1 and d["fora_do_plano_valor"] == 1000.5
    # enviar de novo SUBSTITUI (não soma)
    _post(c, "/faturamento/realizado", ano="2026", mes="12", planilha=(io.BytesIO(CSV_FISCAL), "dez.csv"))
    assert c.get("/faturamento/mes.json?ano=2026&mes=12").get_json()["realizado"] == 4000.5
    with app.app_context():
        assert FaturamentoRealizadoMes.query.filter_by(ano=2026, mes=12).count() == 1
    # resumo do ano: o mês de dezembro aparece com o realizado
    html = c.get("/faturamento?ano=2026&mes=12").get_data(as_text=True)
    assert "dez.csv" in html or "4000.5" in html


def test_planilha_sem_valor_fica_pendente_e_colunas_corrigem(app, plano):
    c = app.test_client()
    entrar(c, "t_admin")
    _post(c, "/faturamento/realizado", ano="2026", mes="12", planilha=(io.BytesIO("nota;qtd;vl liq\n1;2;10,50\n".encode()), "x.csv"))
    d = c.get("/faturamento/mes.json?ano=2026&mes=12").get_json()
    assert d["realizado"] is None and d["planilha"]["colunas_pendentes"] is True
    _post(c, "/faturamento/realizado/colunas", ano="2026", mes="12", col_valor="2", col_nf="0")
    d = c.get("/faturamento/mes.json?ano=2026&mes=12").get_json()
    assert d["realizado"] == 10.5 and d["planilha"]["colunas_pendentes"] is False


def test_remover_planilha(app, plano):
    c = app.test_client()
    entrar(c, "t_admin")
    _post(c, "/faturamento/realizado", ano="2026", mes="12", planilha=(io.BytesIO(CSV_FISCAL), "dez.csv"))
    _post(c, "/faturamento/realizado/remover", ano="2026", mes="12")
    assert c.get("/faturamento/mes.json?ano=2026&mes=12").get_json()["realizado"] is None


@pytest.mark.parametrize("usuario,pode", [("t_admin", True), ("t_pcp", True), ("t_lider", False), ("t_gestao", False), ("t_comercial", False)])
def test_quem_pode_enviar_a_planilha(app, plano, usuario, pode):
    c = app.test_client()
    entrar(c, usuario)
    t = token_do_html(c.get("/").get_data(as_text=True))
    r = c.post("/faturamento/realizado", data={"ano": "2026", "mes": "12", "csrf_token": t, "planilha": (io.BytesIO(CSV_FISCAL), "dez.csv")},
               content_type="multipart/form-data")
    assert (r.status_code == 302) is pode
    if not pode:
        assert r.status_code in (400, 403)
    if not pode:
        with app.app_context():
            assert FaturamentoRealizadoMes.query.filter_by(ano=2026, mes=12).count() == 0


def test_exportar_excel(app, plano):
    c = app.test_client()
    entrar(c, "t_admin")
    r = c.get("/faturamento/exportar.xlsx?ano=2026")
    assert r.status_code == 200 and r.data[:2] == b"PK" and "xlsx" in r.headers["Content-Disposition"]


@pytest.fixture()
def cenario(app):
    """Três pedidos planejados em DEZ/2026: CIF/SP (1.000), FOB/BA (2.000) e exportação para o Chile (4.000)."""
    with app.app_context():
        ItemPedido.query.filter(ItemPedido.planejamento_semanal.like("%DEZ / 2026")).delete(synchronize_session=False)
        for pv, frete, uf, pais, valor in (("9301", "CIF", "SP", "Brasil", 1000.0), ("9302", "FOB", "BA", "Brasil", 2000.0),
                                           ("9303", "EXPORTAÇÃO", "", "Chile", 4000.0)):
            p = Pedido.query.filter_by(pedido_venda=pv).first() or Pedido(pedido_venda=pv, cliente="C" + pv)
            p.frete, p.estado, p.pais = frete, uf, pais
            if p.id is None:
                db.session.add(p)
            p.itens.append(ItemPedido(descricao_produto="X", quantidade=1, custo_unitario=valor, planejamento_semanal="SEMANA 02 / DEZ / 2026"))
        db.session.commit()


def _cenario(c, por, periodo="mes"):
    d = c.get(f"/faturamento/cenarios.json?ano=2026&mes=12&por={por}&periodo={periodo}").get_json()
    return d, {x["nome"]: x["total"] for x in d["categorias"]}


def test_cenarios_somam_o_projetado_em_cada_recorte(app, cenario):
    c = app.test_client()
    entrar(c, "t_admin")
    d, v = _cenario(c, "frete")
    assert d["total"] == 7000.0 and v == {"EXPORTAÇÃO": 4000.0, "FOB": 2000.0, "CIF": 1000.0}
    assert d["categorias"][0]["pct"] == pytest.approx(57.1, abs=0.1) and d["n_pedidos"] == 3
    _, v = _cenario(c, "regiao")
    assert v == {"Exportação": 4000.0, "Nordeste": 2000.0, "Sudeste": 1000.0}
    _, v = _cenario(c, "estado")
    assert v == {"Exportação": 4000.0, "BA": 2000.0, "SP": 1000.0}
    _, v = _cenario(c, "escopo")
    assert v == {"Exportação": 4000.0, "Nacional": 3000.0}
    d, _ = _cenario(c, "escopo", "ano")
    assert d["total"] == 7000.0 and len(d["meses"]) == 12
    d, _ = _cenario(c, "escopo", "6m")
    assert len(d["meses"]) == 6
    assert c.get("/faturamento/cenarios.json?ano=2026&mes=12&por=xyz").get_json()["por"] == "frete"  # valor inválido cai no padrão


def test_backlog_dos_proximos_6_meses(app, cenario):
    from datetime import date
    import app as A
    with app.app_context():
        b = A._backlog_proximos_meses(hoje=date(2026, 12, 2))
    assert [m["label"] for m in b["meses"]] == ["Dez/26", "Jan/27", "Fev/27", "Mar/27", "Abr/27", "Mai/27"]
    assert b["meses"][0]["projetado"] == 7000.0 and b["meses"][0]["a_liberar"] == 7000.0 and b["meses"][0]["liberado"] == 0.0
    assert b["total"]["projetado"] == 7000.0 and b["meses"][1]["projetado"] == 0.0
    c = app.test_client()
    entrar(c, "t_admin")
    html = c.get("/faturamento?ano=2026&mes=12").get_data(as_text=True)
    assert "Projeção dos próximos 6 meses (backlog)" in html and "Faturamento projetado por cenário" in html


def test_conferencia_da_planilha_com_a_operacao(app, plano):
    from datetime import date
    from models import PedidoOperacao
    with app.app_context():
        PedidoOperacao.query.filter(PedidoOperacao.pedido_venda.in_(["9101", "9199", "9500"])).delete(synchronize_session=False)
        db.session.add_all([
            PedidoOperacao(pedido_venda="9101", cliente="DELP", go_numero_nf="008100", go_valor_nf_emitida=3000.0, go_data_emissao_nf=date(2026, 12, 3)),
            PedidoOperacao(pedido_venda="9199", cliente="PRIO", go_numero_nf="5555", go_valor_nf_emitida=1000.5, go_data_emissao_nf=date(2026, 12, 5)),
            PedidoOperacao(pedido_venda="9500", cliente="SO OP", go_numero_nf="7777", go_valor_nf_emitida=800.0, go_data_emissao_nf=date(2026, 12, 10)),
        ])
        db.session.commit()
    c = app.test_client()
    entrar(c, "t_pcp")
    r = _post(c, "/faturamento/realizado", ano="2026", mes="12", planilha=(io.BytesIO(CSV_FISCAL), "dez.csv"))
    assert r.status_code == 302
    d = c.get("/faturamento/mes.json?ano=2026&mes=12").get_json()
    st = {x["nf"]: x["op"]["status"] for x in d["realizados"]}
    assert st == {"8100": "confere", "8101": "nf_difere"}      # zeros à esquerda não atrapalham; 9199 tem outra NF na operação
    assert "5555" in [x for x in d["realizados"] if x["nf"] == "8101"][0]["op"]["detalhe"]
    cf = d["conferencia"]
    # 7777 e 5555 estão emitidas na operação em dez/2026 e não aparecem na planilha
    assert cf["so_operacao"]["n"] == 2 and [x["nf"] for x in cf["so_operacao"]["itens"]] == ["5555", "7777"] and cf["so_operacao"]["valor"] == 1800.5
    # o realizado é sempre o da planilha, mesmo divergindo da operação
    assert d["realizado"] == 4000.5
    with app.app_context():
        PedidoOperacao.query.filter_by(pedido_venda="9101").update({"go_valor_nf_emitida": 2500.0})
        db.session.commit()
    d = c.get("/faturamento/mes.json?ano=2026&mes=12").get_json()
    op = [x for x in d["realizados"] if x["nf"] == "8100"][0]["op"]
    assert op["status"] == "valor_difere" and op["valor_op"] == 2500.0 and op["dif"] == 500.0
    assert d["realizado"] == 4000.5


def test_valor_digitado_a_mao_vale_como_realizado(app, plano):
    from models import FaturamentoRealizadoManual
    with app.app_context():
        for r in FaturamentoRealizadoManual.query.filter_by(ano=2026, mes=12).all():
            db.session.delete(r)
        db.session.commit()
    c = app.test_client()
    entrar(c, "t_pcp")
    # valor em formato brasileiro, sem planilha nenhuma
    r = _post(c, "/faturamento/realizado/valor", ano="2026", mes="12", valor="R$ 8.500,00")
    assert r.status_code == 302
    d = c.get("/faturamento/mes.json?ano=2026&mes=12").get_json()
    assert d["realizado"] == 8500.0 and d["origem"] == "manual" and d["planilha"] is None
    assert d["pct"] == 85.0 and d["diferenca"] == -1500.0 and d["manual"]["por"]
    # aparece na tabela do ano e no Excel
    import app as A
    with app.app_context():
        assert A._faturamento_projetado_x_realizado(2026)["meses"][11]["realizado"] == 8500.0
    # corrigir o valor substitui (não duplica)
    _post(c, "/faturamento/realizado/valor", ano="2026", mes="12", valor="9000")
    assert c.get("/faturamento/mes.json?ano=2026&mes=12").get_json()["realizado"] == 9000.0
    # com planilha anexada, o valor digitado continua valendo; a diferença para a planilha é informada
    _post(c, "/faturamento/realizado", ano="2026", mes="12", planilha=(io.BytesIO(CSV_FISCAL), "dez.csv"))
    d = c.get("/faturamento/mes.json?ano=2026&mes=12").get_json()
    assert d["realizado"] == 9000.0 and d["origem"] == "manual" and d["planilha_total"] == 4000.5 and d["manual"]["dif_planilha"] == 4999.5
    # remover o valor digitado devolve o total da planilha
    _post(c, "/faturamento/realizado/valor/remover", ano="2026", mes="12")
    d = c.get("/faturamento/mes.json?ano=2026&mes=12").get_json()
    assert d["realizado"] == 4000.5 and d["origem"] == "planilha" and d["manual"] is None


def test_valor_manual_via_fetch_e_validacoes(app, plano):
    c = app.test_client()
    entrar(c, "t_pcp")
    t = token_do_html(c.get("/").get_data(as_text=True))
    h = {"X-Requested-With": "fetch", "X-CSRF-Token": t}
    r = c.post("/faturamento/realizado/valor", data={"ano": "2026", "mes": "11", "valor": "abc"}, headers=h)
    assert r.status_code == 400 and r.get_json()["ok"] is False
    r = c.post("/faturamento/realizado/valor", data={"ano": "2026", "mes": "11", "valor": "1.234.567,89"}, headers=h)
    assert r.status_code == 200 and r.get_json()["ok"] is True
    assert c.get("/faturamento/mes.json?ano=2026&mes=11").get_json()["realizado"] == 1234567.89
    # quem não é ADMIN/PCP não grava
    c2 = app.test_client()
    entrar(c2, "t_gestao")
    t2 = token_do_html(c2.get("/").get_data(as_text=True))
    r = c2.post("/faturamento/realizado/valor", data={"ano": "2026", "mes": "10", "valor": "1"}, headers={"X-CSRF-Token": t2})
    assert r.status_code in (400, 403)
    from models import FaturamentoRealizadoManual
    with app.app_context():
        assert FaturamentoRealizadoManual.query.filter_by(ano=2026, mes=10).count() == 0
        for r in FaturamentoRealizadoManual.query.filter_by(ano=2026, mes=11).all():
            db.session.delete(r)
        db.session.commit()


def test_comentario_por_mes(app, plano):
    from models import FaturamentoComentarioMes
    import app as A
    with app.app_context():
        FaturamentoComentarioMes.query.filter_by(ano=2026, mes=9).delete()
        db.session.commit()
    c = app.test_client()
    entrar(c, "t_pcp")
    texto = "Setembro foi projetado em R$ 680 mil, mas projetos especiais geraram R$ 1,4 mi a mais."
    t = token_do_html(c.get("/").get_data(as_text=True))
    r = c.post("/faturamento/comentario", data={"ano": "2026", "mes": "9", "texto": texto}, headers={"X-Requested-With": "fetch", "X-CSRF-Token": t})
    assert r.status_code == 200 and r.get_json()["ok"]
    with app.app_context():
        m = A._faturamento_projetado_x_realizado(2026)["meses"][8]
        assert m["comentario"] == texto and m["comentario_por"]
    # todo mundo que abre a tela vê o comentário (leitura); só ADMIN/PCP edita
    c2 = app.test_client()
    entrar(c2, "t_gestao")
    assert "projetos especiais" in c2.get("/faturamento?ano=2026&mes=9").get_data(as_text=True)
    t2 = token_do_html(c2.get("/").get_data(as_text=True))
    assert c2.post("/faturamento/comentario", data={"ano": "2026", "mes": "9", "texto": "x"}, headers={"X-CSRF-Token": t2}).status_code in (400, 403)
    # texto vazio apaga
    c.post("/faturamento/comentario", data={"ano": "2026", "mes": "9", "texto": "   "}, headers={"X-Requested-With": "fetch", "X-CSRF-Token": t})
    with app.app_context():
        assert A._faturamento_projetado_x_realizado(2026)["meses"][8]["comentario"] == ""
