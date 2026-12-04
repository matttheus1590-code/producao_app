"""Listagem Geral (Bruno, 04/12/2026): filtros de múltipla escolha (estação / status / região) e impressão conforme os filtros."""
from datetime import date, timedelta

from conftest import entrar


def _semear(app):
    from models import ItemPedido, Pedido, db
    with app.app_context():
        specs = [("MLT1", "CLI MANDRIL", "MANDRIL", "SP"), ("MLT2", "CLI PU", "PU", "RS"), ("MLT3", "CLI CORTE", "CORTE", "BA")]
        for pv, cli, est, uf in specs:
            if Pedido.query.filter_by(pedido_venda=pv).first():
                continue
            p = Pedido(pedido_venda=pv, cliente=cli, estado=uf, data_cliente=date.today() + timedelta(days=20))
            db.session.add(p)
            p.itens.append(ItemPedido(descricao_produto=f"PROD {est}", quantidade=2, estacao=est, status_producao="PENDENTE"))
        db.session.commit()


def _pvs(resposta):
    h = resposta.get_data(as_text=True)
    return {pv for pv in ("MLT1", "MLT2", "MLT3") if pv in h}


def test_estacao_com_varias_opcoes(app):
    _semear(app)
    c = app.test_client(); entrar(c, "t_admin")
    assert _pvs(c.get("/?estacao=MANDRIL")) == {"MLT1"}
    assert _pvs(c.get("/?estacao=MANDRIL,PU")) == {"MLT1", "MLT2"}
    assert _pvs(c.get("/?estacao=CORTE,PU,MANDRIL")) == {"MLT1", "MLT2", "MLT3"}


def test_regiao_com_varias_opcoes(app):
    _semear(app)
    c = app.test_client(); entrar(c, "t_admin")
    assert _pvs(c.get("/?regiao=Sul")) == {"MLT2"}
    assert _pvs(c.get("/?regiao=Sudeste,Sul")) == {"MLT1", "MLT2"}
    assert _pvs(c.get("/?regiao=Nordeste,Sul")) == {"MLT2", "MLT3"}


def test_status_com_varias_opcoes_e_chip_amigavel(app):
    _semear(app)
    c = app.test_client(); entrar(c, "t_admin")
    h = c.get("/?status=PENDENTE,FINALIZADO&estacao=MANDRIL,PU").get_data(as_text=True)
    assert "MANDRIL + PU" in h and "PENDENTE + FINALIZADO" in h
    assert "MLT1" in h and "MLT2" in h and "MLT3" not in h


def test_tela_tem_seletor_multiplo_e_botao_imprimir(app):
    c = app.test_client(); entrar(c, "t_admin")
    h = c.get("/?estacao=MANDRIL,PU").get_data(as_text=True)
    assert "data-ms" in h and 'name="estacao" value="MANDRIL,PU"' in h
    assert "/listagem/imprimir?" in h and ("estacao=MANDRIL%2CPU" in h or "estacao=MANDRIL,PU" in h)


def test_impressao_respeita_filtros_agrupa_por_pedido_e_nao_mostra_valor(app):
    _semear(app)
    c = app.test_client(); entrar(c, "t_admin")
    r = c.get("/listagem/imprimir?estacao=MANDRIL,PU&auto=1")
    assert r.status_code == 200
    h = r.get_data(as_text=True)
    assert "MLT1" in h and "MLT2" in h and "MLT3" not in h
    assert "A4 landscape" in h and "window.print()" in h and "logo_4pipe.png" in h
    # áreas do relatório no topo (nomes de exibição) e agrupamento por pedido (um cartão por PV)
    assert "Áreas deste relatório" in h and "Pig Mandril" in h and ">PU <" in h
    assert 'class="pv">PV MLT1' in h and 'class="pv">PV MLT2' in h
    assert "Entrega ao cliente" in h and "Semana PCP" in h
    # chão de fábrica: nunca mostra valor de venda
    assert "R$" not in h and "Valor" not in h and "valor" not in h.lower().replace("valores", "")
    h2 = c.get("/listagem/imprimir?estacao=MANDRIL,PU&agrupar=estacao").get_data(as_text=True)
    assert 'class="pv">Pig Mandril' in h2 and "load\", function () { setTimeout" not in h2   # sem auto=1 não abre sozinho
    h3 = c.get("/listagem/imprimir?agrupar=semana").get_data(as_text=True)
    assert 'class="grp' in h3 or 'tbody class="grp' in h3
    h4 = c.get("/listagem/imprimir?agrupar=nenhum&estacao=PU").get_data(as_text=True)
    assert "MLT2" in h4 and 'class="gh"' not in h4


def test_periodo_da_semana_pcp():
    import app as appmod
    assert appmod._periodo_semana_pcp("SEMANA 01 / DEZ / 2026") == "29/11 – 05/12"
    assert appmod._periodo_semana_pcp("SEMANA 03 / DEZ / 2026") == "13/12 – 19/12"
    assert appmod._periodo_semana_pcp("texto qualquer") == ""


def test_impressao_exige_login(app):
    c = app.test_client()
    assert c.get("/listagem/imprimir").status_code in (302, 401, 403)
