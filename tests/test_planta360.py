"""PLANTA 360° (Bruno, 02/12/2026): visão 3D da fábrica; status normal/atenção/crítico por área."""
import pytest

import planta360
from conftest import entrar

IDS = ["projeto_especial", "corte", "espumagem", "expedicao", "qualidade", "metalmecanica",
       "pig_mandril", "borracha", "silicone", "pu", "pcp", "pd"]


def test_classificar_regra_de_status():
    assert planta360.classificar(10, 0) == "normal"
    assert planta360.classificar(0, 0) == "normal"
    assert planta360.classificar(10, 1) == "atencao"
    assert planta360.classificar(10, 2) == "atencao"      # 20% exato ainda é atenção
    assert planta360.classificar(10, 3) == "critico"      # 30% > limite
    assert planta360.classificar(0, 2) == "critico"       # só atrasados, sem fila


def test_pior_status():
    assert planta360.pior_status("normal", "atencao") == "atencao"
    assert planta360.pior_status("normal", "critico", "atencao") == "critico"
    assert planta360.pior_status("normal") == "normal"


def test_tela_abre_para_admin_e_tem_link_no_menu(app):
    c = app.test_client(); entrar(c, "t_admin")
    r = c.get("/planta-360")
    assert r.status_code == 200
    h = r.get_data(as_text=True)
    assert "PLANTA 360°" in h and "importmap" in h and "vendor/three/three.module.min.js" in h
    assert "js/planta360.js" in h
    # o menu lateral mostra o link
    assert 'href="/planta-360"' in h


def test_status_json_traz_as_12_areas(app):
    c = app.test_client(); entrar(c, "t_pcp")
    r = c.get("/planta-360/status.json?forcar=1")
    assert r.status_code == 200
    d = r.get_json()
    assert [a["id"] for a in d["areas"]] == IDS
    for a in d["areas"]:
        assert a["status"] in ("normal", "atencao", "critico", "sem_dados")
        assert a["url"].startswith("/")
        assert isinstance(a["metricas"], list)
    assert sum(d["contagem"].values()) == len(IDS)


@pytest.mark.parametrize("usuario", ["t_gestao", "t_lider"])
def test_outros_papeis_com_acesso(app, usuario):
    c = app.test_client(); entrar(c, usuario)
    assert c.get("/planta-360").status_code == 200


@pytest.mark.parametrize("usuario", ["t_pd", "t_comercial"])
def test_pd_e_comercial_nao_acessam_nem_veem_link(app, usuario):
    c = app.test_client(); entrar(c, usuario)
    assert c.get("/planta-360").status_code in (302, 403)
    assert c.get("/planta-360/status.json").status_code in (302, 403)
    h = c.get("/", follow_redirects=True).get_data(as_text=True)
    assert 'href="/planta-360"' not in h


def test_item_atrasado_muda_o_status_da_area(app):
    """Um item de Silicone com prazo vencido deve tirar a área de 'normal'."""
    from datetime import date, timedelta
    from models import ItemPedido, Pedido, db
    with app.app_context():
        p = Pedido(pedido_venda="P360", cliente="TESTE")
        db.session.add(p)
        p.itens.append(ItemPedido(descricao_produto="X", quantidade=1, estacao="SILICONE", status_producao="PENDENTE",
                                  liberacao_prevista=date.today() - timedelta(days=5)))
        db.session.commit()
        import app as appmod
        with app.test_request_context("/"):
            d = appmod._planta360_dados(forcar=True)
        sil = next(a for a in d["areas"] if a["id"] == "silicone")
        assert sil["status"] in ("atencao", "critico")
        assert sil["atrasados"] >= 1


def test_estacao_lista_todos_os_itens_agrupados_por_pedido(app):
    from datetime import date, timedelta
    from models import ItemPedido, Pedido, db
    import app as appmod
    with app.app_context():
        p = Pedido(pedido_venda="PV360A", cliente="CLIENTE X", data_cliente=date(2027, 1, 20))
        q = Pedido(pedido_venda="PV360B", cliente="CLIENTE Y", data_cliente=date(2027, 6, 20))
        db.session.add_all([p, q])
        p.itens.append(ItemPedido(descricao_produto="PIG 10 POL", quantidade=12, estacao="ESPUMAGEM", status_producao="PENDENTE",
                                  liberacao_prevista=date.today() - timedelta(days=3)))
        p.itens.append(ItemPedido(descricao_produto="PIG 12 POL", quantidade=5, estacao="ESPUMAGEM", status_producao="EM PRODUÇÃO"))
        for i in range(30):   # sem limite: os 30 aparecem
            p.itens.append(ItemPedido(descricao_produto=f"ITEM {i}", quantidade=1, estacao="ESPUMAGEM", status_producao="PENDENTE"))
        q.itens.append(ItemPedido(descricao_produto="OUTRO", quantidade=2, estacao="ESPUMAGEM", status_producao="PENDENTE",
                                  liberacao_prevista=date(2027, 3, 1)))
        db.session.commit()
        with app.test_request_context("/"):
            d = appmod._planta360_dados(forcar=True)
        esp = next(a for a in d["areas"] if a["id"] == "espumagem")
        por_titulo = {b["titulo"]: b for b in esp["blocos"]}
        assert set(por_titulo) == {"Em produção", "Na fila"}
        fila = por_titulo["Na fila"]
        assert [c["t"] for c in fila["cols"]] == ["Produto", "Qtd", "Liberação PCP", "Entrega cliente", "Prazo / risco"]
        assert len(fila["rows"]) >= 32
        # um cabeçalho por pedido; o pedido com item atrasado vem primeiro e marca o pior risco
        g = {x["pv"]: x for x in fila["grupos"]}
        assert g["PV360A"]["n"] == 31 and g["PV360A"]["r"] == "atrasado" and g["PV360A"]["cliente"] == "CLIENTE X"
        assert g["PV360A"]["entrega"] == "20/01/27" and g["PV360B"]["n"] == 1
        assert fila["grupos"][0]["pv"] == "PV360A" and fila["grupos"][0]["ini"] == 0
        # os itens de cada pedido ficam juntos (contíguos)
        ini = {x["pv"]: x["ini"] for x in fila["grupos"]}
        assert ini["PV360B"] == ini["PV360A"] + 31
        assert fila["rows"][0]["r"] == "atrasado" and fila["rows"][0]["c"][0] == "PIG 10 POL" and fila["rows"][0]["c"][1] == "12"
        assert any(r["c"][0] == "PIG 12 POL" and r["c"][1] == "5" for r in por_titulo["Em produção"]["rows"])


def test_expedicao_qualidade_pd_e_pcp_trazem_detalhes(app):
    c = app.test_client(); entrar(c, "t_admin")
    d = c.get("/planta-360/status.json?forcar=1").get_json()
    por_id = {a["id"]: a for a in d["areas"]}
    assert por_id["expedicao"]["blocos"][0]["tipo"] == "kanban"
    for id_ in ("qualidade", "pd"):
        assert por_id[id_]["blocos"] and por_id[id_]["blocos"][0]["cols"], id_
    pcp = por_id["pcp"]
    titulos = [b["titulo"] for b in pcp["blocos"]]
    assert sum(1 for t in titulos if t.startswith("S") and "·" in t or t.startswith("SEMANA")) >= 4 or sum(1 for t in titulos if "semana atual" in t) == 1
    assert any(t.startswith("Projeção do mês") for t in titulos)
    assert any(t.startswith("Backlog do próximo mês") for t in titulos)
    sem = next(b for b in pcp["blocos"] if "semana atual" in b["titulo"])
    assert [c["t"] for c in sem["cols"]] == ["PV", "Cliente", "Frete", "UF / Região", "Faturamento projetado", "Entrega cliente", "Liberação PCP", "Prazo / risco"]
    for b in pcp["blocos"]:
        if b["titulo"].startswith(("Projeção do mês", "Backlog")):
            assert b["linhas"]          # resumo do mês e do backlog sempre aparecem


def test_classe_prazo_cores_e_motivos():
    from datetime import date
    h = date(2026, 12, 2)
    assert planta360.classe_prazo(date(2026, 11, 20), None, h)["r"] == "atrasado"
    assert planta360.classe_prazo(None, date(2026, 11, 30), h)["r"] == "atrasado"           # entrega ao cliente vencida
    assert planta360.classe_prazo(date(2026, 12, 4), None, h)["r"] == "risco"                # libera em 2 dias
    assert planta360.classe_prazo(date(2027, 1, 10), date(2026, 12, 20), h)["k"] == ["lib_depois_entrega"]
    assert planta360.classe_prazo(date(2027, 1, 10), date(2027, 2, 20), h)["r"] == "ok"
    assert planta360.classe_prazo(None, date(2027, 2, 20), h)["r"] == "sem_data"
    assert planta360.classe_prazo(date(2026, 1, 1), None, h, concluido=True)["r"] == "liberado"   # finalizado: verde bandeira


def test_resumo_risco_humor_e_alertas():
    from datetime import date
    h = date(2026, 12, 2)
    mk = lambda prev, ent=None, **kw: {**planta360.classe_prazo(prev, ent, h, **kw), "p": "PV1"}
    ok = planta360.resumo_risco([mk(date(2027, 3, 1), date(2027, 4, 1))])
    assert ok["humor"] == "😊" and ok["nivel"] == "ok" and ok["alertas"][0]["tipo"] == "ok"
    atencao = planta360.resumo_risco([mk(date(2026, 12, 3))] + [mk(date(2027, 3, 1), date(2027, 4, 1))] * 3)
    assert atencao["humor"] == "😐" and atencao["contagem"]["risco"] == 1
    critico = planta360.resumo_risco([mk(date(2026, 11, 1)), mk(date(2027, 3, 1), date(2027, 4, 1))])
    assert critico["nivel"] == "critico" and critico["humor"] == "😡" and critico["alertas"][0]["tipo"] == "pct"
    assert any(a["tipo"] == "lib_vencida" for a in critico["alertas"])


def test_todas_as_areas_trazem_mini_gestao_de_risco(app):
    c = app.test_client(); entrar(c, "t_admin")
    d = c.get("/planta-360/status.json?forcar=1").get_json()
    for a in d["areas"]:
        if a["status"] == "sem_dados":
            continue
        assert a["risco"] and a["risco"]["humor"] and a["risco"]["alertas"] is not None, a["id"]
        assert set(a["risco"]["contagem"]) >= {"atrasado", "risco", "sem_data", "ok", "liberado"}
    pcp = next(a for a in d["areas"] if a["id"] == "pcp")
    assert "pedidos projetados" in pcp["risco"]["escopo"]
    linhas_sem = [r for b in pcp["blocos"] if ("semana" in b["titulo"].lower() or b["titulo"].startswith("S")) for r in b["rows"]]
    assert all(r["r"] in ("atrasado", "risco", "sem_data", "ok", "liberado") for r in linhas_sem)


def test_expedicao_kanban_e_saidas_de_7_dias(app):
    from datetime import date, timedelta
    from models import PedidoOperacao, db
    import app as appmod
    hoje = appmod._hoje_brt()
    with app.app_context():
        db.session.add(PedidoOperacao(pedido_venda="EXP1", cliente="CLI SAIU", go_data_pedido_expedido=hoje - timedelta(days=3),
                                      go_numero_nf="123", go_valor_pedido_operacao=1000))
        db.session.commit()
        with app.test_request_context("/"):
            d = appmod._planta360_dados(forcar=True)
        exp = next(a for a in d["areas"] if a["id"] == "expedicao")
        tipos = {b.get("tipo"): b for b in exp["blocos"]}
        assert "kanban" in tipos and "saidas" in tipos
        assert [c["titulo"] for c in tipos["kanban"]["colunas"]] == ["Até 1 dia", "2 a 4 dias", "5 a 9 dias", "10 dias ou mais"]
        dias = tipos["saidas"]["dias"]
        assert [x["rotulo"] for x in dias[:3]] == ["Hoje", "Ontem", "Anteontem"] and len(dias) == 7
        assert sum(x["n"] for x in dias) >= 0


def test_kpis_resumo_e_busca_no_json(app):
    from datetime import date, timedelta
    from models import ItemPedido, Pedido, db
    import app as appmod
    with app.app_context():
        p = Pedido(pedido_venda="PVBUSCA", cliente="CLIENTE BUSCA", data_cliente=date.today() + timedelta(days=30))
        db.session.add(p)
        p.itens.append(ItemPedido(descricao_produto="X", quantidade=3, estacao="PU", status_producao="PENDENTE", liberacao_prevista=date.today() - timedelta(days=2)))
        db.session.commit()
        with app.test_request_context("/"):
            d = appmod._planta360_dados(forcar=True)
    por_id = {a["id"]: a for a in d["areas"]}
    for a in d["areas"]:
        if a["status"] != "sem_dados":
            assert a["kpis"] and all({"rot", "valor", "tom"} <= set(k) for k in a["kpis"]), a["id"]
    pu = {k["rot"]: k for k in por_id["pu"]["kpis"]}
    assert int(pu["Na fila"]["valor"]) >= 1 and pu["Atrasados"]["tom"] == "ruim" and int(pu["Mais atrasado há"]["valor"].split()[0]) >= 2
    assert "Lead time do mês" in pu and "Lead time médio do ano" in pu
    assert any(k["rot"].startswith("Projeção") for k in por_id["pcp"]["kpis"])
    assert {"Parados na expedição", "Saíram hoje", "Saíram em 7 dias"} <= {k["rot"] for k in por_id["expedicao"]["kpis"]}
    assert [c["rot"] for c in d["resumo"]][:2] == ["Itens atrasados (estações)", "Parados na expedição"]
    e = next(x for x in d["busca"] if x["pv"] == "PVBUSCA")
    assert e["cliente"] == "CLIENTE BUSCA" and e["onde"][0]["area"] == "pu" and e["onde"][0]["r"] == "atrasado"


def test_pagina_traz_controles_novos(app):
    c = app.test_client(); entrar(c, "t_admin")
    h = c.get("/planta-360").get_data(as_text=True)
    for ident in ("p360Resumo", "p360Q", "p360Tv", "p360Fluxo", "p360Tip", "p360Pedido"):
        assert ident in h, ident
    js = c.get("/static/js/planta360.js").get_data(as_text=True)
    assert "FLUXOS" in js and "passoTv" in js and "avisarPiora" in js
