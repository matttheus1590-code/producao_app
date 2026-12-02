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


def test_estacao_mostra_em_producao_e_fila_com_pedido_e_quantidade(app):
    from models import ItemPedido, Pedido, db
    import app as appmod
    with app.app_context():
        p = Pedido(pedido_venda="PV360A", cliente="CLIENTE X")
        db.session.add(p)
        p.itens.append(ItemPedido(descricao_produto="PIG 10 POL", quantidade=12, estacao="ESPUMAGEM", status_producao="PENDENTE"))
        p.itens.append(ItemPedido(descricao_produto="PIG 12 POL", quantidade=5, estacao="ESPUMAGEM", status_producao="EM PRODUÇÃO"))
        db.session.commit()
        with app.test_request_context("/"):
            d = appmod._planta360_dados(forcar=True)
        esp = next(a for a in d["areas"] if a["id"] == "espumagem")
        por_titulo = {b["titulo"]: b for b in esp["blocos"]}
        assert set(por_titulo) == {"Em produção", "Na fila"}
        fila = por_titulo["Na fila"]
        assert any("PV360A" in l["rot"] and l["valor"] == "12 un" for l in fila["linhas"])
        assert "un" in fila["resumo"] and "pedido" in fila["resumo"]
        prod = por_titulo["Em produção"]
        assert any("PV360A" in l["rot"] and l["valor"] == "5 un" for l in prod["linhas"])


def test_pcp_mostra_semana_atual_proxima_mes_e_backlog(app):
    c = app.test_client(); entrar(c, "t_admin")
    d = c.get("/planta-360/status.json?forcar=1").get_json()
    pcp = next(a for a in d["areas"] if a["id"] == "pcp")
    titulos = [b["titulo"] for b in pcp["blocos"]]
    assert any(t.startswith("Semana atual") for t in titulos)
    assert any(t.startswith("Próxima semana") for t in titulos)
    assert any(t.startswith("Projeção do mês") for t in titulos)
    assert any(t.startswith("Backlog do próximo mês") for t in titulos)
    for b in pcp["blocos"]:
        assert b["linhas"]
