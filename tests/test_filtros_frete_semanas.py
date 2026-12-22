from datetime import date

from models import ItemPedido, Pedido, db
from conftest import entrar

S1 = "SEMANA 01 / JAN / 2027"
S2 = "SEMANA 02 / JAN / 2027"
S3 = "SEMANA 03 / JAN / 2027"


def _pedido(app, pv, cliente, frete, semana):
    with app.app_context():
        p = Pedido(cliente=cliente, pedido_venda=pv, frete=frete, data_cliente=date(2027, 3, 10))
        p.itens.append(ItemPedido(descricao_produto="P " + pv, quantidade=1, estacao="PU",
                                  status_producao="PENDENTE", planejamento_semanal=semana))
        db.session.add(p)
        db.session.commit()


def _dados(app):
    _pedido(app, "FS-1", "CLI UM", "CIF", S1)
    _pedido(app, "FS-2", "CLI DOIS", "FOB", S2)
    _pedido(app, "FS-3", "CLI TRES", "FOB", S3)


def test_filtro_frete_multiplo(app):
    _dados(app)
    c = app.test_client(); entrar(c, "t_admin")
    h = c.get("/?frete=CIF").get_data(as_text=True)
    assert "CLI UM" in h and "CLI DOIS" not in h and "CLI TRES" not in h
    h = c.get("/?frete=CIF,FOB").get_data(as_text=True)
    assert "CLI UM" in h and "CLI DOIS" in h and "CLI TRES" in h
    assert 'name="frete"' in h and "Frete" in h


def test_filtro_varias_semanas(app):
    _dados(app)
    c = app.test_client(); entrar(c, "t_admin")
    h = c.get("/?planejamento_semanal=" + S1).get_data(as_text=True)
    assert "CLI UM" in h and "CLI DOIS" not in h
    h = c.get("/?planejamento_semanal=" + S1 + "," + S3).get_data(as_text=True)
    assert "CLI UM" in h and "CLI TRES" in h and "CLI DOIS" not in h
    h = c.get("/?frete=FOB&planejamento_semanal=" + S1 + "," + S3).get_data(as_text=True)
    assert "CLI TRES" in h and "CLI UM" not in h and "CLI DOIS" not in h
    # seletor de várias semanas na tela
    assert 'class="form-check-input ms-chk" value="' + S1 + '"' in h


def test_filtros_so_aplicam_no_botao_filtrar(app):
    c = app.test_client(); entrar(c, "t_admin")
    h = c.get("/").get_data(as_text=True)
    assert "requestSubmit" not in h
    assert 'title="Aplicar filtros"' in h
