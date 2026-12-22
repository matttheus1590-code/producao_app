from datetime import date

from models import ItemPedido, Pedido, db
from conftest import entrar


def _pedido(app, pv, cliente, prevista):
    with app.app_context():
        p = Pedido(cliente=cliente, pedido_venda=pv, data_cliente=date(2027, 3, 10))
        p.itens.append(ItemPedido(descricao_produto="PROD " + pv, quantidade=1, estacao="PU",
                                  status_producao="PENDENTE", liberacao_prevista=prevista))
        db.session.add(p)
        db.session.commit()


def test_coluna_atraso_antecipacao(app):
    _pedido(app, "DP-1", "CLI ANTECIPA", date(2027, 3, 5))   # 5 dias antes
    _pedido(app, "DP-2", "CLI ATRASA", date(2027, 3, 14))    # 4 dias depois
    _pedido(app, "DP-3", "CLI NOPRAZO", date(2027, 3, 10))
    _pedido(app, "DP-4", "CLI SEMDATA", None)
    c = app.test_client(); entrar(c, "t_admin")
    html = c.get("/").get_data(as_text=True)
    assert "5 d antecip." in html
    assert "4 d atraso" in html
    assert "no prazo" in html
    r = c.get("/?sort=dias_prazo_previsto&dir=asc")
    assert r.status_code == 200
    t = r.get_data(as_text=True)
    assert t.index("CLI ATRASA") < t.index("CLI NOPRAZO") < t.index("CLI ANTECIPA")
