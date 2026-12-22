from datetime import date

from models import ItemPedido, Pedido, PedidoOperacao, db
from conftest import entrar


def _pedido(app, pv, com_go):
    with app.app_context():
        p = Pedido(cliente="CLIENTE IDS", pedido_venda=pv, cnpj="12.345.678/0001-90", data_cliente=date(2027, 3, 10))
        p.itens.append(ItemPedido(descricao_produto="X", quantidade=1, estacao="PU", status_producao="PENDENTE"))
        db.session.add(p)
        if com_go:
            db.session.add(PedidoOperacao(cliente="CLIENTE IDS", pedido_venda=pv, go_proposta="PROP-777",
                                          go_pedido_compra_cliente="PC-888", go_contrato="CT-999"))
        db.session.commit()
        return p.id


def test_topo_mostra_proposta_pc_contrato(app):
    pid = _pedido(app, "ID-1", True)
    c = app.test_client(); entrar(c, "t_admin")
    h = c.get(f"/pedidos/{pid}").get_data(as_text=True)
    topo = h.split('class="pg-hero-ids"')[1].split("pg-acoes")[0]
    assert "PROP-777" in topo and "PC-888" in topo and "CT-999" in topo and "12.345.678/0001-90" in topo


def test_topo_sem_contrato_nao_mostra_contrato(app):
    pid = _pedido(app, "ID-2", False)
    c = app.test_client(); entrar(c, "t_admin")
    h = c.get(f"/pedidos/{pid}").get_data(as_text=True)
    topo = h.split('class="pg-hero-ids"')[1].split("pg-acoes")[0]
    assert "não informada" in topo and "não informado" in topo and "Contrato" not in topo
