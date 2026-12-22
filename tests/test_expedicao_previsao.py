from datetime import datetime, timedelta

import app as app_mod
from models import PedidoOperacao, Transportadora, db


def _po(pv, exp, nf="999", transp=None, embarque_manual=False):
    po = PedidoOperacao(cliente="CLI " + pv, pedido_venda=pv, frete="FOB", go_data_pedido_expedido=exp,
                        go_numero_nf=nf, go_valor_pedido_operacao=100.0)
    if transp:
        t = Transportadora.query.filter_by(nome=transp).first() or Transportadora(nome=transp)
        db.session.add(t)
        db.session.flush()
        po.go_transportadora_id = t.id
    if embarque_manual:
        po.go_embarque_manual_em = datetime.utcnow()
    db.session.add(po)
    return po


def test_expedicao_de_hoje_sem_transportadora_e_so_previsao(app):
    with app.app_context():
        hoje = app_mod._hoje_brt()
        ontem = hoje - timedelta(days=1)
        _po("EXP-1", hoje)                                   # hoje, sem transportadora -> a confirmar
        _po("EXP-2", hoje, transp="TRANSP TESTE")            # hoje, com transportadora -> expedido
        _po("EXP-3", ontem)                                  # ontem, sem transportadora -> expedido (já passou)
        _po("EXP-4", hoje, embarque_manual=True)             # embarque lançado à mão -> expedido
        db.session.commit()
        r = app_mod._expedidos_recentes_painel(hoje)
        hoje_pv = {i["pedido_venda"] for i in r["hoje"]}
        ontem_pv = {i["pedido_venda"] for i in r["ontem"]}
        assert "EXP-1" not in hoje_pv and "EXP-1" in r["a_confirmar"]
        assert "EXP-2" in hoje_pv
        assert "EXP-4" in hoje_pv
        assert "EXP-3" in ontem_pv
        # KPI "Expedidos hoje" e o aviso do painel
        assert app_mod._expedicao_so_previsao(PedidoOperacao.query.filter_by(pedido_venda="EXP-1").first(), hoje, None, hoje)
        assert not app_mod._expedicao_so_previsao(PedidoOperacao.query.filter_by(pedido_venda="EXP-3").first(), ontem, None, hoje)


def test_painel_mostra_aviso_a_confirmar(app):
    from conftest import entrar
    with app.app_context():
        hoje = app_mod._hoje_brt()
        _po("EXP-5", hoje)
        db.session.commit()
    c = app.test_client(); entrar(c, "t_admin")
    h = c.get("/painel").get_data(as_text=True)
    assert "previsão, a confirmar" in h and "EXP-5" in h
