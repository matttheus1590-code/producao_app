import re
from datetime import date

from models import ItemPedido, Pedido, db
from conftest import entrar


def _pedido(app, pv, prevista, semana):
    with app.app_context():
        p = Pedido(cliente="CLIENTE 2027", pedido_venda=pv, data_cliente=date(2027, 2, 1))
        p.itens.append(ItemPedido(descricao_produto="X", quantidade=1, estacao="PU", status_producao="PENDENTE",
                                  liberacao_prevista=prevista, planejamento_semanal=semana))
        db.session.add(p)
        db.session.commit()
        return p.id


def test_editar_pedido_so_2027(app):
    pid = _pedido(app, "T-2027-A", date(2027, 1, 23), "SEMANA 03 / JAN / 2027")
    c = app.test_client(); entrar(c, "t_admin")
    html = c.get(f"/pedidos/{pid}/editar").get_data(as_text=True)
    sel = re.search(r'<select[^>]*id="epSemana".*?</select>', html, re.S).group(0)
    assert "/ 2027" in sel and "/ 2026" not in sel
    assert "JANEIRO/27" in sel.upper() and "DEZEMBRO/27" in sel.upper()
    assert "2026" not in re.findall(r'<option value="([^"]*)"', sel).__str__()
    dt = re.search(r'<input[^>]*id="epDtPrevista"[^>]*>', html, re.S).group(0)
    assert 'min="2027-01-01"' in dt and 'max="2027-12-31"' in dt


def test_pedido_antigo_continua_editavel(app):
    pid = _pedido(app, "T-2027-B", date(2026, 12, 20), "SEMANA 03 / DEZ / 2026")
    c = app.test_client(); entrar(c, "t_admin")
    html = c.get(f"/pedidos/{pid}/editar").get_data(as_text=True)
    dt = re.search(r'<input[^>]*id="epDtPrevista"[^>]*>', html, re.S).group(0)
    assert 'min="2026-12-20"' in dt and 'max="2027-12-31"' in dt
    assert "SEMANA 03 / DEZ / 2026 (antigo)" in html
