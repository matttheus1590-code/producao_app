import subprocess
import tempfile
from datetime import date, timedelta

from models import Estacao, ItemPedido, Pedido, db
from conftest import entrar
import app as app_mod


def _texto_pdf(dados):
    with tempfile.NamedTemporaryFile(suffix=".pdf") as f:
        f.write(dados)
        f.flush()
        return subprocess.run(["pdftotext", "-layout", f.name, "-"], capture_output=True, text=True).stdout


def _semear(app):
    with app.app_context():
        if not Estacao.query.filter_by(nome="PU").first():
            db.session.add(Estacao(nome="PU", ordem_exibicao=1))
        p = Pedido(cliente="CLIENTE VENDA", pedido_venda="T-VAL-1", data_cliente=date.today() + timedelta(days=20))
        p.itens.append(ItemPedido(descricao_produto="PRODUTO VENDA A", quantidade=10, custo_unitario=100.5, estacao="PU", status_producao="PENDENTE"))
        p.itens.append(ItemPedido(descricao_produto="PRODUTO VENDA B", quantidade=3, custo_unitario=2000, estacao="PU", status_producao="EM_PRODUCAO"))
        # item do mesmo pedido em OUTRA estação: entra no total do pedido, não no da estação
        p.itens.append(ItemPedido(descricao_produto="PRODUTO OUTRA", quantidade=1, custo_unitario=500, estacao="ESPUMAGEM", status_producao="PENDENTE"))
        db.session.add(p)
        db.session.commit()


def test_totais_de_venda_helper(app):
    _semear(app)
    with app.app_context():
        itens = app_mod._itens_relatorio_estacao("PU", "ambos")
        mine = [i for i in itens if i.pedido and i.pedido.pedido_venda == "T-VAL-1"]
        assert len(mine) == 2
        tot = app_mod._totais_venda_pedidos(mine)
        assert tot[mine[0].pedido_id] == 1005.0 + 6000.0 + 500.0
        assert app_mod._soma_venda_itens(mine) == 7005.0
        assert app_mod._fmt_valor_venda(1234567.5) == "1.234.567,50"


def test_pdf_uma_estacao_tem_valores_para_admin(app, cliente):
    _semear(app)
    entrar(cliente, "t_admin")
    r = cliente.get("/estacoes/PU/relatorio.pdf?status=ambos&mp=0")
    assert r.status_code == 200 and r.mimetype == "application/pdf"
    txt = _texto_pdf(r.data)
    assert "Venda item" in txt and "Total pedido" in txt
    assert "1.005,00" in txt and "6.000,00" in txt
    assert "7.505,00" in txt  # total do pedido (inclui item de outra estação)
    assert "TOTAL DE VENDA" in txt
    assert "_com_valores" in r.headers["Content-Disposition"]


def test_pdf_uma_estacao_valores_desligavel_e_sem_acesso_lider(app):
    _semear(app)
    c = app.test_client()
    entrar(c, "t_admin")
    txt = _texto_pdf(c.get("/estacoes/PU/relatorio.pdf?status=ambos&mp=0&valores=0").data)
    assert "Venda item" not in txt and "TOTAL DE VENDA" not in txt
    c2 = app.test_client()
    entrar(c2, "t_lider")
    r = c2.get("/estacoes/PU/relatorio.pdf?status=ambos&mp=0")
    assert r.status_code == 200
    assert "Venda item" not in _texto_pdf(r.data)


def test_pdf_varias_estacoes_com_valores(app):
    _semear(app)
    c = app.test_client()
    entrar(c, "t_pcp")
    r = c.get("/estacoes/relatorio-multiplo.pdf?estacao=PU&status=ambos&mp=0")
    assert r.status_code == 200
    txt = _texto_pdf(r.data)
    assert "Venda item" in txt and "7.505,00" in txt and "TOTAL DE VENDA DA ESTAÇÃO" in txt
    r2 = c.get("/estacoes/relatorio-multiplo.pdf?estacao=PU&status=pendente&mp=1&valores=0")
    assert r2.status_code == 200 and "Venda item" not in _texto_pdf(r2.data)
