"""Executivo de vendas (16/12/2026): só enxerga os pedidos do vendedor vinculado."""
import json
import re
from datetime import date

import pytest

from conftest import entrar
from models import ItemPedido, Pedido, PedidoOperacao, Usuario, db


@pytest.fixture()
def carteira_base(app):
    with app.app_context():
        for pv, cli, vend in (("9001", "Cliente A1", "João Silva"), ("9002", "Cliente A2", "JOAO  SILVA"), ("9003", "Cliente B1", "Maria Souza")):
            if Pedido.query.filter_by(pedido_venda=pv).first():
                continue
            p = Pedido(cliente=cli, pedido_venda=pv, vendedor=vend, data_inclusao_pedido=date(2026, 11, 1), data_cliente=date(2026, 12, 20))
            p.itens.append(ItemPedido(descricao_produto="Pig", quantidade=1, custo_unitario=1000.0))
            db.session.add(p)
            db.session.add(PedidoOperacao(pedido_venda=pv, cliente=cli, vendedor=vend))
        for nome, role, vinc in (("t_exec_joao", "EXECUTIVO", "joao silva"), ("t_exec_novo", "EXECUTIVO", None)):
            if not Usuario.query.filter_by(username=nome).first():
                u = Usuario(username=nome, nome=nome, role=role, ativo=True, vendedor_vinculo=vinc)
                u.set_senha("SenhaTeste2026x")
                db.session.add(u)
        db.session.commit()


def _linhas(resp):
    m = re.search(r'id="cartDados" type="application/json">(.*?)</script>', resp.get_data(as_text=True), re.S)
    return json.loads(m.group(1).replace("\\u0026", "&")) if m else []


def test_carteira_so_com_pedidos_do_vendedor(app, carteira_base):
    c = app.test_client()
    assert entrar(c, "t_exec_joao").status_code == 302
    assert {l["pv"] for l in _linhas(c.get("/consulta-pedido/carteira"))} == {"9001", "9002"}


def test_carteira_traz_campos_pesquisaveis(app, carteira_base):
    with app.app_context():
        go = PedidoOperacao.query.filter_by(pedido_venda="9001").first()
        go.go_pedido_compra_cliente, go.go_proposta, go.go_numero_nf = "PC-4500123", "PROP-77/26", "8899"
        db.session.commit()
    c = app.test_client()
    entrar(c, "t_exec_joao")
    linha = next(l for l in _linhas(c.get("/consulta-pedido/carteira")) if l["pv"] == "9001")
    assert (linha["pc"], linha["proposta"], linha["nf"]) == ("PC-4500123", "PROP-77/26", "8899")
    assert "Pig" in linha["produtos"] and linha["uf"] == "" or linha["uf"].isupper()


def test_detalhe_e_busca_nao_vazam_pedido_de_outro_vendedor(app, carteira_base):
    c = app.test_client()
    entrar(c, "t_exec_joao")
    assert "Cliente A1" in c.get("/consulta-pedido/busca-detalhe?pedido_venda=9001").get_data(as_text=True)
    assert "Cliente B1" not in c.get("/consulta-pedido/busca-detalhe?pedido_venda=9003").get_data(as_text=True)
    assert "Cliente B1" not in c.get("/consulta-pedido/busca-sugestoes?q=9003").get_data(as_text=True)
    assert "Cliente B1" not in c.get("/consulta-pedido/busca-sugestoes?q=Cliente").get_data(as_text=True)


def test_executivo_so_acessa_consulta(app, carteira_base):
    c = app.test_client()
    entrar(c, "t_exec_joao")
    for rota in ("/painel", "/", "/consulta-pedido/planejamento", "/gestao-operacao/listagem-geral", "/usuarios"):
        assert c.get(rota).status_code == 403, rota
    assert c.get("/consulta-pedido").status_code == 200


def test_executivo_sem_vinculo_nao_ve_nada(app, carteira_base):
    c = app.test_client()
    entrar(c, "t_exec_novo")
    assert _linhas(c.get("/consulta-pedido/carteira")) == []
    assert "Cliente A1" not in c.get("/consulta-pedido/busca-sugestoes?q=Cliente").get_data(as_text=True)
    assert "Cliente A1" not in c.get("/consulta-pedido/busca-detalhe?pedido_venda=9001").get_data(as_text=True)


def test_admin_escolhe_o_vendedor_na_carteira(app, carteira_base):
    c = app.test_client()
    entrar(c, "t_admin")
    assert {l["pv"] for l in _linhas(c.get("/consulta-pedido/carteira?vendedor=Maria+Souza"))} == {"9003"}
