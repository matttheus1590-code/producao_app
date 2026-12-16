"""Unificação de nomes de vendedores (16/12/2026)."""
from datetime import date

from conftest import entrar, token_do_html
from models import Pedido, PedidoOperacao, VendedorAlias, db
from vendedores import sugerir_unificacao


def test_sugestao_junta_variantes_no_nome_mais_completo():
    s = sugerir_unificacao({
        "JOSÉ CARLOS": 367, "José Carlos Esmeraldo": 5, "JOSE": 12, "JOSÉ ESMERALDO": 1,
        "ELIAS": 97, "ELIAS VITOR": 29, "Elias Vitor": 9,
        "VITOR": 13, "VITOR AUGUSTO": 7, "Vitor Augusto Ribeiro dos Santos": 13,
        "ISAIAS": 63, "Isaías Barreto": 16, "ISAÍAS BARRETA": 3,
        "Rui spessoto": 7, "RUI": 89, "Doralice silva": 2,
    })
    assert {s[k][0] for k in ("JOSÉ CARLOS", "JOSE", "JOSÉ ESMERALDO", "José Carlos Esmeraldo")} == {"José Carlos Esmeraldo"}
    assert {s[k][0] for k in ("ELIAS", "ELIAS VITOR", "Elias Vitor")} == {"Elias Vitor"}
    # "VITOR" não vira "Elias Vitor": o 1º nome é que casa, não o sobrenome
    assert {s[k][0] for k in ("VITOR", "VITOR AUGUSTO")} == {"Vitor Augusto Ribeiro dos Santos"}
    assert s["ISAÍAS BARRETA"][0] == "Isaías Barreto" and s["ISAIAS"][0] == "Isaías Barreto"
    assert s["Rui spessoto"][0] == "Rui Spessoto" and s["Doralice silva"][0] == "Doralice Silva"


def test_sugestao_nao_junta_primeiro_nome_ambiguo():
    s = sugerir_unificacao({"JOÃO": 10, "João Pedro Alves": 4, "João Carlos Lima": 3})
    assert s["JOÃO"][0] == "JOÃO" or s["JOÃO"][0] == "João"  # não escolhe um dos dois sem saber
    assert s["João Pedro Alves"][0] != s["João Carlos Lima"][0]


def _pedido(pv, vend, cliente="Cli"):
    p = Pedido(cliente=cliente, pedido_venda=pv, vendedor=vend, data_inclusao_pedido=date(2026, 12, 1))
    db.session.add(p)
    db.session.add(PedidoOperacao(pedido_venda=pv, cliente=cliente, vendedor=vend))


def test_aplicar_atualiza_pedidos_grava_regra_e_vale_pra_pedido_novo(app):
    with app.app_context():
        _pedido("8101", "JOSÉ CARLOS")
        _pedido("8102", "José Carlos Esmeraldo")
        db.session.commit()
    c = app.test_client()
    entrar(c, "t_admin")
    pagina = c.get("/admin/vendedores")
    assert pagina.status_code == 200
    r = c.post("/admin/vendedores/aplicar", data={"csrf_token": token_do_html(pagina.get_data(as_text=True)), "orig": ["JOSÉ CARLOS", "José Carlos Esmeraldo"], "novo": ["José Carlos Esmeraldo", "José Carlos Esmeraldo"]})
    assert r.status_code == 302
    with app.app_context():
        assert {p.vendedor for p in Pedido.query.filter(Pedido.pedido_venda.in_(["8101", "8102"]))} == {"José Carlos Esmeraldo"}
        assert {p.vendedor for p in PedidoOperacao.query.filter(PedidoOperacao.pedido_venda.in_(["8101", "8102"]))} == {"José Carlos Esmeraldo"}
        assert VendedorAlias.query.filter_by(alias_norm="JOSE CARLOS").first().canonico == "José Carlos Esmeraldo"
        # pedido novo (ou importação) com a grafia antiga já entra com o nome único
        _pedido("8103", "jose carlos")
        db.session.commit()
        assert Pedido.query.filter_by(pedido_venda="8103").first().vendedor == "José Carlos Esmeraldo"


def test_so_admin_abre_a_tela(app):
    c = app.test_client()
    entrar(c, "t_pcp")
    assert c.get("/admin/vendedores").status_code == 403
