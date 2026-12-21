import json

import colaboradores_planta as cp
from models import ColaboradorPlanta, db
from conftest import entrar, token_do_html


def _post(c, url, corpo):
    html = c.get("/planta-360").get_data(as_text=True)
    t = token_do_html(html) or c.get("/login").get_data(as_text=True)
    import re
    m = re.search(r'name="csrf-token" content="([^"]+)"', html)
    return c.post(url, data=json.dumps(corpo), content_type="application/json", headers={"X-CSRF-Token": m.group(1) if m else ""})


def test_lista_inicial_semeada_uma_vez(app):
    with app.app_context():
        import app as app_mod
        app_mod._semear_colaboradores_planta()
        assert ColaboradorPlanta.query.count() == len(cp.INICIAL) == 18
        por_area = {}
        for c in ColaboradorPlanta.query.all():
            por_area.setdefault(c.area, []).append(c)
        assert {a: len(v) for a, v in por_area.items()} == {"pu": 4, "rebarba": 1, "espumagem": 5, "corte": 3, "metalmecanica": 4, "geral": 1}
        lideres = sorted(c.nome for c in ColaboradorPlanta.query.filter_by(lider=True))
        assert lideres == ["GUSTAVO KATSURAYAMA FUGITA", "LUCIANO APARECIDO BERALDO DOS SANTOS", "WELLINGTON SANTOS DA CRUZ"]
        # 2ª chamada não duplica nem traz de volta quem foi removido
        app_mod._semear_colaboradores_planta()
        assert ColaboradorPlanta.query.count() == 18


def test_validar():
    assert cp.validar({"nome": "a", "area": "pu"})[0]
    assert cp.validar({"nome": "Fulano  de Tal", "area": "xx"})[0]
    erro, nome, area, lider = cp.validar({"nome": "  fulano   de tal ", "area": "pu", "lider": 1})
    assert (erro, nome, area, lider) == (None, "FULANO DE TAL", "pu", True)


def test_crud_para_admin_e_bloqueio_para_lider(app):
    c = app.test_client(); entrar(c, "t_admin")
    r = _post(c, "/planta-360/colaboradores", {"nome": "novo fulano", "area": "corte", "lider": False})
    assert r.status_code == 200 and r.get_json()["ok"]
    lista = r.get_json()["lista"]
    novo = next(x for x in lista if x["nome"] == "NOVO FULANO")
    assert novo["area"] == "corte"
    r = _post(c, f"/planta-360/colaboradores/{novo['id']}", {"nome": "novo fulano", "area": "metalmecanica", "lider": True})
    n2 = next(x for x in r.get_json()["lista"] if x["id"] == novo["id"])
    assert n2["area"] == "metalmecanica" and n2["lider"] is True
    assert _post(c, "/planta-360/colaboradores", {"nome": "", "area": "pu"}).status_code == 400
    r = _post(c, f"/planta-360/colaboradores/{novo['id']}/remover", {})
    assert all(x["id"] != novo["id"] for x in r.get_json()["lista"])
    assert r.get_json()["pode_editar"] is True

    l = app.test_client(); entrar(l, "t_lider")
    assert l.get("/planta-360/colaboradores.json").get_json()["pode_editar"] is False
    assert _post(l, "/planta-360/colaboradores", {"nome": "intruso", "area": "pu"}).status_code == 403
    assert _post(l, "/planta-360/colaboradores/restaurar", {}).status_code == 403


def test_restaurar_lista_inicial(app):
    c = app.test_client(); entrar(c, "t_pcp")
    _post(c, "/planta-360/colaboradores", {"nome": "extra um", "area": "pu"})
    r = _post(c, "/planta-360/colaboradores/restaurar", {})
    assert r.status_code == 200 and len(r.get_json()["lista"]) == 18
    assert not any(x["nome"] == "EXTRA UM" for x in r.get_json()["lista"])


def test_pagina_traz_quadro_e_comercial_nao_acessa(app):
    c = app.test_client(); entrar(c, "t_gestao")
    html = c.get("/planta-360").get_data(as_text=True)
    assert "p360Colab" in html and "GUSTAVO KATSURAYAMA FUGITA" in html
    k = app.test_client(); entrar(k, "t_comercial")
    assert k.get("/planta-360/colaboradores.json").status_code == 403
