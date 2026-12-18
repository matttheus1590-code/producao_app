from datetime import timedelta

from conftest import entrar, token_do_html
from models import Usuario, db
import app as app_mod


def test_login_e_atividade_gravam_ultimo_acesso(app):
    with app.app_context():
        u = db.session.query(Usuario).filter_by(username="t_pcp").one()
        u.ultimo_acesso = u.ultimo_login = None
        db.session.commit()
    c = app.test_client()
    entrar(c, "t_pcp")
    c.get("/")
    with app.app_context():
        u = db.session.query(Usuario).filter_by(username="t_pcp").one()
        assert u.ultimo_login is not None and u.ultimo_acesso is not None


def test_lista_mostra_online_e_ultimo_acesso(app):
    c = app.test_client()
    entrar(c, "t_pcp")
    with app.app_context():
        u = db.session.query(Usuario).filter_by(username="t_gestao").one()
        u.ultimo_acesso = app_mod._agora_brt() - timedelta(hours=3)
        u.ultimo_login = u.ultimo_acesso
        n = db.session.query(Usuario).filter_by(username="t_comercial").one()
        n.ultimo_acesso = n.ultimo_login = None
        db.session.commit()
    ca = app.test_client()
    entrar(ca, "t_admin")
    html = ca.get("/usuarios").get_data(as_text=True)
    assert "Último acesso" in html
    assert "Online agora" in html          # o próprio admin acabou de acessar
    assert "(há 3 h)" in html              # t_gestao
    assert "sem registro ainda" in html    # t_comercial ainda não entrou


def test_situacao_acesso(app):
    class U: pass
    agora = app_mod._agora_brt()
    u = U(); u.ultimo_acesso = agora - timedelta(minutes=2)
    assert app_mod._situacao_acesso(u, agora) == (True, "agora")
    u.ultimo_acesso = agora - timedelta(minutes=20)
    assert app_mod._situacao_acesso(u, agora) == (False, "há 20 min")
    u.ultimo_acesso = agora - timedelta(days=2, hours=1)
    assert app_mod._situacao_acesso(u, agora) == (False, "há 2 dias")
    u.ultimo_acesso = None
    assert app_mod._situacao_acesso(u, agora) == (False, "nunca acessou")


def test_acesso_com_senha_inicial_pendente_tambem_conta(app):
    """Quem é redirecionado para trocar a senha (ou leva 403) também está usando o sistema."""
    c = app.test_client()
    entrar(c, "t_lider")
    with app.app_context():
        u = db.session.query(Usuario).filter_by(username="t_lider").one()
        u.ultimo_acesso = None
        db.session.commit()
    c.get("/usuarios")  # LIDER não é ADMIN -> 403
    with app.app_context():
        assert db.session.query(Usuario).filter_by(username="t_lider").one().ultimo_acesso is not None
