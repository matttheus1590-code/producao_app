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
    class U:
        acesso_estimado = False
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


def test_preenche_ultimo_acesso_pelo_historico_antigo(app):
    from datetime import datetime
    from models import HistoricoAlteracao
    with app.app_context():
        u = db.session.query(Usuario).filter_by(username="t_gestao").one()
        u.ultimo_acesso = u.ultimo_login = None
        u.acesso_estimado = None
        db.session.add(HistoricoAlteracao(entidade_tipo="pedido", entidade_id=1, usuario_id=u.id, usuario_nome=u.nome,
                                          campo="x", valor_novo="1", criado_em=datetime(2026, 12, 10, 15, 0)))
        db.session.add(HistoricoAlteracao(entidade_tipo="pedido", entidade_id=1, usuario_id=None, usuario_nome=u.nome.upper(),
                                          campo="y", valor_novo="1", criado_em=datetime(2026, 12, 12, 18, 30)))
        db.session.commit()
        app_mod._preencher_acesso_historico(app)
        db.session.refresh(u)
        assert u.acesso_estimado is True
        assert u.ultimo_acesso == datetime(2026, 12, 12, 15, 30)   # UTC -> Brasília (-3h), pega a mais recente
        # rodar de novo não muda nada
        app_mod._preencher_acesso_historico(app)
        db.session.refresh(u)
        assert u.ultimo_acesso == datetime(2026, 12, 12, 15, 30)
    ca = app.test_client()
    entrar(ca, "t_admin")
    html = ca.get("/usuarios").get_data(as_text=True)
    assert "última atividade registrada" in html and "12/12/2026 15:30" in html


def test_acesso_medido_substitui_a_estimativa_e_nao_e_sobrescrito(app):
    c = app.test_client()
    with app.app_context():
        u = db.session.query(Usuario).filter_by(username="t_comercial").one()
        u.acesso_estimado = True
        u.ultimo_acesso = app_mod._agora_brt() - timedelta(days=30)
        db.session.commit()
    entrar(c, "t_comercial")
    with app.app_context():
        u = db.session.query(Usuario).filter_by(username="t_comercial").one()
        assert u.acesso_estimado is False and u.ultimo_login is not None
        app_mod._preencher_acesso_historico(app)  # não pode voltar a "estimado"
        db.session.refresh(u)
        assert u.acesso_estimado is False
