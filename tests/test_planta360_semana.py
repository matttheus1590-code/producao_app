from datetime import date, timedelta

from models import ItemPedido, Pedido, db
import app as app_mod


def test_janela_da_estacao_tem_coluna_semana_pcp(app):
    with app.test_request_context("/"):
        p = Pedido(cliente="CLIENTE SEMANA", pedido_venda="T-SEM-1", frete="cif", estado="rj", data_cliente=date.today() + timedelta(days=30))
        p.itens.append(ItemPedido(descricao_produto="ITEM COM SEMANA", quantidade=2, estacao="PU", status_producao="PENDENTE",
                                  planejamento_semanal="SEMANA 03 / DEZ / 2026"))
        p.itens.append(ItemPedido(descricao_produto="ITEM SEM SEMANA", quantidade=1, estacao="PU", status_producao="PENDENTE"))
        db.session.add(p)
        db.session.commit()
        dados = app_mod._planta360_dados(forcar=True)
        achados = []
        for area in dados["areas"].values() if isinstance(dados.get("areas"), dict) else dados["areas"]:
            for b in area.get("blocos", []) or []:
                if b.get("rows") and b["cols"] and b["cols"][0]["t"] == "Produto":
                    assert [c["t"] for c in b["cols"]][:4] == ["Produto", "Qtd", "Semana PCP", "Frete"]
                    for r in b["rows"]:
                        assert len(r["c"]) == len(b["cols"])
                        achados.append(r["c"])
        com = [c for c in achados if c[0] == "ITEM COM SEMANA"]
        sem = [c for c in achados if c[0] == "ITEM SEM SEMANA"]
        assert com and com[0][2].startswith("Sem 03 · DEZ/26") and com[0][3:5] == ["CIF", "RJ"]
        assert sem and sem[0][2] == "Sem planejamento"
