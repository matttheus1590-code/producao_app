"""Quadro de colaboradores da PLANTA 360° (Bruno, 05/10/2026).

Avatares 3D posicionados em cada área da planta + painel lateral com o quadro de funcionários.
Fica no banco (tabela `colaboradores_planta`), para ser o mesmo quadro para todos que abrem a tela.
Aqui só ficam as constantes e a lista inicial; as rotas estão em app.py (`planta360_colab_*`).
"""

# id da área na planta (mesmos ids de planta360.AREAS / LAYOUT do planta360.js) -> rótulo no quadro.
# "rebarba" é uma ZONA dentro da área PU (não existe como estação/área própria) e "geral" é a visão geral
# (responsável geral / coordenação), posicionada no corredor central.
AREAS_COLAB = [
    ("pu", "PU"),
    ("rebarba", "REBARBA"),
    ("espumagem", "ESPUMAGEM PADRÃO"),
    ("corte", "CORTE"),
    ("metalmecanica", "MECÂNICA"),
    ("projeto_especial", "PROJETOS ESPECIAIS"),
    ("pig_mandril", "PIG MANDRIL"),
    ("borracha", "BORRACHA"),
    ("silicone", "SILICONE"),
    ("expedicao", "EXPEDIÇÃO"),
    ("qualidade", "QUALIDADE"),
    ("pcp", "PCP"),
    ("pd", "P&D"),
    ("almoxarifado", "ALMOXARIFADO"),
    ("geral", "VISÃO GERAL / COORDENAÇÃO"),
]
AREAS_VALIDAS = {a for a, _ in AREAS_COLAB}

# (nome, área, destaque azul na planilha = líder)
INICIAL = [
    ("GUSTAVO KATSURAYAMA FUGITA", "pu", True),
    ("LUIZ CARLOS DE ALMEIDA", "pu", False),
    ("WILLIAM RODRIGUES SAMPAIO", "pu", False),
    ("LUIS GUSTAVO", "pu", False),
    ("EDUARDO", "rebarba", False),
    ("LUCIANO APARECIDO BERALDO DOS SANTOS", "espumagem", True),
    ("ALAN DA SILVA MACHADO", "espumagem", False),
    ("DIEGO PU", "espumagem", False),
    ("GUSTAVO SARAIVA", "espumagem", False),
    ("ALISSON", "espumagem", False),
    ("BRUNO KLEBER MOREIRA", "corte", False),
    ("LEANDRO", "corte", False),
    ("ALEJANDRO SERAFIM", "corte", False),
    ("WELLINGTON SANTOS DA CRUZ", "metalmecanica", True),
    ("ROMILSON SERAFIM DE LIMA", "metalmecanica", False),
    ("AIRTON DE CAMPOS", "metalmecanica", False),
    ("ANTONIO CARLOS LEITE HONORIO", "metalmecanica", False),
    ("MARCUS VINICIUS DE OLIVEIRA PEREIRA", "geral", False),
]

CHAVE_SEED = "colaboradores_planta_seed_05_10_2026"
PAPEIS_EDITAM = ("ADMIN", "PCP", "GESTAO")


def semear_inicial(db, Colaborador):
    """Apaga o quadro atual e grava a lista inicial (usado na 1ª carga e no botão "Restaurar lista inicial")."""
    Colaborador.query.delete()
    for i, (nome, area, lider) in enumerate(INICIAL):
        db.session.add(Colaborador(nome=nome, area=area, lider=lider, ordem=i))
    db.session.commit()


def serializar(c):
    return {"id": c.id, "nome": c.nome, "area": c.area, "lider": bool(c.lider)}


def listar(Colaborador):
    return [serializar(c) for c in Colaborador.query.order_by(Colaborador.ordem, Colaborador.id).all()]


def validar(dados):
    """(erro, nome, area, lider) a partir do JSON recebido."""
    nome = " ".join(str(dados.get("nome") or "").split()).upper()
    area = str(dados.get("area") or "").strip()
    if len(nome) < 2:
        return "Informe o nome do colaborador.", None, None, None
    if len(nome) > 120:
        return "Nome muito longo (máximo 120 caracteres).", None, None, None
    if area not in AREAS_VALIDAS:
        return "Área inválida.", None, None, None
    return None, nome, area, bool(dados.get("lider"))
