"""Leitura da planilha de faturamento REALIZADO enviada pelo Fiscal (Bruno, 02/12/2026).

Fluxo: o projetado vem da Listagem Geral (planejamento PCP); no fim do mês o Bruno
envia, na própria tela "Faturamento e Projeção", a planilha do Fiscal com tudo o
que foi faturado. Este módulo só lê a planilha (xlsx/csv) e devolve as linhas —
não conhece Flask nem banco.

A planilha do Fiscal pode ter colunas com nomes variados ("Valor Total NF",
"Vlr Contábil", "Total da Nota"...), então o cabeçalho é detectado sozinho e o
resultado diz QUAL coluna foi usada para cada campo; se a detecção errar, a tela
deixa escolher as colunas à mão (parâmetro `mapa`) sem enviar o arquivo de novo.
"""
import csv
import io
import re
import unicodedata
from datetime import date, datetime

EXTENSOES = (".xlsx", ".xlsm", ".csv")
MAX_BYTES = 8 * 1024 * 1024
LINHAS_PARA_ACHAR_CABECALHO = 25

# papel -> palavras-chave (já sem acento/minúsculas), da mais específica para a mais genérica
_CHAVES = {
    "valor": ["valor total da nota", "valor total nf", "valor total da nf", "valor da nota", "valor da nf", "valor nf",
              "valor contabil", "vl contabil", "vlr contabil", "valor liquido", "total da nota", "total nf",
              "valor total", "vlr total", "vl total", "valor", "vlr", "total"],
    "nf": ["numero da nf", "numero nf", "numero da nota", "n nf", "nº nf", "nf-e", "nfe", "nota fiscal", "nf", "nota", "numero"],
    "data": ["data de emissao", "data emissao", "dt emissao", "emissao", "data da nota", "data"],
    "cliente": ["cliente", "destinatario", "razao social", "nome do cliente", "nome", "empresa"],
    "pedido": ["pedido de venda", "pedido venda", "pedido", "pv"],
    "situacao": ["situacao", "status", "cancelad"],
}
_ROTULOS = {"valor": "Valor", "nf": "Nº da NF", "data": "Data de emissão", "cliente": "Cliente",
            "pedido": "Pedido de venda", "situacao": "Situação"}


class ErroPlanilha(Exception):
    """Mensagem em português, própria para mostrar ao usuário."""


class SemColunaValor(ErroPlanilha):
    """Planilha legível, mas a coluna do valor não foi detectada: a tela deixa escolher as colunas."""


def _sem_acento(txt):
    txt = unicodedata.normalize("NFKD", str(txt or ""))
    return "".join(c for c in txt if not unicodedata.combining(c)).lower().strip()


def _norm_cab(txt):
    return re.sub(r"[^a-z0-9º ]+", " ", _sem_acento(txt)).strip()


def num_br(v):
    """Número de célula: float/int direto; texto 'R$ 1.234,56' / '1234.56' / '(1.234,56)'. Vazio/ruim -> None."""
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    t = str(v).strip().replace("R$", "").replace(" ", "").replace("\xa0", "")
    if not t:
        return None
    neg = t.startswith("(") and t.endswith(")")
    t = t.strip("()")
    if t.startswith("-"):
        neg, t = True, t[1:]
    if "," in t:
        t = t.replace(".", "").replace(",", ".")
    elif t.count(".") > 1:
        t = t.replace(".", "")
    try:
        x = float(t)
    except ValueError:
        return None
    return -x if neg else x


def data_celula(v):
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    t = str(v or "").strip()
    if not t:
        return None
    for fmt, tam in (("%d/%m/%Y", 10), ("%Y-%m-%d", 10), ("%d-%m-%Y", 10), ("%d.%m.%Y", 10), ("%d/%m/%y", 8)):
        try:
            return datetime.strptime(t[:tam], fmt).date()
        except ValueError:
            continue
    return None


def _texto_nf(nf):
    if isinstance(nf, float) and nf == int(nf):
        return str(int(nf))
    return str(nf or "").strip()


def _linhas_brutas(conteudo, nome):
    """Lista de linhas (cada uma uma lista de valores) da primeira aba / do csv."""
    ext = "." + nome.lower().rsplit(".", 1)[-1] if "." in nome else ""
    if ext not in EXTENSOES:
        raise ErroPlanilha("Envie a planilha do Fiscal em Excel (.xlsx) ou CSV (.csv).")
    if len(conteudo) > MAX_BYTES:
        raise ErroPlanilha("Arquivo grande demais (limite 8 MB).")
    if ext == ".csv":
        for enc in ("utf-8-sig", "cp1252", "latin-1"):
            try:
                texto = conteudo.decode(enc)
                break
            except UnicodeDecodeError:
                continue
        amostra = texto[:4096]
        delim = max(";,\t|", key=amostra.count)
        return [list(l) for l in csv.reader(io.StringIO(texto), delimiter=delim)]
    try:
        from openpyxl import load_workbook
        wb = load_workbook(io.BytesIO(conteudo), read_only=True, data_only=True)
    except Exception:
        raise ErroPlanilha("Não consegui abrir o arquivo. Confirme que é uma planilha Excel (.xlsx) válida.")
    # primeira aba que tem dados
    for ws in wb.worksheets:
        linhas = [list(r) for r in ws.iter_rows(values_only=True)]
        if any(any(c not in (None, "") for c in l) for l in linhas):
            return linhas
    raise ErroPlanilha("A planilha está vazia.")


def _casa(cab, chave):
    """Cabeçalho (já normalizado) casa com a palavra-chave? Chave curta (nf, pv) só como palavra inteira."""
    if cab == chave:
        return True
    if len(chave) <= 3:
        return chave in cab.split()
    return chave in cab


def _achar_cabecalho(linhas):
    """(índice da linha de cabeçalho, {papel: índice de coluna} detectado)."""
    melhor = (0, -1, {})
    for i, l in enumerate(linhas[:LINHAS_PARA_ACHAR_CABECALHO]):
        cab = [_norm_cab(c) for c in l]
        mapa = {}
        for papel, chaves in _CHAVES.items():
            for chave in chaves:  # da mais específica para a mais genérica
                col = next((j for j, c in enumerate(cab) if c and _casa(c, chave) and j not in mapa.values()), None)
                if col is not None:
                    mapa[papel] = col
                    break
        pontos = len(mapa) + (2 if "valor" in mapa else 0)
        if pontos > melhor[1]:
            melhor = (i, pontos, mapa)
    return melhor[0], melhor[2]


def cabecalhos(conteudo, nome):
    """Para a tela de 'escolher colunas': lista de (índice, título) do cabeçalho detectado."""
    linhas = _linhas_brutas(conteudo, nome)
    i, _ = _achar_cabecalho(linhas)
    return [(j, str(c).strip()) for j, c in enumerate(linhas[i]) if str(c or "").strip()]


def ler(conteudo, nome, mapa=None):
    """Lê a planilha do Fiscal.

    `mapa` (opcional) = {papel: índice de coluna} escolhido à mão; vale sobre a detecção.
    Devolve {"linhas": [{"data","nf","cliente","pedido","valor"}], "mapa": {papel: índice},
    "colunas": {papel: título}, "avisos": [..], "total": float, "n_nfs": int, "ignoradas": int}.
    Levanta ErroPlanilha com mensagem clara se não achar a coluna de valor."""
    linhas = _linhas_brutas(conteudo, nome)
    i_cab, detectado = _achar_cabecalho(linhas)
    cab = [str(c).strip() if c is not None else "" for c in linhas[i_cab]]
    usado = dict(detectado)
    for papel, idx in (mapa or {}).items():
        if idx is None or idx == "":
            usado.pop(papel, None)
        else:
            usado[papel] = int(idx)
    if "valor" not in usado:
        raise SemColunaValor(
            "Não encontrei a coluna do valor faturado. Colunas lidas: " + ", ".join(c for c in cab if c)[:300]
            + ". Escolha a coluna certa na tela.")

    def cel(l, papel):
        j = usado.get(papel)
        return l[j] if j is not None and j < len(l) else None

    saida, ignoradas, canceladas = [], 0, 0
    for l in linhas[i_cab + 1:]:
        if not any(c not in (None, "") for c in l):
            continue
        valor = num_br(cel(l, "valor"))
        if valor is None:
            ignoradas += 1  # texto/cabeçalho repetido/linha em branco de valor
            continue
        primeira = _sem_acento(l[0]) if l else ""
        nf, cliente = cel(l, "nf"), cel(l, "cliente")
        if primeira.startswith("total") or (not nf and not cliente and not cel(l, "data")):
            ignoradas += 1  # linha de total/rodapé da planilha: não é nota
            continue
        if "situacao" in usado and "cancel" in _sem_acento(cel(l, "situacao")):
            canceladas += 1
            continue
        saida.append({
            "data": data_celula(cel(l, "data")),
            "nf": _texto_nf(nf),
            "cliente": str(cliente or "").strip(),
            "pedido": str(cel(l, "pedido") or "").strip(),
            "valor": round(valor, 2),
        })
    if not saida:
        raise ErroPlanilha("Não encontrei nenhuma nota com valor na planilha. Confira a coluna do valor.")

    avisos = []
    if canceladas:
        avisos.append(f"{canceladas} nota(s) cancelada(s) ignorada(s).")
    nfs = {x["nf"] for x in saida if x["nf"]}
    if nfs and len(nfs) < len(saida) * 0.9:
        avisos.append(f"O mesmo nº de NF aparece em várias linhas ({len(saida)} linhas, {len(nfs)} NFs). "
                      "Se o valor repetido for o total da nota (e não o valor de cada item), o total fica maior que o real — confira.")
    if any(x["valor"] < 0 for x in saida):
        avisos.append("Há valores negativos (devoluções/estornos); eles abatem do total.")
    return {
        "linhas": saida,
        "mapa": usado,
        "colunas": {p: (cab[j] if j < len(cab) else "") for p, j in usado.items()},
        "avisos": avisos,
        "total": round(sum(x["valor"] for x in saida), 2),
        "n_nfs": len(nfs),
        "ignoradas": ignoradas,
        "cabecalhos": [(j, c) for j, c in enumerate(cab) if c],
    }


def rotulo_papel(papel):
    return _ROTULOS.get(papel, papel)
