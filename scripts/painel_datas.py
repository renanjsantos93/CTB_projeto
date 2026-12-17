r"""Data planejada de cada subsistema, lida direto da 04-Dataplanejamento (pasta 01-Base de dados).

O painel não depende mais do PROCV da coluna DATA PLANEJADA da OLODUM: lê a planilha da rede e acha
sozinho a aba e as colunas, então continua certo se a aba mudar de nome ou as colunas mudarem de lugar.
  - coluna do subsistema: a que tem mais códigos iguais aos SUBSISTEMA da PCP_ATIVIDADE;
  - coluna da data: na mesma aba, a de título "Data de conclusão" (não a "Data de conclusão - Replanejada");
    sem ela, a de título com "PLANEJ"; senão a com mais datas (empate: a mais perto, à direita, do subsistema).
Cada subsistema fica com a primeira data válida da planilha (linha sem data é pulada, não vira 0).
Sem data, mas com texto na coluna (ex.: "Concluído"), o painel mostra esse texto.
Lê todas as abas que têm subsistemas da OLODUM. Os códigos são comparados sem espaços e com qualquer
travessão como hífen. O subsistema que não está na planilha (ou está com o código errado) fica com a data
do seu sistema (coluna SYSTEM / SOP), a mais tarde entre as linhas do sistema.

Sozinho, mostra o que achou:  python painel_datas.py <04-Dataplanejamento.xlsx> [<OLODUM_BASEDADOS.xlsx>]
"""
import datetime
import re
import sys
from pathlib import Path

import openpyxl
from openpyxl.utils import get_column_letter

LINHAS_CABECALHO = 10  # o cabeçalho é procurado nas primeiras linhas da aba


def data_iso(v):
    """aaaa-mm-dd, ou None quando o valor não é uma data (vazio, 0, 00:00:00, texto)."""
    if isinstance(v, datetime.datetime):
        return v.date().isoformat() if v.year > 1900 else None
    if isinstance(v, datetime.date):
        return v.isoformat() if v.year > 1900 else None
    if isinstance(v, (int, float)) and not isinstance(v, bool) and 30000 < v < 80000:
        return (datetime.date(1899, 12, 30) + datetime.timedelta(days=int(v))).isoformat()
    texto = str(v or "").strip()
    m = re.match(r"^(\d{1,2})/(\d{1,2})/(\d{4})", texto)
    if m and 1 <= int(m.group(2)) <= 12 and 1 <= int(m.group(1)) <= 31:
        return "%s-%02d-%02d" % (m.group(3), int(m.group(2)), int(m.group(1)))
    m = re.match(r"^(\d{4})-(\d{2})-(\d{2})", texto)
    return m.group(0) if m else None


def _norm(v):
    """Código comparável: maiúsculo, sem espaços, travessões viram hífen."""
    texto = str(v or "").upper()
    for traco in "\u2010\u2011\u2012\u2013\u2014\u2212":
        texto = texto.replace(traco, "-")
    return re.sub(r"\s+", "", texto)


def _coluna_com_mais(linhas, conhecidos, fora=()):
    contagem = {}
    for r in linhas:
        for i, v in enumerate(r):
            if i not in fora and v is not None and _norm(v) in conhecidos:
                contagem[i] = contagem.get(i, 0) + 1
    if not contagem:
        return None, 0
    col = max(contagem, key=lambda i: (contagem[i], -i))
    return col, contagem[col]


def _ler_aba(ws, conhecidos, sistemas):
    """Lê uma aba: (acertos, texto, {sub_norm: data}, {sis_norm: data mais tarde}, {sub_norm}) ou None."""
    try:
        ws.reset_dimensions()  # não confiar no tamanho gravado no arquivo: lê até a última linha de verdade
    except AttributeError:
        pass
    linhas = [r for r in ws.iter_rows(values_only=True)]
    col_sub, acertos = _coluna_com_mais(linhas, conhecidos)
    if col_sub is None:
        return None
    col_sis, _ = _coluna_com_mais(linhas, sistemas, fora=(col_sub,))
    largura = max(len(r) for r in linhas)
    datas_por_col = {i: sum(1 for r in linhas if i < len(r) and data_iso(r[i])) for i in range(largura)
                     if i not in (col_sub, col_sis)}
    datas_por_col = {i: n for i, n in datas_por_col.items() if n}
    if not datas_por_col:
        return None
    cabecalho = {}
    for r in linhas[:LINHAS_CABECALHO]:
        for i, v in enumerate(r):
            if isinstance(v, str) and v.strip():
                cabecalho.setdefault(i, v.strip())

    def titulo(i):
        return _norm(cabecalho.get(i))
    # 1º "Data de conclusão" (a data do sistema; a coluna "Data de conclusão - Replanejada" não entra);
    # 2º um título com "PLANEJ"; 3º qualquer coluna com datas.
    candidatas = ([i for i in datas_por_col if "CONCLUS" in titulo(i) and "REPLANEJ" not in titulo(i)]
                  or [i for i in datas_por_col if "PLANEJ" in titulo(i) and "REPLANEJ" not in titulo(i)]
                  or list(datas_por_col))
    col_data = max(candidatas, key=lambda i: (datas_por_col[i], i > col_sub, -abs(i - col_sub)))

    def valor(r, i):
        return r[i] if i is not None and i < len(r) else None
    por_sub, por_sis, listados, por_sub_txt = {}, {}, set(), {}
    for r in linhas:
        bruto = valor(r, col_data)
        iso = data_iso(bruto)
        sub = _norm(valor(r, col_sub))
        if sub in conhecidos:
            listados.add(sub)
            if iso:
                por_sub.setdefault(sub, iso)
            elif isinstance(bruto, str) and re.sub(r"\s+", " ", bruto).strip() not in ("", "-", "—", "0"):
                # Texto no lugar da data (ex.: "Concluído"): o painel mostra o texto.
                por_sub_txt.setdefault(sub, re.sub(r"\s+", " ", bruto).strip())
        sis = _norm(valor(r, col_sis))
        if iso and sis in sistemas:
            por_sis[sis] = max(por_sis.get(sis, iso), iso)

    def nome(i):
        return get_column_letter(i + 1) + (' "%s"' % cabecalho[i] if i in cabecalho else "")
    texto = "aba %s: subsistema na coluna %s, %sdata na coluna %s" % (
        ws.title, nome(col_sub), "sistema na coluna %s, " % nome(col_sis) if col_sis is not None else "",
        nome(col_data))
    return acertos, texto, por_sub, por_sis, listados, por_sub_txt


def ler_datas(planilha, subsistemas, sistemas=()):
    """Lê a 04-Dataplanejamento (todas as abas que têm subsistemas da OLODUM).
    Devolve (datas, texto) com datas = {"sub": {subsistema: iso}, "sis": {sistema: iso mais tarde},
    "texto": {subsistema sem data: texto da coluna da data, ex. "Concluído"},
    "listados": {subsistemas que aparecem na planilha, com ou sem data}}; as chaves já normalizadas (norm)."""
    conhecidos = {_norm(s) for s in subsistemas if s}
    sistemas = {_norm(s) for s in sistemas if s}
    wb = openpyxl.load_workbook(planilha, read_only=True, data_only=True)
    abas = [a for a in (_ler_aba(ws, conhecidos, sistemas) for ws in wb.worksheets) if a]
    wb.close()
    datas = {"sub": {}, "sis": {}, "texto": {}, "listados": set()}
    if not abas:
        return datas, "nenhuma aba de %s tem os subsistemas da OLODUM com datas" % Path(planilha).name
    for _, _, por_sub, por_sis, listados, por_sub_txt in sorted(abas, key=lambda a: -a[0]):
        for k, v in por_sub.items():
            datas["sub"].setdefault(k, v)
        for k, v in por_sub_txt.items():
            datas["texto"].setdefault(k, v)
        for k, v in por_sis.items():
            datas["sis"][k] = max(datas["sis"].get(k, v), v)
        datas["listados"] |= listados
    for k in datas["sub"]:
        datas["texto"].pop(k, None)  # data vale mais que texto (o subsistema pode estar em duas linhas)
    # "CONCLUÍDO", "Concluído" e "concluído" viram um só (a grafia mais usada), para o filtro não repetir.
    contagem = {}
    for v in datas["texto"].values():
        contagem[v] = contagem.get(v, 0) + 1
    grafia = {}
    for v in sorted(contagem, key=lambda v: (-contagem[v], v)):
        grafia.setdefault(v.upper(), v)
    datas["texto"] = {k: grafia[v.upper()] for k, v in datas["texto"].items()}
    return datas, "; ".join(a[1] for a in abas) + ": %d subsistemas com data, %d com texto (ex.: %s)" % (
        len(datas["sub"]), len(datas["texto"]), ", ".join(sorted(set(datas["texto"].values()))[:3]) or "nenhum")


norm = _norm


if __name__ == "__main__":
    if len(sys.argv) < 3:
        sys.exit("uso: python painel_datas.py <04-Dataplanejamento.xlsx> <OLODUM_BASEDADOS.xlsx>")
    wb = openpyxl.load_workbook(sys.argv[2], read_only=True, data_only=True)
    ws = wb["PCP_ATIVIDADE"].iter_rows(values_only=True)
    cab = next(ws)
    i, j = cab.index("SUBSISTEMA"), cab.index("SISTEMA")
    pares = {(r[j], r[i]) for r in ws if len(r) > i and r[i]}
    wb.close()
    datas, como = ler_datas(sys.argv[1], {p[1] for p in pares}, {p[0] for p in pares})
    print(como)
    for sis, sub in sorted(pares, key=str):
        if _norm(sub) not in datas["sub"]:
            print("  sem data:", sub, "(sistema %s: %s)" % (sis, datas["sis"].get(_norm(sis), "sem data")))
