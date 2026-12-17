r"""Data planejada de cada subsistema, lida direto da 04-Dataplanejamento (pasta 01-Base de dados).

O painel não depende mais do PROCV da coluna DATA PLANEJADA da OLODUM: lê a planilha da rede e acha
sozinho a aba e as colunas, então continua certo se a aba mudar de nome ou as colunas mudarem de lugar.
  - coluna do subsistema: a que tem mais códigos iguais aos SUBSISTEMA da PCP_ATIVIDADE;
  - coluna da data: na mesma aba, a de título "Data de conclusão" (não a "Data de conclusão - Replanejada");
    sem ela, a de título com "PLANEJ"; senão a com mais datas (empate: a mais perto, à direita, do subsistema).
Cada subsistema fica com a primeira data válida da planilha (linha sem data é pulada, não vira 0).

Sozinho, mostra o que achou:  python painel_datas.py <04-Dataplanejamento.xlsx> [<OLODUM_BASEDADOS.xlsx>]
"""
import datetime
import re
import sys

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
    return re.sub(r"\s+", " ", str(v or "")).strip().upper()


def ler_datas(planilha, subsistemas):
    """({subsistema: 'aaaa-mm-dd'}, texto dizendo a aba e as colunas usadas). Dicionário vazio quando a
    planilha não tem uma coluna com os subsistemas da OLODUM."""
    conhecidos = {_norm(s): s for s in subsistemas if s}
    wb = openpyxl.load_workbook(planilha, read_only=True, data_only=True)
    melhor = None  # (acertos, aba, coluna do subsistema, linhas)
    for ws in wb.worksheets:
        linhas = [r for r in ws.iter_rows(values_only=True)]
        contagem = {}
        for r in linhas:
            for i, v in enumerate(r):
                if v is not None and _norm(v) in conhecidos:
                    contagem[i] = contagem.get(i, 0) + 1
        if contagem:
            col = max(contagem, key=lambda i: (contagem[i], -i))
            if not melhor or contagem[col] > melhor[0]:
                melhor = (contagem[col], ws.title, col, linhas)
    wb.close()
    if not melhor:
        return {}, "nenhuma aba de %s tem os subsistemas da OLODUM" % getattr(planilha, "name", planilha)
    _, aba, col_sub, linhas = melhor
    com_sub = [r for r in linhas if len(r) > col_sub and r[col_sub] is not None and _norm(r[col_sub]) in conhecidos]

    largura = max(len(r) for r in linhas)
    datas_por_col = {i: sum(1 for r in com_sub if i < len(r) and data_iso(r[i])) for i in range(largura) if i != col_sub}
    datas_por_col = {i: n for i, n in datas_por_col.items() if n}
    if not datas_por_col:
        return {}, "a aba %s tem os subsistemas na coluna %s, mas nenhuma coluna com datas" % (
            aba, get_column_letter(col_sub + 1))
    cabecalho = {}
    for r in linhas[:LINHAS_CABECALHO]:
        for i, v in enumerate(r):
            if isinstance(v, str) and v.strip():
                cabecalho.setdefault(i, v.strip())
    def titulo(i):
        return _norm(cabecalho.get(i)).replace(" ", "")
    # 1º "Data de conclusão" (a data do sistema; a coluna "Data de conclusão - Replanejada" não entra);
    # 2º um título com "PLANEJ"; 3º qualquer coluna com datas.
    candidatas = ([i for i in datas_por_col if "CONCLUS" in titulo(i) and "REPLANEJ" not in titulo(i)]
                  or [i for i in datas_por_col if "PLANEJ" in titulo(i) and "REPLANEJ" not in titulo(i)]
                  or list(datas_por_col))
    col_data = max(candidatas, key=lambda i: (datas_por_col[i], i > col_sub, -abs(i - col_sub)))

    datas = {}
    for r in com_sub:
        iso = data_iso(r[col_data]) if col_data < len(r) else None
        if iso:
            datas.setdefault(conhecidos[_norm(r[col_sub])], iso)
    nome = lambda i: get_column_letter(i + 1) + (' "%s"' % cabecalho[i] if i in cabecalho else "")  # noqa: E731
    return datas, "aba %s, subsistema na coluna %s, data na coluna %s: %d subsistemas com data" % (
        aba, nome(col_sub), nome(col_data), len(datas))


if __name__ == "__main__":
    subs = set()
    if len(sys.argv) > 2:
        wb = openpyxl.load_workbook(sys.argv[2], read_only=True, data_only=True)
        ws = wb["PCP_ATIVIDADE"].iter_rows(values_only=True)
        cab = next(ws)
        i = cab.index("SUBSISTEMA")
        subs = {r[i] for r in ws if len(r) > i and r[i]}
        wb.close()
    else:
        sys.exit("uso: python painel_datas.py <04-Dataplanejamento.xlsx> <OLODUM_BASEDADOS.xlsx>")
    datas, como = ler_datas(sys.argv[1], subs)
    print(como)
    for s in sorted(subs - set(datas))[:20]:
        print("  sem data na 04:", s)
