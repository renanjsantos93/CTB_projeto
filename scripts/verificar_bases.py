r"""Confere se a OLODUM e o painel ficaram iguais às bases da pasta 01-Base de dados.

Roda no fim de cada atualização (atualizar_olodum.py) e também sozinho:
  python verificar_bases.py [<OLODUM_BASEDADOS_Rev1.xlsx> [<pcp_painel.json>]]

O que confere:
  1. As consultas da OLODUM (Power Query): lê no próprio arquivo de onde cada uma busca os dados
     (ex.: 01-Base de dados\04-Dataplanejamento.xlsx, aba DATAPLANEJADA) e avisa se o arquivo não existe
     (nome trocado, extensão diferente, arquivo movido para "Obsoleto").
  2. Se a tabela da OLODUM tem as mesmas linhas da sua base (quantidade de linhas preenchidas).
     Diferença = a consulta não atualizou e a OLODUM ficou com os dados antigos. Na atualização só
     confere a DATAPLANEJADA (as outras são grandes e a leitura pela rede é lenta); rodando sozinho, todas.
  3. Se o painel ficou com data planejada (ela vem direto da 04-Dataplanejamento, painel_datas.py).
     A consulta DATAPLANEJADA da OLODUM só alimenta o PROCV da planilha: problema nela é só aviso.
Devolve a lista de problemas (vazia = tudo confere).
"""
import base64
import datetime
import io
import json
import re
import struct
import sys
import zipfile
from pathlib import Path

import openpyxl

# Consulta da OLODUM -> aba da OLODUM onde ela é carregada (quando o nome da aba não é o da consulta).
ABA_DA_CONSULTA = {"PCPHMWEB": "PCP_ATIVIDADE"}
CONSULTA_DATAS = "DATAPLANEJADA"


def consultas_da_olodum(planilha):
    """{consulta: (arquivo, aba, promove_cabecalho)} lidos do código Power Query salvo dentro da OLODUM."""
    with zipfile.ZipFile(planilha) as z:
        for nome in z.namelist():
            if not nome.startswith("customXml/item") or "Props" in nome:
                continue
            bruto = z.read(nome)
            texto = bruto.decode("utf-16") if bruto[:2] in (b"\xff\xfe", b"\xfe\xff") else bruto.decode("utf-8", "ignore")
            m = re.search(r"<DataMashup[^>]*>\s*([A-Za-z0-9+/=\s]+?)\s*</DataMashup>", texto)
            if not m:
                continue
            pacote = base64.b64decode(m.group(1))
            tamanho = struct.unpack("<I", pacote[4:8])[0]
            codigo = zipfile.ZipFile(io.BytesIO(pacote[8:8 + tamanho])).read("Formulas/Section1.m").decode("utf-8", "replace")
            consultas = {}
            for bloco in re.split(r"\n\s*shared\s+", codigo)[1:]:
                nome_c = re.match(r'(#"[^"]+"|[^\s=]+)', bloco).group(1).strip('#"')
                arq = re.search(r'File\.Contents\("([^"]+)"\)', bloco)
                aba = re.search(r'\{\[Item="([^"]+)",Kind="Sheet"\]\}', bloco)
                if arq:
                    consultas[nome_c] = (arq.group(1), aba.group(1) if aba else None, "PromoteHeaders" in bloco)
            return consultas
    return {}


def linhas_preenchidas(planilha, aba):
    wb = openpyxl.load_workbook(planilha, read_only=True, data_only=True)
    try:
        ws = wb[aba]
    except KeyError:
        return None
    n = sum(1 for r in ws.iter_rows(values_only=True) if any(v not in (None, "") for v in r))
    wb.close()
    return n



def verificar(planilha_olodum, painel_json=None, log=print, completo=False):
    problemas = []

    def aviso(msg):
        problemas.append(msg)
        log("PROBLEMA: " + msg)

    def aviso_consulta(nome, msg):
        # O painel lê as datas direto da 04-Dataplanejamento: a consulta DATAPLANEJADA só alimenta o PROCV
        # da OLODUM, então o problema dela é só um aviso.
        if nome == CONSULTA_DATAS:
            log("Aviso (não afeta o painel, que lê as datas direto da 04-Dataplanejamento): " + msg)
        else:
            aviso(msg)

    try:
        consultas = consultas_da_olodum(planilha_olodum)
    except Exception as e:  # noqa: BLE001
        aviso("não consegui ler as consultas da OLODUM (%s)" % e)
        consultas = {}
    for nome, (arquivo, aba, promove) in sorted(consultas.items()):
        caminho = Path(arquivo)
        if not caminho.exists():
            pasta, _, nome_arq = arquivo.rpartition("\\")
            aviso_consulta(nome, 'a consulta "%s" da OLODUM lê o arquivo "%s" (pasta %s), que não existe com esse nome; '
                  "a OLODUM fica com os dados antigos dessa consulta. Acerte o nome do arquivo ou a fonte da "
                  "consulta (Dados > Consultas e Conexões)" % (nome, nome_arq, pasta.rpartition("\\")[2] or pasta))
            continue
        quando = datetime.datetime.fromtimestamp(caminho.stat().st_mtime).strftime("%d/%m/%Y %H:%M")
        aba_olodum = ABA_DA_CONSULTA.get(nome, nome)
        # Contar as linhas das bases grandes (01, 02) pela rede leva minutos; na atualização, só a das datas.
        # Que cada consulta atualizou, o próprio Excel já conferiu (atualizar_olodum.conferir_consultas).
        if not completo and nome != CONSULTA_DATAS:
            log('OK  consulta "%s": %s existe (salva em %s)' % (nome, caminho.name, quando))
            continue
        try:
            n_base = linhas_preenchidas(caminho, aba)
            n_olodum = linhas_preenchidas(planilha_olodum, aba_olodum)
        except Exception as e:  # noqa: BLE001
            aviso('não consegui comparar a consulta "%s" com %s (%s)' % (nome, caminho.name, e))
            continue
        if n_base is None:
            abas = openpyxl.load_workbook(caminho, read_only=True).sheetnames
            aviso_consulta(nome, 'a consulta "%s" busca a aba "%s" em %s, mas a aba não existe lá (abas do arquivo: %s); '
                  "a OLODUM fica com os dados antigos dessa consulta" % (nome, aba, caminho.name, ", ".join(abas)))
            continue
        if n_olodum is None:
            log('Consulta "%s": %s (salvo em %s), %d linhas; aba "%s" não encontrada na OLODUM para comparar'
                % (nome, caminho.name, quando, n_base, aba_olodum))
            continue
        # Sem "promover cabeçalho", a OLODUM ganha uma linha de cabeçalho a mais (Column1, Column2...).
        esperado = n_base if promove else n_base + 1
        if n_olodum != esperado:
            aviso_consulta(nome, 'a aba "%s" da OLODUM tem %d linhas e a base %s (salva em %s) tem %d: a consulta "%s" não '
                  "atualizou" % (aba_olodum, n_olodum - 1, caminho.name, quando, esperado - 1, nome))
        else:
            log('OK  consulta "%s": %s (salva em %s), %d linhas iguais na OLODUM' % (nome, caminho.name, quando, n_olodum - 1))

    # Data planejada: o painel lê direto da 04-Dataplanejamento (painel_datas.py). Painel quase todo sem
    # data = a 04 não tem os subsistemas da OLODUM, ou não tem datas.
    if painel_json and Path(painel_json).exists():
        try:
            linhas_painel = json.loads(Path(painel_json).read_text(encoding="utf-8"))
            total = sum(r["previsto"] for r in linhas_painel)
            com_data = sum(r["previsto"] for r in linhas_painel if re.match(r"^\d{4}-\d{2}-\d{2}$", r["data_planejada"]))
            if total and com_data < total / 2:
                aviso("só %d de %d registros do painel têm data planejada: confira se a 04-Dataplanejamento tem "
                      "uma coluna com os códigos de subsistema e outra com as datas" % (com_data, total))
            elif total:
                log("OK  data planejada: %d de %d registros do painel com data" % (com_data, total))
        except Exception as e:  # noqa: BLE001
            aviso("não consegui conferir as datas do painel (%s)" % e)
    return problemas


if __name__ == "__main__":
    args = sys.argv[1:]
    if not args:
        sys.path.insert(0, str(Path(__file__).resolve().parent))
        import atualizar_olodum as ao
        args = [ao.PLANILHA_OLODUM, ao.PASTA_PAINEL / ao.ARQUIVO_PAINEL]
    sys.exit(1 if verificar(*args, completo=True) else 0)
