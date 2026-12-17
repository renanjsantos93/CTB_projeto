r"""Atualiza a OLODUM_BASEDADOS e a base do painel sem ninguém precisar abrir o Excel.

Fica rodando em segundo plano (o Agendador de Tarefas inicia ao ligar o computador) e atualiza:
  - sempre que uma das planilhas da pasta 01-Base de dados for salva;
  - e, mesmo sem mudança, a cada INTERVALO_MINUTOS.

Cada atualização:
  1. abre a OLODUM_BASEDADOS escondida, faz o "Atualizar Tudo", salva e fecha;
  2. gera a base do painel (painel_sistema_pcp.py), a de pendências da 05-Planilha_pendencia
     (painel_pendencias.py), a de juntas do ControlTub (painel_juntas.py) e o Painel_OLODUM.html
     (gerar_painel_html.py);
  3. grava os dois na pasta compartilhada do OneDrive;
  4. confere se cada consulta da OLODUM atualizou e se a OLODUM e o painel estão iguais às bases
     (verificar_bases.py); o que não confere sai no log e na janela do botão.

Pasta compartilhada (o "Painel OLODUM" do OneDrive):
  Painel_OLODUM.html     o painel; abre em qualquer navegador
  Atualizar_Painel.bat   o botão: atualiza tudo na hora e abre o painel
  pcp_painel.json        a base, para trocar no painel do claude.ai se quiser
  sistema\              estes scripts (e, opcionalmente, um Python portátil em sistema\python)

Uso:
  python atualizar_olodum.py            fica observando (é o que o Agendador roda)
  python atualizar_olodum.py --uma-vez  atualiza uma vez e sai (é o que o Atualizar_Painel.bat roda)

Precisa de: pip install pywin32 openpyxl
"""
import datetime
import json
import logging
import os
import shutil
import sys
import tempfile
import time
from pathlib import Path

# Python portátil (embeddable) não põe a pasta do script no caminho de importação; garante que acha o vizinho.
AQUI = Path(__file__).resolve().parent
sys.path.insert(0, str(AQUI))
import gerar_painel_html  # noqa: E402
import painel_escopos  # noqa: E402
import painel_juntas  # noqa: E402
import painel_pendencias  # noqa: E402
import painel_sistema_pcp  # noqa: E402
import verificar_bases  # noqa: E402

# ---- Ajuste estes caminhos -------------------------------------------------------------
PASTA_OLODUM = Path(r"J:\PARNAIBA - UGNL 2\04. QAQC\09. Matriz de rastreabilidade\07.OLODUM")
PASTA_BASES = PASTA_OLODUM / "01-Base de dados"
PLANILHA_OLODUM = PASTA_OLODUM / "OLODUM_BASEDADOS_Rev1.xlsx"
# Situação Geral de Juntas do ControlTub (juntas previstas e liberadas por subsistema e pasta).
PLANILHA_JUNTAS = Path(r"J:\PARNAIBA - UGNL 2\04. QAQC\09. Matriz de rastreabilidade\08.CONTROLTUB\BASE\01.Situacao_Geral_de_Juntas.xlsx")
# Pasta compartilhada do painel: a que contém a pasta "sistema" destes scripts;
# fora dela, a pasta "Painel OLODUM" do OneDrive de quem roda.
if AQUI.name.lower() == "sistema":
    PASTA_PAINEL = AQUI.parent
else:
    PASTA_PAINEL = Path(os.environ.get("OneDriveCommercial", Path.home() / "OneDrive")) / "Painel OLODUM"
ARQUIVO_PAINEL = "pcp_painel.json"
ARQUIVO_PENDENCIAS = "pendencias_painel.json"
ARQUIVO_LISTA = "lista_pendencias_painel.json"
ARQUIVO_JUNTAS = "juntas_painel.json"
ARQUIVO_PROTOCOLOS = "protocolos_pendentes_painel.json"
ARQUIVO_ESCOPOS = "escopos_pastas_painel.json"
ARQUIVO_HTML = "Painel_OLODUM.html"
# Evita duas atualizações ao mesmo tempo (o botão de alguém e a rodada automática, por exemplo).
TRAVA = PASTA_PAINEL / "atualizando.lock"
TRAVA_VALIDA_MINUTOS = 20
# Problemas achados na última atualização (consulta que não atualizou, base diferente da OLODUM...).
PROBLEMAS = []

INTERVALO_MINUTOS = 30       # atualização periódica, mesmo sem arquivo novo
VERIFICAR_SEGUNDOS = 30      # de quanto em quanto tempo olha se algum arquivo foi salvo
ESPERA_ESTAVEL_SEGUNDOS = 60  # espera o arquivo parar de mudar antes de atualizar
# -----------------------------------------------------------------------------------------

LOG = AQUI / "atualizar_olodum.log"
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s %(levelname)s %(message)s",
    handlers=[logging.FileHandler(LOG, encoding="utf-8"), logging.StreamHandler()],
)


def retrato_bases():
    """Data de modificação de cada planilha da pasta de bases e da de juntas (sem arquivos temporários ~$)."""
    retrato = {}
    if PLANILHA_JUNTAS.exists():
        retrato[PLANILHA_JUNTAS.name] = PLANILHA_JUNTAS.stat().st_mtime
    for arq in PASTA_BASES.glob("*.xls*"):
        if not arq.name.startswith("~$"):
            retrato[arq.name] = arq.stat().st_mtime
    return retrato


def quem_esta_com_a_olodum():
    """Quem está com a OLODUM, pelo arquivo de trava ~$ que o Excel deixa ao lado da planilha
    (1º byte = tamanho do nome). Se a trava está em uso, um Excel a mantém aberta agora."""
    trava = PLANILHA_OLODUM.with_name("~$" + PLANILHA_OLODUM.name[2:])
    if not trava.exists():
        return "ninguém pela trava do Excel; confira se o arquivo não está marcado como somente leitura"
    try:
        dados = trava.read_bytes()
        nome = dados[1:1 + dados[0]].decode("latin-1").strip()
        return "%s (trava %s)" % (nome or "alguém", trava.name)
    except (OSError, IndexError):
        return "um Excel aberto agora (a trava %s está em uso); se não é ninguém da equipe, é um Excel " \
               "escondido: feche no Gerenciador de Tarefas" % trava.name


def fechar_excels_esquecidos():
    """Fecha os Excel invisíveis abertos por automação (como este script) que ficaram presos numa rodada
    anterior e seguram a OLODUM. Só pega os iniciados com /automation, nunca um Excel aberto por alguém."""
    import subprocess
    comando = ("Get-CimInstance Win32_Process -Filter \"Name='EXCEL.EXE'\" | "
               "Where-Object { $_.CommandLine -match '/automation' } | "
               "ForEach-Object { Stop-Process -Id $_.ProcessId -Force; $_.ProcessId }")
    try:
        saida = subprocess.run(["powershell", "-NoProfile", "-Command", comando], capture_output=True,
                               text=True, timeout=60, creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
        fechados = [linha for linha in saida.stdout.split() if linha.strip().isdigit()]
        if fechados:
            logging.info("Fechei %d Excel escondido(s) que tinha(m) ficado aberto(s): %s", len(fechados), ", ".join(fechados))
            time.sleep(3)  # tempo para o Windows soltar a trava da planilha
    except Exception:
        logging.warning("Não consegui conferir se há Excel escondido aberto", exc_info=True)


def encerrar_processo(pid):
    """Garante que o Excel desta rodada não fique vivo depois do Quit."""
    if not pid:
        return
    import subprocess
    time.sleep(2)
    subprocess.run(["taskkill", "/PID", str(pid), "/F"], capture_output=True,
                   creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))


def achar_olodum():
    """Confere se a OLODUM está no caminho de PLANILHA_OLODUM; se o arquivo mudou de nome (ex.: Rev2), usa a
    OLODUM_BASEDADOS mais recente da pasta 07.OLODUM. Sem nenhuma, explica o que há na pasta."""
    global PLANILHA_OLODUM
    try:
        if PLANILHA_OLODUM.exists():
            return PLANILHA_OLODUM
    except OSError:
        pass
    if not PASTA_OLODUM.exists():
        raise RuntimeError("não consigo acessar a pasta %s; confira se a unidade J: está conectada (abra a pasta "
                           "no Explorador de Arquivos) e clique de novo" % PASTA_OLODUM)
    achadas = [a for a in PASTA_OLODUM.glob("OLODUM_BASEDADOS*.xls*") if not a.name.startswith("~$")]
    if not achadas:
        nomes = sorted(a.name for a in PASTA_OLODUM.glob("*.xls*") if not a.name.startswith("~$"))
        raise RuntimeError("não achei a %s em %s. Planilhas na pasta: %s" % (
            PLANILHA_OLODUM.name, PASTA_OLODUM, ", ".join(nomes) or "nenhuma"))
    nova = max(achadas, key=lambda a: a.stat().st_mtime)
    logging.warning("A %s não está na pasta; usando %s", PLANILHA_OLODUM.name, nova.name)
    PLANILHA_OLODUM = nova
    return nova


def abrir_olodum(excel, tentativas=3, espera=15):
    """Abre a OLODUM para edição. Logo depois de fechar um Excel esquecido, a rede pode demorar a soltar o
    arquivo: tenta de novo algumas vezes antes de desistir."""
    for n in range(1, tentativas + 1):
        planilha = achar_olodum()
        logging.info("Abrindo a OLODUM (%s)...", planilha.name)
        try:
            return excel.Workbooks.Open(str(planilha), UpdateLinks=0, ReadOnly=False)
        except Exception as erro:  # pywintypes.com_error
            if n == tentativas:
                raise RuntimeError(
                    "o Excel não conseguiu abrir a %s depois de %d tentativas. Com a OLODUM: %s. Feche a "
                    "planilha onde estiver aberta (e, no Gerenciador de Tarefas, qualquer Excel parado) e clique "
                    "de novo. Erro do Excel: %s" % (planilha.name, tentativas, quem_esta_com_a_olodum(), erro)) from None
            logging.warning("O Excel não abriu a OLODUM (tentativa %d de %d); tento de novo em %d s",
                            n, tentativas, espera)
            time.sleep(espera)


def atualizar_excel():
    """Abre a OLODUM escondida, roda o Atualizar Tudo até o fim, salva e fecha."""
    import pythoncom
    import win32com.client

    fechar_excels_esquecidos()
    pythoncom.CoInitialize()
    excel = win32com.client.DispatchEx("Excel.Application")
    pid = None
    try:
        import win32process
        pid = win32process.GetWindowThreadProcessId(excel.Hwnd)[1]
    except Exception:
        pass
    excel.Visible = False
    excel.DisplayAlerts = False
    excel.AskToUpdateLinks = False
    try:
        livro = abrir_olodum(excel)
        if livro.ReadOnly:
            livro.Close(SaveChanges=False)
            raise RuntimeError("a OLODUM está aberta por %s; feche a planilha (ou o Excel escondido no "
                               "Gerenciador de Tarefas) e tente de novo" % quem_esta_com_a_olodum())
        # Sem atualização em segundo plano, o RefreshAll só termina quando todas as consultas acabam.
        for conexao in livro.Connections:
            try:
                conexao.OLEDBConnection.BackgroundQuery = False
            except Exception:
                pass
        logging.info("Atualizando as consultas da OLODUM (Atualizar Tudo)...")
        comeco = datetime.datetime.now() - datetime.timedelta(minutes=1)
        livro.RefreshAll()
        excel.CalculateUntilAsyncQueriesDone()
        excel.CalculateFull()
        conferir_consultas(livro, comeco)
        logging.info("Salvando a OLODUM...")
        livro.Save()
        livro.Close(SaveChanges=False)
    finally:
        try:
            excel.Quit()
        except Exception:
            pass
        del excel
        pythoncom.CoUninitialize()
        encerrar_processo(pid)


def conferir_consultas(livro, comeco):
    """Com os avisos do Excel desligados, uma consulta que falha no Atualizar Tudo não para nada: a tabela
    fica com os dados antigos. Aqui cada consulta diz quando foi atualizada pela última vez."""
    for conexao in livro.Connections:
        try:
            quando = conexao.OLEDBConnection.RefreshDate
        except Exception:
            continue
        try:
            # O Excel guarda a hora local sem fuso; o pywin32 marca como UTC. Tira o fuso e compara como local.
            quando = datetime.datetime(quando.year, quando.month, quando.day, quando.hour, quando.minute, quando.second)
        except Exception:
            logging.info("Consulta %s: atualizada em %s", conexao.Name, quando)
            continue
        if quando < comeco and "DATAPLANEJADA" in conexao.Name.upper().replace(" ", ""):
            # O painel lê as datas direto da 04-Dataplanejamento; essa consulta só alimenta o PROCV da OLODUM.
            logging.info("Aviso: a consulta %s da OLODUM não atualizou (última: %s); o painel não usa, lê as "
                         "datas direto da 04-Dataplanejamento", conexao.Name, quando.strftime("%d/%m/%Y %H:%M"))
        elif quando < comeco:
            PROBLEMAS.append("a consulta %s da OLODUM não atualizou (última atualização: %s)"
                             % (conexao.Name, quando.strftime("%d/%m/%Y %H:%M")))
            logging.warning("PROBLEMA: %s", PROBLEMAS[-1])
        else:
            logging.info("OK  consulta %s atualizada às %s", conexao.Name, quando.strftime("%H:%M:%S"))


def gravar(origem, destino):
    """Copia para um nome provisório e troca de uma vez, para o OneDrive nunca subir um arquivo pela metade."""
    provisorio = destino.with_name(destino.name + ".tmp")
    shutil.copyfile(origem, provisorio)
    os.replace(provisorio, destino)


def em_xlsx(planilha, pasta_tmp):
    """O openpyxl não lê o formato antigo .xls (Excel 97-2003). Nesse caso o Excel abre a planilha só para
    leitura e grava uma cópia .xlsx na pasta temporária; o arquivo original não é alterado."""
    planilha = Path(planilha)
    if planilha.suffix.lower() != ".xls":
        return planilha
    import pythoncom
    import win32com.client

    destino = Path(pasta_tmp) / (planilha.stem + ".xlsx")
    pythoncom.CoInitialize()
    excel = win32com.client.DispatchEx("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False
    try:
        livro = excel.Workbooks.Open(str(planilha), UpdateLinks=0, ReadOnly=True)
        livro.SaveAs(str(destino), FileFormat=51)  # 51 = .xlsx
        livro.Close(SaveChanges=False)
    finally:
        try:
            excel.Quit()
        except Exception:
            pass
        pythoncom.CoUninitialize()
    logging.info("%s está no formato antigo .xls; convertida para .xlsx só para a leitura", planilha.name)
    return destino


def planilha_de_pendencias():
    """A 05-Planilha_pendencia da pasta de bases (a mais recente, se houver mais de uma)."""
    achadas = [a for a in PASTA_BASES.glob("05-Planilha_pendencia*.xls*") if not a.name.startswith("~$")]
    return max(achadas, key=lambda a: a.stat().st_mtime) if achadas else None


def planilha_de_pastas():
    """A 06-Lista de Pastas_Milplan da pasta de bases (a mais recente, se houver mais de uma)."""
    achadas = [a for a in PASTA_BASES.glob("06-Lista*Pastas*.xls*") if not a.name.startswith("~$")]
    return max(achadas, key=lambda a: a.stat().st_mtime) if achadas else None


def planilha_de_datas():
    """A 04-Dataplanejamento da pasta de bases (a mais recente, se houver mais de uma)."""
    achadas = [a for a in PASTA_BASES.glob("04-*plan*.xls*") if not a.name.startswith("~$")]
    return max(achadas, key=lambda a: a.stat().st_mtime) if achadas else None


def publicar_dados():
    """Gera a base e o Painel_OLODUM.html a partir da OLODUM salva e grava na pasta compartilhada."""
    PASTA_PAINEL.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory() as tmp:
        base = Path(tmp) / ARQUIVO_PAINEL
        pend = Path(tmp) / ARQUIVO_PENDENCIAS
        lista = Path(tmp) / ARQUIVO_LISTA
        juntas = Path(tmp) / ARQUIVO_JUNTAS
        protocolos = Path(tmp) / ARQUIVO_PROTOCOLOS
        escopos = Path(tmp) / ARQUIVO_ESCOPOS
        html = Path(tmp) / ARQUIVO_HTML
        planilha_datas = planilha_de_datas()
        if not planilha_datas:
            PROBLEMAS.append("não achei a 04-Dataplanejamento em %s; a data planejada veio do PROCV da OLODUM"
                             % PASTA_BASES)
            logging.warning("PROBLEMA: " + PROBLEMAS[-1])
        painel_sistema_pcp.main(str(PLANILHA_OLODUM), str(base), str(protocolos),
                                str(em_xlsx(planilha_datas, tmp)) if planilha_datas else None)
        planilha_pend = planilha_de_pendencias()
        for arq in (planilha_datas, planilha_pend, PLANILHA_JUNTAS, planilha_de_pastas()):
            if arq and Path(arq).exists():
                logging.info("Lida direto pelo painel: %s (salva em %s)", Path(arq).name,
                             datetime.datetime.fromtimestamp(Path(arq).stat().st_mtime).strftime("%d/%m/%Y %H:%M"))
        if planilha_pend:
            painel_pendencias.main(str(em_xlsx(planilha_pend, tmp)), str(pend), str(base), str(lista))
        else:
            logging.warning("Sem a 05-Planilha_pendencia em %s; o painel sai sem pendências", PASTA_BASES)
            pend = lista = None
        if PLANILHA_JUNTAS.exists():
            painel_juntas.main(str(em_xlsx(PLANILHA_JUNTAS, tmp)), str(juntas))
        else:
            logging.warning("Sem a %s; o painel sai sem as juntas do ControlTub", PLANILHA_JUNTAS)
            juntas = None
        planilha_pastas = planilha_de_pastas()
        if planilha_pastas:
            painel_escopos.main(str(em_xlsx(planilha_pastas, tmp)), str(escopos))
        else:
            logging.warning("Sem a 06-Lista de Pastas_Milplan em %s; o painel sai sem o escopo das pastas", PASTA_BASES)
            escopos = None
        gerar_painel_html.gerar(base, html, pend, lista, juntas, protocolos, escopos)
        gravar(base, PASTA_PAINEL / ARQUIVO_PAINEL)
        gravar(protocolos, PASTA_PAINEL / ARQUIVO_PROTOCOLOS)
        if pend:
            gravar(pend, PASTA_PAINEL / ARQUIVO_PENDENCIAS)
            gravar(lista, PASTA_PAINEL / ARQUIVO_LISTA)
        if juntas:
            gravar(juntas, PASTA_PAINEL / ARQUIVO_JUNTAS)
        if escopos:
            gravar(escopos, PASTA_PAINEL / ARQUIVO_ESCOPOS)
        sem_data = Path(tmp) / painel_sistema_pcp.ARQUIVO_SEM_DATA
        if sem_data.exists():
            try:
                gravar(sem_data, PASTA_PAINEL / sem_data.name)
            except OSError:
                logging.warning("Não consegui gravar %s (aberto no Excel?)", sem_data.name)
            logging.info("Subsistemas que não pegaram a data da própria linha da 04: veja %s na pasta do painel",
                         sem_data.name)
        gravar(html, PASTA_PAINEL / ARQUIVO_HTML)
    return PASTA_PAINEL / ARQUIVO_HTML


def atualizado_em_local():
    """O "Atualizado em" que o painel acabou de ganhar, no horário deste computador."""
    try:
        with open(PASTA_PAINEL / ARQUIVO_PAINEL, encoding="utf-8") as f:
            iso = json.load(f)[0]["atualizado_em"]
        utc = datetime.datetime.fromisoformat(iso.rstrip("Z")).replace(tzinfo=datetime.timezone.utc)
        return utc.astimezone().strftime("%d/%m/%Y às %H:%M")
    except Exception:
        return "?"


def processo_vivo(pid):
    """True se o processo existe neste Windows (sem psutil: OpenProcess + GetExitCodeProcess)."""
    try:
        import ctypes
        kernel32 = ctypes.windll.kernel32
        h = kernel32.OpenProcess(0x1000, False, int(pid))  # PROCESS_QUERY_LIMITED_INFORMATION
        if not h:
            return False
        codigo = ctypes.c_ulong()
        kernel32.GetExitCodeProcess(h, ctypes.byref(codigo))
        kernel32.CloseHandle(h)
        return codigo.value == 259  # STILL_ACTIVE
    except Exception:
        return True  # sem conseguir conferir, considera vivo (a trava ainda expira pelo tempo)


def trava_abandonada():
    """A trava é deste computador e o processo que a criou já não existe (ex.: a tarefa foi reiniciada
    no meio de uma atualização e não chegou a soltar a trava)."""
    try:
        partes = TRAVA.read_text(encoding="utf-8").split()
        computador, pid = partes[1], partes[2]
    except (OSError, IndexError):
        return False
    return computador == os.environ.get("COMPUTERNAME", "?") and not processo_vivo(pid)


def quem_atualiza():
    """Quem está com a trava, em texto: usuário, computador e há quanto tempo (a trava guarda os quatro)."""
    try:
        usuario, computador, pid, inicio = TRAVA.read_text(encoding="utf-8").split()[:4]
        minutos = (datetime.datetime.now() - datetime.datetime.fromisoformat(inicio)).total_seconds() / 60
        quem = ("a atualização automática (ou outra janela) deste computador"
                if computador == os.environ.get("COMPUTERNAME", "?") else "%s no computador %s" % (usuario, computador))
        return "%s, começou há %.0f min (processo %s)" % (quem, minutos, pid)
    except (OSError, ValueError):
        return "não sei quem (trava %s)" % TRAVA


def pegar_trava():
    """True se ninguém mais está atualizando. Uma trava abandonada (processo morto neste computador) ou
    esquecida há mais de TRAVA_VALIDA_MINUTOS é ignorada."""
    try:
        if TRAVA.exists() and time.time() - TRAVA.stat().st_mtime < TRAVA_VALIDA_MINUTOS * 60:
            if not trava_abandonada():
                return False
            logging.info("A trava da atualização anterior ficou presa (processo encerrado); liberando")
        TRAVA.write_text("%s %s %d %s" % (os.environ.get("USERNAME", "?"), os.environ.get("COMPUTERNAME", "?"),
                                          os.getpid(), datetime.datetime.now().isoformat()), encoding="utf-8")
        return True
    except OSError:
        return True  # sem conseguir criar a trava, atualiza assim mesmo


def soltar_trava():
    try:
        TRAVA.unlink()
    except OSError:
        pass


def atualizar(motivo, esperar=False):
    """Uma atualização completa. Se outra já estiver rodando: a rodada automática pula; o botão
    (esperar=True) espera a outra terminar e depois atualiza de novo, para o painel aberto ser o novo."""
    if not pegar_trava():
        if not esperar:
            logging.info("Outra atualização já está rodando; pulando (%s)", motivo)
            return True
        logging.info("Outra atualização já está rodando: %s. Esperando ela terminar (até %d min)...",
                     quem_atualiza(), TRAVA_VALIDA_MINUTOS)
        limite = time.time() + TRAVA_VALIDA_MINUTOS * 60
        proximo_aviso = time.time() + 60
        while not pegar_trava():
            if time.time() > limite:
                logging.error("A outra atualização não terminou em %d min", TRAVA_VALIDA_MINUTOS)
                return False
            if time.time() >= proximo_aviso:
                logging.info("Ainda esperando: %s", quem_atualiza())
                proximo_aviso = time.time() + 60
            time.sleep(10)
    logging.info("Atualizando (%s) por %s", motivo, os.environ.get("USERNAME", "?"))
    inicio = time.time()
    PROBLEMAS.clear()
    try:
        atualizar_excel()
        destino = publicar_dados()
        logging.info("Conferindo a OLODUM e o painel contra as bases...")
        try:
            PROBLEMAS.extend(p for p in verificar_bases.verificar(PLANILHA_OLODUM, PASTA_PAINEL / ARQUIVO_PAINEL, log=logging.info)
                             if p not in PROBLEMAS)
        except Exception:
            logging.warning("Não consegui conferir as bases", exc_info=True)
        logging.info("Pronto em %.0f s: %s", time.time() - inicio, destino)
        logging.info("O painel mostra: Atualizado em %s", atualizado_em_local())
        if PROBLEMAS:
            logging.warning("ATENÇÃO: o painel foi gerado, mas %d ponto(s) não conferem com as bases:", len(PROBLEMAS))
            for p in PROBLEMAS:
                logging.warning("  - %s", p)
        else:
            logging.info("Conferência: a OLODUM e o painel estão iguais às bases.")
        return True
    except Exception:
        logging.exception("Falha ao atualizar")
        return False
    finally:
        soltar_trava()


def observar():
    logging.info("Observando %s (e atualizando a cada %d min)", PASTA_BASES, INTERVALO_MINUTOS)
    visto = retrato_bases()
    ultima = 0.0
    mudou_em = None
    while True:
        time.sleep(VERIFICAR_SEGUNDOS)
        try:
            agora = retrato_bases()
        except OSError:
            logging.warning("Sem acesso à pasta %s; tento de novo", PASTA_BASES)
            continue
        if agora != visto:
            visto = agora
            mudou_em = time.time()  # recomeça a espera enquanto o arquivo ainda está sendo salvo
            continue
        if mudou_em and time.time() - mudou_em >= ESPERA_ESTAVEL_SEGUNDOS:
            if atualizar("planilha salva na pasta de bases"):
                ultima = time.time()
            mudou_em = None
        elif time.time() - ultima >= INTERVALO_MINUTOS * 60:
            if atualizar("rodada de %s" % datetime.datetime.now().strftime("%H:%M")):
                ultima = time.time()
            else:
                ultima = time.time() - INTERVALO_MINUTOS * 60 + 5 * 60  # nova tentativa em 5 min


if __name__ == "__main__":
    if "--uma-vez" in sys.argv:
        ok = atualizar("botão Atualizar_Painel", esperar=True)
        # 2 = o painel saiu, mas a conferência achou base que não entrou (o botão mostra e espera).
        sys.exit(1 if not ok else 2 if PROBLEMAS else 0)
    observar()
