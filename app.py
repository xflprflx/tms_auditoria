#!/usr/bin/env python3
"""
Aprovação de etiquetas NF-e
Servidor local simples: Python + página HTML + SQLite.
O romaneio (Excel/PDF/logos/planilha) usa openpyxl, fpdf2 e Pillow (ver requirements.txt);
o restante do programa funciona só com a biblioteca padrão.

Uso:  python app.py   (ou Iniciar.bat, que instala as bibliotecas se faltarem)
Abre o navegador em http://127.0.0.1:8765/
"""
import configparser
import getpass
import io
import json
import os
import re
import secrets
import shutil
import socket
import sqlite3
import sys
import threading
import traceback
import unicodedata
import webbrowser
from urllib.parse import quote, unquote
import xml.etree.ElementTree as ET
from contextlib import contextmanager
from datetime import datetime, timedelta
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import parse_qs, urlparse

HOST, PORTA = "127.0.0.1", 8765
VERSAO = "2026.11.25-1"  # precisa ser igual à do index.html (avisa se só um dos arquivos foi trocado)

# Pasta do programa (funciona também empacotado com PyInstaller)
if getattr(sys, "frozen", False):
    PASTA_APP = Path(sys.executable).parent
    PASTA_RECURSOS = Path(getattr(sys, "_MEIPASS", PASTA_APP))
else:
    PASTA_APP = Path(__file__).resolve().parent
    PASTA_RECURSOS = PASTA_APP

# Banco de dados: um por computador, fora do OneDrive (o OneDrive cria cópias de conflito quando duas
# máquinas gravam o mesmo arquivo). O caminho de cada computador fica em bancos.ini, ao lado do programa
# (pode ficar no OneDrive: o programa só lê). Sem regra para o computador, usa o banco local padrão.
BANCO_ANTIGO = PASTA_APP / "etiquetas.db"   # versões anteriores: banco ao lado do programa
ARQ_BANCOS_INI = PASTA_APP / "bancos.ini"
if os.environ.get("LOCALAPPDATA"):
    BANCO_PADRAO = r"%LOCALAPPDATA%\EtiquetasNFe\etiquetas.db"
else:
    BANCO_PADRAO = "~/.local/share/etiquetas-nfe/etiquetas.db"
ARQ_BANCO = BANCO_ANTIGO  # definido em preparar_banco() ao iniciar o programa
INFO_BANCO = {}
ARQ_HTML = PASTA_RECURSOS / "index.html"
PASTA_REMOVIDAS_PADRAO = "_Removidas"  # subpasta criada dentro da origem
PASTA_SEM_IMPRESSAO_PADRAO = "_Aprovadas_sem_impressão"  # aprovadas de transportadora sem impressora (dentro da origem)
# grupos de transportadora que não são um CNPJ raiz
TRANSP_SEM = ""          # XML sem transportadora
TRANSP_CPF = "CPF"       # transportador pessoa física
TRANSP_LEGADO = "LEGADO"  # transportadora única das versões anteriores (nome/logo de Aparência), até ganhar o CNPJ raiz
RE_DATA = re.compile(r"^\d{4}-\d{2}-\d{2}$")  # nome das subpastas de removidas (AAAA-MM-DD)
RE_DELIVERY = re.compile(r"\bEntrega\s*[:\-nº°.]*\s*(\d{5,})", re.IGNORECASE)  # no campo infCpl do XML


class ErroApp(Exception):
    """Erro com mensagem para mostrar ao usuário."""


class Arquivo:
    """Resposta binária (imagem, PDF, Excel) em vez de JSON."""

    def __init__(self, corpo, tipo, nome=None):
        self.corpo, self.tipo, self.nome = corpo, tipo, nome


# --------------------------------------------------------------------------
# Banco de dados
# --------------------------------------------------------------------------
class ErroBanco(Exception):
    """Problema na configuração do banco: o programa não abre (mensagem na janela)."""


def nome_computador():
    return (os.environ.get("COMPUTERNAME") or socket.gethostname() or "").strip()


def _expandir(caminho):
    return Path(os.path.expanduser(os.path.expandvars(caminho.strip().strip('"'))))


def regra_do_banco():
    """Lê bancos.ini e devolve a regra deste computador:
    {"caminho": Path, "regra": texto, "filiais": [...], "erro": texto}.
    Formato (seção = nome do computador; [padrao] vale para os demais):
        [padrao]
        banco = %LOCALAPPDATA%\\EtiquetasNFe\\etiquetas.db
        [BR16W005]
        filial = 4404 - POA
        banco = C:\\EtiquetasNFe\\etiquetas.db"""
    pc = nome_computador()
    info = {"computador": pc, "caminho": _expandir(BANCO_PADRAO), "regra": "padrão do programa",
            "filiais": [], "erro": "", "ini": str(ARQ_BANCOS_INI)}
    if not ARQ_BANCOS_INI.is_file():
        return info
    ini = configparser.ConfigParser(interpolation=None)  # sem interpolação: % e \ ficam como escritos
    try:
        ini.read(ARQ_BANCOS_INI, encoding="utf-8-sig")
    except (configparser.Error, UnicodeDecodeError) as e:
        info["erro"] = " ".join(str(e).split())
        return info
    secoes = {nome.strip().lower(): nome for nome in ini.sections()}
    if "padrao" in secoes and ini[secoes["padrao"]].get("banco", "").strip():
        info.update(caminho=_expandir(ini[secoes["padrao"]]["banco"]), regra="[padrao] do bancos.ini")
    if pc.lower() in secoes:
        sec = ini[secoes[pc.lower()]]
        if sec.get("banco", "").strip():
            info.update(caminho=_expandir(sec["banco"]), regra=f"[{pc}] do bancos.ini")
        info["filiais"] = [f.strip() for f in sec.get("filial", "").split(";") if f.strip()]
    return info


def _no_onedrive(caminho):
    """O caminho está numa pasta sincronizada (OneDrive/SharePoint) ou ao lado do programa?"""
    texto = str(caminho).lower()
    raizes = [os.environ.get(v) for v in ("OneDrive", "OneDriveCommercial", "OneDriveConsumer")]
    if any(r and texto.startswith(r.lower()) for r in raizes) or "onedrive" in texto or "sharepoint" in texto:
        return True
    try:
        return Path(caminho).resolve().parent == PASTA_APP.resolve()
    except OSError:
        return False


def preparar_banco():
    """Define o banco deste computador. Na primeira vez (arquivo ainda não existe), copia o banco
    das versões anteriores (o que fica ao lado do programa), se houver, para começar com os mesmos dados."""
    global ARQ_BANCO, INFO_BANCO
    info = regra_do_banco()
    if info["erro"]:
        # com o bancos.ini quebrado não dá para saber qual é o banco deste computador: abrir outro
        # (o padrão) faria a pessoa trabalhar num banco errado sem perceber
        raise ErroBanco(f"O arquivo {ARQ_BANCOS_INI} tem um erro e o programa não sabe qual banco usar "
                        f"neste computador ({info['computador']}).\nCorrija o arquivo (veja bancos.exemplo.ini) "
                        f"e abra o programa de novo.\nDetalhe: {info['erro']}")
    destino = info["caminho"]
    info["copiado_de"] = ""
    try:
        destino.parent.mkdir(parents=True, exist_ok=True)
    except OSError as e:
        raise ErroBanco(f"Não foi possível criar a pasta do banco {destino.parent}: {e}")
    if not destino.exists() and BANCO_ANTIGO.is_file() and BANCO_ANTIGO.resolve() != destino.resolve():
        try:
            # backup do SQLite (cópia consistente mesmo se outro computador estiver gravando)
            origem = sqlite3.connect(BANCO_ANTIGO.resolve().as_uri() + "?mode=ro", uri=True)
            copia = sqlite3.connect(destino)
            with copia:
                origem.backup(copia)
            origem.close()
            copia.close()
        except sqlite3.Error:
            shutil.copy2(BANCO_ANTIGO, destino)
        info["copiado_de"] = str(BANCO_ANTIGO)
    info["caminho"] = str(destino)
    info["aviso_onedrive"] = _no_onedrive(destino)
    ARQ_BANCO, INFO_BANCO = destino, info
    return info


@contextmanager
def banco():
    con = sqlite3.connect(ARQ_BANCO)
    con.row_factory = sqlite3.Row
    try:
        yield con
        con.commit()
    finally:
        con.close()


def iniciar_banco():
    with banco() as con:
        con.executescript(
            """
            CREATE TABLE IF NOT EXISTS config (
                chave TEXT PRIMARY KEY,
                valor TEXT
            );
            CREATE TABLE IF NOT EXISTS filial (
                nome      TEXT PRIMARY KEY,   -- nome da subpasta dentro da pasta pai da filial
                origem    TEXT,               -- pasta das notas pendentes, definida pelo usuário (vazio = fora da lista)
                pasta_pai TEXT,               -- pasta pai da filial, definida pelo usuário
                destino   TEXT,               -- pasta para onde vão as notas aprovadas
                removidas TEXT,               -- opcional; vazio = <origem>/_Removidas
                sem_impressao TEXT            -- opcional; vazio = <origem>/_Aprovadas_sem_impressão
            );
            -- transportadoras, pelo CNPJ raiz (8 primeiros dígitos); criadas sozinhas a partir dos XMLs
            CREATE TABLE IF NOT EXISTS transportadora (
                raiz      TEXT PRIMARY KEY,
                nome      TEXT,
                logo      BLOB,               -- logo do romaneio desta transportadora
                criado_em TEXT
            );
            -- por filial: a transportadora disponibiliza impressora? (aprovadas vão para o destino) e qual destino
            CREATE TABLE IF NOT EXISTS filial_transportadora (
                filial         TEXT NOT NULL,
                transportadora TEXT NOT NULL,     -- raiz, 'CPF' ou '' (sem transportadora)
                imprimir       INTEGER DEFAULT 0, -- 0 = vai para _Aprovadas_sem_impressão
                destino        TEXT,              -- vazio = destino da filial
                PRIMARY KEY (filial, transportadora)
            );
            CREATE TABLE IF NOT EXISTS motivo (
                id        INTEGER PRIMARY KEY AUTOINCREMENT,
                descricao TEXT NOT NULL UNIQUE COLLATE NOCASE
            );
            CREATE TABLE IF NOT EXISTS log (
                id         INTEGER PRIMARY KEY AUTOINCREMENT,
                data_hora  TEXT,
                usuario    TEXT,
                filial     TEXT,
                acao       TEXT,
                arquivo    TEXT,
                numero_nf  TEXT,
                motivo     TEXT,
                resultado  TEXT
            );
            CREATE TABLE IF NOT EXISTS romaneio (
                id             INTEGER PRIMARY KEY AUTOINCREMENT,
                filial         TEXT,
                data           TEXT,      -- AAAA-MM-DD (data impressa no romaneio)
                transportadora TEXT,
                criado_em      TEXT,
                atualizado_em  TEXT,
                usuario        TEXT
            );
            CREATE TABLE IF NOT EXISTS romaneio_item (
                id           INTEGER PRIMARY KEY AUTOINCREMENT,
                romaneio_id  INTEGER NOT NULL,
                ordem        INTEGER,
                nf           TEXT,
                serie        TEXT,
                chave        TEXT,
                delivery     TEXT,
                volumes      INTEGER,
                volumes_auto INTEGER,   -- valor lido do XML (para saber se foi editado)
                obs          TEXT
            );
            CREATE INDEX IF NOT EXISTS ix_item_romaneio ON romaneio_item (romaneio_id);
            -- agrupamento de CT-e: notas do mesmo emitente, mesma data de emissão, mesmo destinatário
            -- e mesmo endereço de entrega formam um único CT-e (recalculado a cada gravação do romaneio)
            CREATE TABLE IF NOT EXISTS romaneio_grupo (
                id           INTEGER PRIMARY KEY AUTOINCREMENT,
                romaneio_id  INTEGER NOT NULL,
                numero       INTEGER,   -- 1, 2, 3... na ordem do romaneio
                chave        TEXT,      -- emitente|data|destinatário|rua|número|município|CEP
                emit_doc     TEXT,
                data_romaneio TEXT,     -- data do romaneio (é a data que vale para o CT-e)
                data_emissao TEXT,      -- datas de emissão das notas do grupo (só informativo)
                dest_doc     TEXT,
                dest_nome    TEXT,
                endereco     TEXT,
                cidade       TEXT,
                uf           TEXT,
                qtd_notas    INTEGER,
                volumes      INTEGER,
                notas        TEXT,      -- números das NFs do grupo, separados por vírgula
                cte          TEXT       -- número do CT-e emitido (preenchido pelo usuário)
            );
            CREATE INDEX IF NOT EXISTS ix_grupo_romaneio ON romaneio_grupo (romaneio_id);
            CREATE TABLE IF NOT EXISTS cidade_bloqueada (
                id      INTEGER PRIMARY KEY AUTOINCREMENT,
                filial  TEXT NOT NULL,
                cmun    TEXT NOT NULL,     -- código IBGE do município (cMun do XML, 7 dígitos)
                nome    TEXT,
                uf      TEXT,
                transportadora TEXT NOT NULL DEFAULT '',  -- '' = nenhuma transportadora atende (global da filial)
                UNIQUE (filial, transportadora, cmun)
            );
            CREATE TABLE IF NOT EXISTS frete_tabela (
                id             INTEGER PRIMARY KEY AUTOINCREMENT,
                nome           TEXT,
                transportadora TEXT,
                emit_cnpj      TEXT,    -- CNPJ emitente das NFs (só números)
                origem_uf      TEXT,
                vig_inicio     TEXT,    -- AAAA-MM-DD
                vig_fim        TEXT,    -- vazio = sem fim
                regras         TEXT,    -- destinos, listas de cidades, taxas e ICMS (JSON, ver frete.py)
                atualizado_em  TEXT
            );
            CREATE TABLE IF NOT EXISTS logo (
                id     INTEGER PRIMARY KEY AUTOINCREMENT,
                tipo   TEXT,              -- empresa | transportadora | parceiro
                nome   TEXT,
                dados  BLOB
            );
            """
        )
        # motivos iniciais, só na primeira execução
        if not con.execute("SELECT 1 FROM config WHERE chave = 'motivos_iniciais'").fetchone():
            con.executemany(
                "INSERT OR IGNORE INTO motivo (descricao) VALUES (?)",
                [("Pedido cancelado",), ("Nota emitida com erro",), ("Cliente vai retirar",)],
            )
            con.execute("INSERT INTO config (chave, valor) VALUES ('motivos_iniciais', '1')")
        # coluna com o motivo sem a observação, usada no dashboard (bancos de versões anteriores)
        # colunas acrescentadas em versões posteriores (bancos antigos são atualizados aqui)
        novas = {
            "filial": [("pasta_pai", "TEXT"), ("origem", "TEXT"), ("sem_impressao", "TEXT")],
            "log": [("motivo_base", "TEXT"), ("volumes", "INTEGER"), ("serie", "TEXT"), ("delivery", "TEXT"),
                    ("grupo", "TEXT"), ("transportadora", "TEXT")],
            "romaneio": [("transp", "TEXT")],  # transportadora do romaneio (raiz / CPF / '' / LEGADO)
            "romaneio_item": [("grupo_num", "INTEGER"), ("grupo_chave", "TEXT"), ("emit_doc", "TEXT"),
                              ("data_emissao", "TEXT"), ("dest_doc", "TEXT"), ("dest_nome", "TEXT"),
                              ("endereco", "TEXT"), ("cidade", "TEXT"), ("uf", "TEXT"),
                              ("cmun", "TEXT"), ("peso", "REAL"), ("valor_nf", "REAL")],
            # frete_tabela: vários CNPJs da empresa (NF) e da transportadora (CT-e); inverso = frete de entrada
            "frete_tabela": [("cnpjs_nf", "TEXT"), ("cnpjs_cte", "TEXT"), ("inverso", "INTEGER"), ("fluxo", "TEXT")],
            "romaneio_grupo": [("data_romaneio", "TEXT"), ("cmun", "TEXT"), ("peso", "REAL"), ("valor_nf", "REAL"),
                               # frete calculado para o CT-e (ver frete.py)
                               ("frete_status", "TEXT"), ("frete_msg", "TEXT"), ("frete_tabela_id", "INTEGER"),
                               ("frete_tabela", "TEXT"), ("frete_destino", "TEXT"), ("frete_sem_icms", "REAL"),
                               ("icms_modo", "TEXT"), ("icms_aliquota", "REAL"), ("icms_valor", "REAL"),
                               ("frete_total", "REAL"), ("frete_detalhe", "TEXT"), ("frete_ajustes", "TEXT")],
        }
        for tabela, cols in novas.items():
            existentes = [c["name"] for c in con.execute(f"PRAGMA table_info({tabela})")]
            for coluna, tipo in cols:
                if coluna not in existentes:
                    con.execute(f"ALTER TABLE {tabela} ADD COLUMN {coluna} {tipo}")
        con.execute("CREATE INDEX IF NOT EXISTS ix_log_data ON log (data_hora)")
        migrar_transportadoras(con)
        # tabelas antigas tinham um só CNPJ emitente: vira a lista
        for t in con.execute("SELECT id, emit_cnpj FROM frete_tabela WHERE cnpjs_nf IS NULL").fetchall():
            con.execute("UPDATE frete_tabela SET cnpjs_nf = ?, cnpjs_cte = '[]', inverso = 0 WHERE id = ?",
                        (json.dumps([t["emit_cnpj"]] if t["emit_cnpj"] else []), t["id"]))
        # fluxo: emitente / destinatario / ambos (antes era só a flag "inverso")
        con.execute("UPDATE frete_tabela SET fluxo = CASE WHEN inverso = 1 THEN 'destinatario' ELSE 'emitente' END "
                    "WHERE fluxo IS NULL OR fluxo = ''")
        import auditoria
        auditoria.criar_tabelas(con)
    migrar_pasta_pai_global()
    with banco() as con:
        # uma vez só: versões anteriores calculavam a origem (pasta pai + subpasta com o nome da
        # filial) ou não guardavam a pasta pai. Agora os 4 campos são do usuário.
        if not con.execute("SELECT 1 FROM config WHERE chave = 'migracao_pastas_filial'").fetchone():
            for l in con.execute("SELECT nome, pasta_pai, origem FROM filial").fetchall():
                if l["pasta_pai"] and not l["origem"]:
                    con.execute("UPDATE filial SET origem = ? WHERE nome = ?",
                                (str(Path(l["pasta_pai"]) / l["nome"]), l["nome"]))
                elif l["origem"] and not l["pasta_pai"]:
                    con.execute("UPDATE filial SET pasta_pai = ? WHERE nome = ?",
                                (str(Path(l["origem"]).parent), l["nome"]))
            con.execute("INSERT INTO config (chave, valor) VALUES ('migracao_pastas_filial', '1')")


def migrar_transportadoras(con):
    """Bancos de versões com uma transportadora só."""
    # cidades não atendidas: passam a ter transportadora ('' = global da filial). O UNIQUE muda,
    # então a tabela é recriada.
    cols = [c["name"] for c in con.execute("PRAGMA table_info(cidade_bloqueada)")]
    if "transportadora" not in cols:
        con.executescript("""
            ALTER TABLE cidade_bloqueada RENAME TO cidade_bloqueada_antiga;
            CREATE TABLE cidade_bloqueada (
                id      INTEGER PRIMARY KEY AUTOINCREMENT,
                filial  TEXT NOT NULL,
                cmun    TEXT NOT NULL,
                nome    TEXT,
                uf      TEXT,
                transportadora TEXT NOT NULL DEFAULT '',
                UNIQUE (filial, transportadora, cmun)
            );
            INSERT INTO cidade_bloqueada (id, filial, cmun, nome, uf, transportadora)
                SELECT id, filial, cmun, nome, uf, '' FROM cidade_bloqueada_antiga;
            DROP TABLE cidade_bloqueada_antiga;
        """)
    if con.execute("SELECT 1 FROM config WHERE chave = 'migracao_transportadoras'").fetchone():
        return
    # a transportadora única (nome e logo de Aparência) vira um cadastro provisório, sem CNPJ raiz;
    # o usuário informa a raiz no cadastro de transportadoras e ela é juntada à transportadora certa
    nome = (con.execute("SELECT valor FROM config WHERE chave = 'romaneio_transportadora'").fetchone() or [""])[0]
    logo = con.execute("SELECT dados FROM logo WHERE tipo = 'transportadora' ORDER BY id DESC").fetchone()
    tem_romaneio = con.execute("SELECT 1 FROM romaneio LIMIT 1").fetchone()
    if nome or logo or tem_romaneio:
        con.execute("INSERT OR IGNORE INTO transportadora (raiz, nome, logo, criado_em) VALUES (?, ?, ?, ?)",
                    (TRANSP_LEGADO, nome or "Transportadora atual", logo["dados"] if logo else None,
                     datetime.now().strftime("%Y-%m-%d %H:%M:%S")))
        con.execute("UPDATE romaneio SET transp = ? WHERE transp IS NULL", (TRANSP_LEGADO,))
    con.execute("DELETE FROM logo WHERE tipo = 'transportadora'")
    # tabela de frete: CNPJs da transportadora (emitente do CT-e) passam a ser só a raiz
    for t in con.execute("SELECT id, cnpjs_cte FROM frete_tabela").fetchall():
        try:
            lista = json.loads(t["cnpjs_cte"] or "[]")
        except ValueError:
            lista = []
        raizes = list(dict.fromkeys(r for r in (raiz_cnpj(c) for c in lista) if r))
        con.execute("UPDATE frete_tabela SET cnpjs_cte = ? WHERE id = ?", (json.dumps(raizes), t["id"]))
    con.execute("INSERT INTO config (chave, valor) VALUES ('migracao_transportadoras', '1')")


def raiz_cnpj(valor):
    """CNPJ raiz (8 primeiros dígitos) de um CNPJ completo ou de uma raiz já informada; '' se não for CNPJ."""
    d = re.sub(r"\D", "", str(valor or ""))
    return d[:8] if len(d) in (8, 14) else ""


def migrar_pasta_pai_global():
    """Versões anteriores tinham uma pasta pai única (config) e cada subpasta era uma filial.
    Agora cada filial tem a sua pasta de origem: cada subpasta da pasta antiga vira a origem da
    filial de mesmo nome. Só apaga a configuração antiga se a pasta estiver acessível (unidade de
    rede fora do ar não pode fazer as filiais sumirem)."""
    antiga = ler_config("pasta_pai")
    if not antiga:
        return
    pai = Path(antiga)
    try:
        subpastas = [p for p in pai.iterdir() if p.is_dir() and not p.name.startswith((".", "_"))]
    except OSError:
        return  # tenta de novo na próxima vez que o programa abrir
    with banco() as con:
        for p in subpastas:
            con.execute("INSERT INTO filial (nome, origem, pasta_pai) VALUES (?, ?, ?) ON CONFLICT(nome) DO UPDATE "
                        "SET origem = excluded.origem, pasta_pai = excluded.pasta_pai "
                        "WHERE COALESCE(filial.origem, '') = ''",
                        (p.name, str(p), str(pai)))
        con.execute("DELETE FROM config WHERE chave = 'pasta_pai'")


DIAS_HISTORICO_PADRAO = 90


def dias_historico():
    valor = ler_config("dias_historico")
    try:
        return int(valor) if valor != "" else DIAS_HISTORICO_PADRAO
    except ValueError:
        return DIAS_HISTORICO_PADRAO


def limpar_historico_antigo():
    """Apaga do banco o histórico e os romaneios mais antigos que o prazo configurado
    (0 = guardar tudo). Devolve (registros de histórico, romaneios) apagados."""
    dias = dias_historico()
    if dias <= 0:
        return 0, 0
    limite = (datetime.now() - timedelta(days=dias)).strftime("%Y-%m-%d %H:%M:%S")
    with banco() as con:
        apagados = con.execute("DELETE FROM log WHERE data_hora < ?", (limite,)).rowcount
        romaneios = con.execute("DELETE FROM romaneio WHERE criado_em < ?", (limite,)).rowcount
        con.execute("DELETE FROM romaneio_item WHERE romaneio_id NOT IN (SELECT id FROM romaneio)")
        con.execute("DELETE FROM romaneio_grupo WHERE romaneio_id NOT IN (SELECT id FROM romaneio)")
    if apagados or romaneios:
        con = sqlite3.connect(ARQ_BANCO)
        con.execute("VACUUM")  # devolve o espaço em disco
        con.close()
    return apagados, romaneios


def ler_config(chave):
    with banco() as con:
        linha = con.execute("SELECT valor FROM config WHERE chave = ?", (chave,)).fetchone()
    return linha["valor"] if linha else ""


def gravar_config(chave, valor):
    with banco() as con:
        con.execute(
            "INSERT INTO config (chave, valor) VALUES (?, ?) "
            "ON CONFLICT(chave) DO UPDATE SET valor = excluded.valor",
            (chave, valor),
        )


def caminho_deste_usuario(valor):
    """O banco é compartilhado (o programa pode ficar no OneDrive) e as pastas ficam no perfil de
    quem salvou: C:\\Users\\<outra pessoa>\\OneDrive... Se esse caminho não existe aqui, mas o
    equivalente na pasta do usuário atual existe, usa o equivalente."""
    if not valor or Path(valor).exists():
        return valor or ""
    m = re.match(r"^[A-Za-z]:[\\/]Users[\\/][^\\/]+[\\/](.+)$", valor, re.IGNORECASE)
    if m:
        alternativo = Path.home().joinpath(*re.split(r"[\\/]", m.group(1)))
        if alternativo.exists():
            return str(alternativo)
    return valor


def dados_filial(nome):
    """Pastas da filial. Ficam no banco, uma configuração por filial: mudar as pastas de uma filial
    não mexe nas outras."""
    with banco() as con:
        linha = con.execute("SELECT nome, pasta_pai, origem, destino, removidas, sem_impressao FROM filial "
                            "WHERE nome = ?", (nome,)).fetchone()
    dados = dict(linha) if linha else {"nome": nome, "pasta_pai": "", "origem": "", "destino": "", "removidas": "",
                                       "sem_impressao": ""}
    for campo in ("pasta_pai", "origem", "destino", "removidas", "sem_impressao"):
        dados[campo] = caminho_deste_usuario(dados.get(campo) or "")
    return dados


# --------------------------------------------------------------------------
# Pastas
# --------------------------------------------------------------------------
def nome_filial(valor):
    nome = " ".join(str(valor or "").split())
    if not nome:
        raise ErroApp("Informe o nome da filial.")
    if len(nome) > 60:
        raise ErroApp("Nome da filial muito longo (máximo 60 caracteres).")
    return nome


def pasta_origem(filial):
    """Pasta das notas pendentes da filial (definida pelo usuário em cada filial)."""
    valor = dados_filial(filial).get("origem")
    if not valor:
        raise ErroApp(f"Defina a pasta de origem da filial {filial}.")
    pasta = Path(valor)
    if not pasta.is_dir():
        raise ErroApp(f"Pasta de origem da filial {filial} não encontrada: {pasta}")
    return pasta


def validar_origem(con, nome, valor):
    """Confere a pasta de origem: precisa existir e não pode ser a de outra filial
    (as mesmas notas apareceriam em duas filiais)."""
    origem = validar_pasta((valor or "").strip(), "Pasta de origem")
    if not origem:
        raise ErroApp("Informe a pasta de origem da filial.")
    for l in con.execute("SELECT nome, origem FROM filial WHERE COALESCE(origem, '') <> '' AND nome <> ?", (nome,)):
        try:
            mesma = Path(caminho_deste_usuario(l["origem"])).resolve() == Path(origem).resolve()
        except OSError:
            mesma = False
        if mesma:
            raise ErroApp(f"Esta pasta já é a origem da filial {l['nome']}.")
    return origem


def arquivos_xml(pasta):
    return [p for p in pasta.iterdir() if p.is_file() and p.suffix.lower() == ".xml"]


def pasta_removidas(filial, origem, criar=False):
    """Pasta base de removidas da filial (as notas ficam em subpastas AAAA-MM-DD)."""
    personalizada = dados_filial(filial).get("removidas")
    if personalizada:
        pasta = Path(personalizada)
        if not pasta.is_dir():
            raise ErroApp(f"Pasta de removidas não encontrada: {pasta}")
        return pasta
    pasta = origem / PASTA_REMOVIDAS_PADRAO
    if criar:
        pasta.mkdir(exist_ok=True)
    return pasta


def pasta_sem_impressao(filial, origem, criar=False):
    """Pasta das aprovadas de transportadora sem impressora (personalizada ou <origem>/_Aprovadas_sem_impressão).
    Criada quando não existe."""
    personalizada = dados_filial(filial).get("sem_impressao")
    pasta = Path(personalizada) if personalizada else origem / PASTA_SEM_IMPRESSAO_PADRAO
    if criar:
        try:
            pasta.mkdir(parents=True, exist_ok=True)
        except OSError as e:
            raise ErroApp(f"Não foi possível criar a pasta {pasta}: {e}")
    return pasta


def arquivos_removidos(base):
    """Lista (subpasta_data, arquivo) das notas removidas. Arquivos soltos na base
    (versão anterior do programa) aparecem com data vazia."""
    if not base.is_dir():
        return []
    itens = [("", p) for p in arquivos_xml(base)]
    for sub in base.iterdir():
        if sub.is_dir() and RE_DATA.match(sub.name):
            itens += [(sub.name, p) for p in arquivos_xml(sub)]
    return itens


def caminho_removido(base, relativo):
    """Valida um caminho relativo vindo da tela ('AAAA-MM-DD/arquivo.xml' ou 'arquivo.xml')."""
    if not isinstance(relativo, str):
        raise ErroApp("Caminho inválido.")
    partes = relativo.replace("\\", "/").split("/")
    nome = partes[-1]
    if (len(partes) > 2 or not nome.lower().endswith(".xml") or Path(nome).name != nome
            or (len(partes) == 2 and not RE_DATA.match(partes[0]))):
        raise ErroApp(f"Caminho inválido: {relativo}")
    return base.joinpath(*partes)


def validar_pasta(caminho, descricao):
    if not caminho:
        return ""
    pasta = Path(caminho)
    if not pasta.is_dir():
        raise ErroApp(f"{descricao} não encontrada: {pasta}")
    return str(pasta)


# --------------------------------------------------------------------------
# Leitura da NF-e
# --------------------------------------------------------------------------
def ler_nota(arquivo):
    nota = {"arquivo": arquivo.name, "chave": arquivo.stem}
    try:
        raiz = ET.parse(arquivo).getroot()
    except (ET.ParseError, OSError) as e:
        nota["erro"] = f"XML inválido: {e}"
        return nota

    # remove o namespace das tags para simplificar as buscas
    for el in raiz.iter():
        if isinstance(el.tag, str) and "}" in el.tag:
            el.tag = el.tag.split("}", 1)[1]

    inf = raiz.find(".//infNFe")
    if inf is None:
        nota["erro"] = "O arquivo não é uma NF-e."
        return nota

    def texto(caminho):
        el = inf.find(caminho)
        return el.text.strip() if el is not None and el.text else ""

    # delivery vem nas informações complementares: "Entrega 8798796697 ..."
    achado = RE_DELIVERY.search(texto("infAdic/infCpl"))
    delivery = achado.group(1) if achado else ""

    volumes = 0
    for q in inf.findall("transp/vol/qVol"):
        try:
            volumes += int(float(q.text))
        except (TypeError, ValueError):
            pass

    nota.update(
        chave=(inf.get("Id") or "").replace("NFe", "") or arquivo.stem,
        numero=texto("ide/nNF"),
        serie=texto("ide/serie"),
        emissao=texto("ide/dhEmi") or texto("ide/dEmi"),
        destinatario=texto("dest/xNome"),
        cidade=texto("dest/enderDest/xMun"),
        cmun=texto("dest/enderDest/cMun"),
        uf=texto("dest/enderDest/UF"),
        valor=texto("total/ICMSTot/vNF"),
        volumes=volumes or "",
        delivery=delivery,
        natureza=texto("ide/natOp"),
    )
    # devolução: natureza da operação com "devolução" ou finalidade da NF-e = 4 (devolução de mercadoria)
    nat = unicodedata.normalize("NFKD", nota["natureza"]).encode("ascii", "ignore").decode().upper()
    nota["devolucao"] = "DEVOLU" in nat or texto("ide/finNFe") == "4"
    # transportadora (grupo transp/transporta): CNPJ vira a raiz; CPF e "sem transportadora" são grupos à parte
    cnpj_t, cpf_t = texto("transp/transporta/CNPJ"), texto("transp/transporta/CPF")
    nota["transp_doc"] = cnpj_t or cpf_t
    nota["transp_nome"] = texto("transp/transporta/xNome")
    nota["mod_frete"] = texto("transp/modFrete")
    nota["transp"] = raiz_cnpj(cnpj_t) or (TRANSP_CPF if cpf_t else TRANSP_SEM)
    nota["grupo"] = dados_grupo_cte(inf, texto, nota)
    return nota


def _normalizar(s):
    """Para comparar endereços: sem acento, maiúsculas, só letras e números."""
    s = unicodedata.normalize("NFKD", s or "").encode("ascii", "ignore").decode()
    return re.sub(r"[^A-Z0-9]", "", s.upper())


def dados_grupo_cte(inf, texto, nota):
    """Dados que definem um CT-e: mesmo emitente, mesmo destinatário e mesmo endereço de entrega,
    dentro do mesmo romaneio (a data que vale é a do romaneio, não a de emissão da nota). O endereço de entrega é o grupo <entrega> do XML, quando existe;
    senão, o endereço do destinatário. Complemento e bairro aparecem mas não separam grupos
    (variam na digitação); rua, número, município e CEP separam."""
    emit = texto("emit/CNPJ") or texto("emit/CPF")
    dest_doc = texto("dest/CNPJ") or texto("dest/CPF") or texto("dest/idEstrangeiro")
    dest_nome = texto("dest/xNome")
    base = "entrega" if inf.find("entrega") is not None else "dest/enderDest"
    end = {campo: texto(f"{base}/{campo}") for campo in ("xLgr", "nro", "xCpl", "xBairro", "cMun", "xMun", "UF", "CEP")}
    if base == "entrega":
        dest_nome = texto("entrega/xNome") or dest_nome
    data = (nota.get("emissao") or "")[:10]
    endereco = f"{end['xLgr']}, {end['nro']}".strip(", ")
    if end["xCpl"]:
        endereco += f" – {end['xCpl']}"
    if end["xBairro"]:
        endereco += f" – {end['xBairro']}"
    chave = "|".join([
        re.sub(r"\D", "", emit), re.sub(r"\W", "", dest_doc) or _normalizar(dest_nome),
        _normalizar(end["xLgr"]), _normalizar(end["nro"]), end["cMun"], re.sub(r"\D", "", end["CEP"]),
    ])
    peso = 0.0
    for v in inf.findall("transp/vol/pesoB"):
        try:
            peso += float(v.text)
        except (TypeError, ValueError):
            pass
    try:
        valor_nf = float(texto("total/ICMSTot/vNF") or 0)
    except ValueError:
        valor_nf = 0.0
    return {"chave": chave, "emit_doc": emit, "data_emissao": data,
            "dh_emissao": nota.get("emissao") or "",  # data e hora (dhEmi), só para mostrar na tela
            "dest_doc": dest_doc, "dest_nome": dest_nome,
            "cmun": end["cMun"], "peso": round(peso, 3), "valor_nf": round(valor_nf, 2),
            "endereco": endereco, "cidade": end["xMun"], "uf": end["UF"],
            "entrega_diferente": base == "entrega"}


def chave_ordem(nota):
    try:
        return (0, int(nota.get("numero") or 0))
    except ValueError:
        return (1, nota.get("arquivo", ""))


# --------------------------------------------------------------------------
# Ações
# --------------------------------------------------------------------------
def cidades_bloqueadas(filial):
    """{(transportadora, cMun)} das cidades não atendidas nesta filial. transportadora '' = global
    (nenhuma atende; ex.: frete municipal feito por motoboy)."""
    with banco() as con:
        return {(l["transportadora"] or "", l["cmun"])
                for l in con.execute("SELECT cmun, transportadora FROM cidade_bloqueada WHERE filial = ?", (filial,))}


def marcar_bloqueio(nota, bloqueadas):
    cmun = nota.get("cmun")
    global_ = bool(cmun) and ("", cmun) in bloqueadas
    da_transp = bool(cmun) and bool(nota.get("transp")) and (nota["transp"], cmun) in bloqueadas
    nota["bloqueada"] = global_ or da_transp
    nota["bloqueio"] = "global" if global_ else ("transportadora" if da_transp else "")
    return nota


def listar_filiais(_):
    """Filiais cadastradas (com pasta de origem). Uma filial com a pasta fora do ar aparece com o
    erro, sem impedir as outras de abrir."""
    with banco() as con:
        nomes = [l["nome"] for l in con.execute(
            "SELECT nome FROM filial WHERE COALESCE(origem, '') <> '' ORDER BY nome COLLATE NOCASE")]
    # bancos.ini pode dizer quais filiais este computador opera (as demais ficam fora da lista)
    restrito = [f.lower() for f in INFO_BANCO.get("filiais", [])]
    ocultas = 0
    if restrito:
        ocultas = len(nomes)
        nomes = [n for n in nomes if n.lower() in restrito]
        ocultas -= len(nomes)
    filiais = []
    for nome in nomes:
        f = dados_filial(nome)
        f["pendentes"], f["bloqueadas"], f["erro"] = 0, [], ""
        try:
            xmls = arquivos_xml(pasta_origem(nome))
        except (ErroApp, OSError) as e:
            f["erro"] = str(e)
            filiais.append(f)
            continue
        f["pendentes"] = len(xmls)
        # só lê os XMLs se a filial tem cidades bloqueadas cadastradas
        bloqueadas = cidades_bloqueadas(nome)
        f["bloqueadas"] = [a.name for a in xmls if bloqueadas and marcar_bloqueio(ler_nota(a), bloqueadas)["bloqueada"]]
        filiais.append(f)
    return {"filiais": filiais, "restrito_a": INFO_BANCO.get("filiais", []), "ocultas": ocultas,
            "computador": INFO_BANCO.get("computador", ""), "banco": str(ARQ_BANCO),
            "banco_no_onedrive": bool(INFO_BANCO.get("aviso_onedrive"))}


def validar_pastas_filial(con, nome, dados):
    """Os 4 campos de pasta da filial, todos definidos pelo usuário. Origem é obrigatória;
    pasta pai, destino e removidas são opcionais, mas precisam existir quando informados."""
    pasta_pai = validar_pasta((dados.get("pasta_pai") or "").strip(), "Pasta pai")
    origem = validar_origem(con, nome, dados.get("origem"))
    destino = validar_pasta((dados.get("destino") or "").strip(), "Pasta de destino")
    removidas = validar_pasta((dados.get("removidas") or "").strip(), "Pasta de removidas")
    if destino and Path(destino).resolve() == Path(origem).resolve():
        raise ErroApp("A pasta de destino não pode ser a própria pasta de origem.")
    sem_impressao = validar_pasta((dados.get("sem_impressao") or "").strip(), "Pasta de aprovadas sem impressão")
    if sem_impressao and Path(sem_impressao).resolve() == Path(origem).resolve():
        raise ErroApp("A pasta de aprovadas sem impressão não pode ser a própria pasta de origem.")
    # a limpeza apaga os XMLs da pasta, então removidas e sem impressão não podem ser compartilhadas
    for campo, valor, rotulo in (("removidas", removidas, "removidas"), ("sem_impressao", sem_impressao,
                                                                         "aprovadas sem impressão")):
        if valor:
            outra = con.execute(f"SELECT nome FROM filial WHERE {campo} = ? AND nome <> ?", (valor, nome)).fetchone()
            if outra:
                raise ErroApp(f"A pasta de {rotulo} já é usada pela filial {outra['nome']}. Use uma pasta exclusiva.")
    return pasta_pai, origem, destino, removidas, sem_impressao


def incluir_filial(dados):
    """Cadastra uma filial com o nome e as pastas informados pelo usuário. O nome identifica a
    filial no histórico e nos romaneios, por isso não pode repetir."""
    nome = nome_filial(dados.get("nome") or Path(str(dados.get("origem") or "").strip().rstrip("\\/")).name)
    with banco() as con:
        atual = con.execute("SELECT nome, origem FROM filial WHERE nome = ? COLLATE NOCASE", (nome,)).fetchone()
        if atual and atual["origem"]:
            raise ErroApp(f"Já existe a filial {atual['nome']}.")
        if atual:
            nome = atual["nome"]  # filial retirada antes: volta com o histórico dela
        pastas = validar_pastas_filial(con, nome, dados)
        con.execute("INSERT INTO filial (nome, pasta_pai, origem, destino, removidas, sem_impressao) "
                    "VALUES (?, ?, ?, ?, ?, ?) "
                    "ON CONFLICT(nome) DO UPDATE SET pasta_pai = excluded.pasta_pai, origem = excluded.origem, "
                    "destino = excluded.destino, removidas = excluded.removidas, "
                    "sem_impressao = excluded.sem_impressao", (nome, *pastas))
    return {"nome": nome}


def retirar_filial(dados):
    """Tira a filial da lista (não mexe em arquivos; histórico, romaneios e as outras pastas ficam)."""
    nome = dados.get("nome", "")
    with banco() as con:
        con.execute("UPDATE filial SET origem = NULL WHERE nome = ?", (nome,))
    return {"ok": True}


def listar_notas(params):
    nome = params.get("filial", "")
    origem = pasta_origem(nome)
    filial = dados_filial(nome)
    filial["origem"] = str(origem)
    filial["removidas_efetiva"] = filial.get("removidas") or str(origem / PASTA_REMOVIDAS_PADRAO)
    filial["sem_impressao_efetiva"] = str(pasta_sem_impressao(nome, origem))
    bloqueadas = cidades_bloqueadas(nome)
    notas = sorted((marcar_bloqueio(ler_nota(a), bloqueadas) for a in arquivos_xml(origem)), key=chave_ordem)
    registrar_transportadoras(notas)
    try:
        qtd_removidas = len(arquivos_removidos(pasta_removidas(nome, origem)))
    except ErroApp:
        qtd_removidas = 0
    sem_imp = Path(filial["sem_impressao_efetiva"])
    qtd_sem_impressao = len(arquivos_xml(sem_imp)) if sem_imp.is_dir() else 0
    # grupos (acordeões): uma transportadora por grupo, com a configuração desta filial
    cfg, nomes = config_transportadoras(nome), nomes_transportadoras()
    chaves = sorted({n.get("transp", TRANSP_SEM) for n in notas if "erro" not in n},
                    key=lambda k: (k in NOMES_GRUPO, k == TRANSP_SEM, nome_transportadora(k, nomes).lower()))
    grupos = [{"chave": k, "nome": nome_transportadora(k, nomes), "raiz": k if k not in NOMES_GRUPO else "",
               "imprimir": cfg.get(k, {}).get("imprimir", False), "destino": cfg.get(k, {}).get("destino", "")}
              for k in chaves]
    return {"filial": filial, "notas": notas, "grupos": grupos, "qtd_removidas": qtd_removidas,
            "qtd_sem_impressao": qtd_sem_impressao, "lido_em": datetime.now().strftime("%H:%M:%S")}


def listar_removidas(params):
    nome = params.get("filial", "")
    origem = pasta_origem(nome)
    base = pasta_removidas(nome, origem)
    # último motivo registrado para cada arquivo removido
    with banco() as con:
        motivos = {
            l["arquivo"]: (l["motivo"], l["usuario"])
            for l in con.execute(
                "SELECT arquivo, motivo, usuario FROM log "
                "WHERE filial = ? AND acao = 'REMOVIDA' AND resultado = 'OK' ORDER BY id",
                (nome,),
            )
        }
    notas = []
    for data, arq in arquivos_removidos(base):
        nota = ler_nota(arq)
        nota["data_remocao"] = data
        nota["caminho"] = f"{data}/{arq.name}" if data else arq.name
        nota["motivo"], nota["removida_por"] = motivos.get(arq.name, ("", ""))
        notas.append(nota)
    notas.sort(key=lambda n: (n["data_remocao"] or "0000"), reverse=True)
    return {"pasta": str(base), "notas": notas}


def salvar_filial(dados):
    nome = dados.get("nome", "")
    if not dados_filial(nome).get("origem"):
        raise ErroApp("Filial inválida.")
    with banco() as con:
        pastas = validar_pastas_filial(con, nome, dados)
        con.execute("UPDATE filial SET pasta_pai = ?, origem = ?, destino = ?, removidas = ?, sem_impressao = ? "
                    "WHERE nome = ?", (*pastas, nome))
    return {"ok": True}


def salvar_config(dados):
    try:
        dias = int(dados.get("dias_historico", DIAS_HISTORICO_PADRAO))
    except (TypeError, ValueError):
        raise ErroApp("Dias de histórico deve ser um número inteiro.")
    if not 0 <= dias <= 3650:
        raise ErroApp("Dias de histórico deve ficar entre 0 (guardar tudo) e 3650.")
    gravar_config("dias_historico", str(dias))
    return {"ok": True}


def obter_config(_):
    return {"dias_historico": dias_historico(), "banco": {k: v for k, v in INFO_BANCO.items()} or
            {"caminho": str(ARQ_BANCO), "regra": "", "computador": nome_computador(), "filiais": [], "erro": "",
             "copiado_de": "", "aviso_onedrive": False, "ini": str(ARQ_BANCOS_INI)}}


def registrar(con, filial, acao, arquivo, numero, motivo, resultado, motivo_base=None, volumes=None, serie=None,
              delivery=None, grupo=None, transportadora=None):
    con.execute(
        "INSERT INTO log (data_hora, usuario, filial, acao, arquivo, numero_nf, motivo, resultado, motivo_base, "
        "volumes, serie, delivery, grupo, transportadora) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)",
        (datetime.now().strftime("%Y-%m-%d %H:%M:%S"), getpass.getuser(), filial, acao, arquivo, numero,
         motivo, resultado, motivo_base, volumes, serie, delivery,
         json.dumps(grupo, ensure_ascii=False) if grupo else None, transportadora),
    )


def processar(filial, origem, destino, arquivos, acao, motivo, motivo_base=None):
    """Copia cada arquivo para o destino e só então apaga da origem.
    Copiar + apagar (em vez de mover) faz o SharePoint/OneDrive registrar
    um arquivo novo no destino, o que dispara o fluxo de envio.
    destino: uma pasta, ou um dicionário {arquivo: (pasta, motivo)} quando cada nota tem o seu."""
    if not isinstance(arquivos, list) or not arquivos:
        raise ErroApp("Nenhuma nota selecionada.")
    if not isinstance(destino, dict) and destino.resolve() == origem.resolve():
        raise ErroApp("A pasta de destino não pode ser a própria pasta de origem.")

    ok, ignorados, erros = [], [], []
    with banco() as con:
        for nome in arquivos:
            if not isinstance(nome, str) or Path(nome).name != nome or not nome.lower().endswith(".xml"):
                erros.append(f"{nome}: nome de arquivo inválido")
                continue
            origem_arq = origem / nome
            if not origem_arq.is_file():
                ignorados.append(nome)  # outro usuário já tratou esta nota
                continue
            nota = ler_nota(origem_arq)
            pasta, motivo_nota = destino.get(nome, (None, motivo)) if isinstance(destino, dict) else (destino, motivo)
            if pasta is None:
                ignorados.append(nome)  # chegou depois da conferência das pastas: fica para a próxima
                continue
            try:
                shutil.copy2(origem_arq, pasta / nome)
                origem_arq.unlink()
                resultado = "OK"
                ok.append(nome)
            except OSError as e:
                resultado = f"ERRO: {e}"
                erros.append(f"{nome}: {e}")
            # volumes, série e delivery ficam guardados para o romaneio (o XML sai da pasta)
            registrar(con, filial, acao, nome, nota.get("numero", ""), motivo_nota, resultado, motivo_base,
                      volumes=nota.get("volumes") or 0, serie=nota.get("serie", ""),
                      delivery=nota.get("delivery", ""), grupo=nota.get("grupo"),
                      transportadora=nota.get("transp", TRANSP_SEM))
    return {"ok": ok, "ignorados": ignorados, "erros": erros}


MOTIVO_SEM_IMPRESSAO = "Sem impressão"


def aprovar(dados):
    """Cada nota vai para o destino da sua transportadora quando, nesta filial, ela está marcada
    'Ao aprovar mandar para pasta destino'; senão vai para a pasta de aprovadas sem impressão.
    As pastas são conferidas antes de mover qualquer nota."""
    nome = dados.get("filial", "")
    origem = pasta_origem(nome)
    arquivos = dados.get("arquivos")
    if not isinstance(arquivos, list) or not arquivos:
        raise ErroApp("Nenhuma nota selecionada.")
    filial, cfg, nomes = dados_filial(nome), config_transportadoras(nome), nomes_transportadoras()
    destinos, sem_impressao = {}, None
    for arq in arquivos:
        if not isinstance(arq, str) or Path(arq).name != arq or not (origem / arq).is_file():
            continue  # inválido ou já tratado: processar() registra
        transp = ler_nota(origem / arq).get("transp", TRANSP_SEM)
        c = cfg.get(transp, {})
        if c.get("imprimir"):
            txt = c.get("destino") or filial.get("destino")
            rotulo = nome_transportadora(transp, nomes)
            if not txt:
                raise ErroApp(f"Defina a pasta de destino de {rotulo} (ou a da filial) antes de aprovar.")
            pasta = Path(txt)
            if not pasta.is_dir():
                raise ErroApp(f"Pasta de destino de {rotulo} não encontrada: {pasta}")
            if pasta.resolve() == origem.resolve():
                raise ErroApp("A pasta de destino não pode ser a própria pasta de origem.")
            destinos[arq] = (pasta, "")
        else:
            sem_impressao = sem_impressao or pasta_sem_impressao(nome, origem, criar=True)
            destinos[arq] = (sem_impressao, MOTIVO_SEM_IMPRESSAO)
    r = processar(nome, origem, destinos, arquivos, "APROVADA", "")
    r["sem_impressao"] = sum(1 for a in r["ok"] if destinos.get(a, (None, ""))[1] == MOTIVO_SEM_IMPRESSAO)
    return r


def limpar_sem_impressao(dados):
    """Apaga os XMLs da pasta de aprovadas sem impressão da filial (os dados para o romaneio
    já ficaram guardados na aprovação). Só mexe em arquivos .xml soltos na pasta."""
    nome = dados.get("filial", "")
    pasta = pasta_sem_impressao(nome, pasta_origem(nome))
    apagados, erros = 0, []
    for arq in (arquivos_xml(pasta) if pasta.is_dir() else []):
        try:
            arq.unlink()
            apagados += 1
        except OSError as e:
            erros.append(f"{arq.name}: {e}")
    with banco() as con:
        registrar(con, nome, "LIMPEZA", "", "", f"{apagados} nota(s) apagada(s) de aprovadas sem impressão",
                  "OK" if not erros else f"ERRO em {len(erros)} arquivo(s)")
    return {"apagados": apagados, "erros": erros}


def remover(dados):
    nome = dados.get("filial", "")
    with banco() as con:
        linha = con.execute("SELECT descricao FROM motivo WHERE id = ?", (dados.get("motivo_id"),)).fetchone()
    if not linha:
        raise ErroApp("Selecione o motivo da remoção.")
    motivo_base = motivo = linha["descricao"]
    observacao = (dados.get("observacao") or "").strip()
    if observacao:
        motivo = f"{motivo} – {observacao}"
    origem = pasta_origem(nome)
    destino = pasta_removidas(nome, origem, criar=True) / datetime.now().strftime("%Y-%m-%d")
    destino.mkdir(exist_ok=True)
    return processar(nome, origem, destino, dados.get("arquivos"), "REMOVIDA", motivo, motivo_base)


def restaurar(dados):
    """Devolve notas removidas para a pasta da filial (volta para pendentes)."""
    nome = dados.get("filial", "")
    caminhos = dados.get("caminhos")
    if not isinstance(caminhos, list) or not caminhos:
        raise ErroApp("Nenhuma nota selecionada.")
    origem = pasta_origem(nome)
    base = pasta_removidas(nome, origem)
    ok, ignorados, erros = [], [], []
    with banco() as con:
        for rel in caminhos:
            try:
                arq = caminho_removido(base, rel)
            except ErroApp as e:
                erros.append(str(e))
                continue
            if not arq.is_file():
                ignorados.append(rel)  # já restaurada ou apagada por outro usuário
                continue
            alvo = origem / arq.name
            if alvo.exists():
                erros.append(f"{arq.name}: já existe uma nota com esse nome nas pendentes")
                continue
            numero = ler_nota(arq).get("numero", "")
            try:
                shutil.copy2(arq, alvo)
                arq.unlink()
                if arq.parent != base and not any(arq.parent.iterdir()):
                    arq.parent.rmdir()  # remove a subpasta da data se ficou vazia
                ok.append(rel)
                resultado = "OK"
            except OSError as e:
                erros.append(f"{arq.name}: {e}")
                resultado = f"ERRO: {e}"
            registrar(con, nome, "RESTAURADA", arq.name, numero, "", resultado)
    return {"ok": ok, "ignorados": ignorados, "erros": erros}


def limpar_removidas(dados):
    """Apaga definitivamente todas as notas da pasta Removidas da filial.
    Só mexe em arquivos .xml soltos na base e em subpastas AAAA-MM-DD."""
    nome = dados.get("filial", "")
    origem = pasta_origem(nome)
    base = pasta_removidas(nome, origem)
    apagados, erros = 0, []
    for _, arq in arquivos_removidos(base):
        try:
            arq.unlink()
            apagados += 1
        except OSError as e:
            erros.append(f"{arq.name}: {e}")
    if base.is_dir():
        for sub in base.iterdir():
            if sub.is_dir() and RE_DATA.match(sub.name) and not any(sub.iterdir()):
                sub.rmdir()
    with banco() as con:
        registrar(con, nome, "LIMPEZA", "", "", f"{apagados} nota(s) apagada(s) de Removidas",
                  "OK" if not erros else f"ERRO em {len(erros)} arquivo(s)")
    return {"apagados": apagados, "erros": erros}


# --------------------------------------------------------------------------
# Cadastro de motivos de cancelamento
# --------------------------------------------------------------------------
def listar_motivos(_):
    with banco() as con:
        linhas = con.execute("SELECT id, descricao FROM motivo ORDER BY descricao COLLATE NOCASE").fetchall()
    return {"motivos": [dict(l) for l in linhas]}


def _descricao(dados):
    descricao = " ".join((dados.get("descricao") or "").split())
    if not descricao:
        raise ErroApp("Informe a descrição do motivo.")
    if len(descricao) > 100:
        raise ErroApp("A descrição pode ter no máximo 100 caracteres.")
    return descricao


def incluir_motivo(dados):
    descricao = _descricao(dados)
    try:
        with banco() as con:
            con.execute("INSERT INTO motivo (descricao) VALUES (?)", (descricao,))
    except sqlite3.IntegrityError:
        raise ErroApp(f'O motivo "{descricao}" já existe.')
    return {"ok": True}


def editar_motivo(dados):
    descricao = _descricao(dados)
    try:
        with banco() as con:
            cur = con.execute("UPDATE motivo SET descricao = ? WHERE id = ?", (descricao, dados.get("id")))
            if cur.rowcount == 0:
                raise ErroApp("Motivo não encontrado.")
    except sqlite3.IntegrityError:
        raise ErroApp(f'O motivo "{descricao}" já existe.')
    return {"ok": True}


def excluir_motivo(dados):
    # o histórico guarda o texto do motivo, então excluir não altera registros antigos
    with banco() as con:
        cur = con.execute("DELETE FROM motivo WHERE id = ?", (dados.get("id"),))
        if cur.rowcount == 0:
            raise ErroApp("Motivo não encontrado.")
    return {"ok": True}


# --------------------------------------------------------------------------
# Cidades não atendidas pela transportadora (por filial)
# --------------------------------------------------------------------------
def listar_cidades(params):
    filial = params.get("filial", "")
    nomes = nomes_transportadoras()
    with banco() as con:
        linhas = con.execute("SELECT id, cmun, nome, uf, transportadora FROM cidade_bloqueada WHERE filial = ? "
                             "ORDER BY transportadora, uf, nome COLLATE NOCASE", (filial,)).fetchall()
    cidades = [dict(l, transportadora_nome=nome_transportadora(l["transportadora"], nomes) if l["transportadora"]
                    else "Todas (global)") for l in linhas]
    return {"cidades": cidades}


def incluir_cidade(dados):
    filial = dados.get("filial", "")
    pasta_origem(filial)  # valida a filial
    cmun = re.sub(r"\D", "", str(dados.get("cmun") or ""))
    if len(cmun) != 7:
        raise ErroApp("O código do município (cMun) tem 7 dígitos. Ex.: 4314902 = Porto Alegre/RS.")
    nome = " ".join(str(dados.get("nome") or "").split())[:80]
    uf = str(dados.get("uf") or "").strip().upper()[:2]
    transp = str(dados.get("transportadora") or "")
    if transp and transp not in nomes_transportadoras():
        raise ErroApp("Transportadora inválida.")
    try:
        with banco() as con:
            con.execute("INSERT INTO cidade_bloqueada (filial, cmun, nome, uf, transportadora) VALUES (?, ?, ?, ?, ?)",
                        (filial, cmun, nome, uf, transp))
    except sqlite3.IntegrityError:
        raise ErroApp(f"O município {cmun} já está na lista " + ("desta transportadora." if transp else "global desta filial."))
    return {"ok": True}


# --------------------------------------------------------------------------
# Transportadoras (cadastro pelo CNPJ raiz) e configuração por filial
# --------------------------------------------------------------------------
NOMES_GRUPO = {TRANSP_SEM: "Sem transportadora", TRANSP_CPF: "Transportador pessoa física (CPF)"}


def nomes_transportadoras():
    """{raiz: nome} do cadastro (inclui o cadastro provisório LEGADO, se existir)."""
    with banco() as con:
        return {l["raiz"]: l["nome"] or l["raiz"] for l in con.execute("SELECT raiz, nome FROM transportadora")}


def nome_transportadora(chave, nomes=None):
    if chave in NOMES_GRUPO:
        return NOMES_GRUPO[chave]
    nomes = nomes if nomes is not None else nomes_transportadoras()
    return nomes.get(chave) or chave


def registrar_transportadoras(notas):
    """Cria no cadastro as transportadoras (CNPJ raiz) que aparecerem nos XMLs, com o nome do XML."""
    novas = {n["transp"]: n.get("transp_nome") or n["transp"] for n in notas
             if n.get("transp") and n["transp"] not in NOMES_GRUPO and n["transp"] != TRANSP_LEGADO}
    if not novas:
        return
    agora = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    with banco() as con:
        con.executemany("INSERT OR IGNORE INTO transportadora (raiz, nome, criado_em) VALUES (?, ?, ?)",
                        [(r, nome, agora) for r, nome in novas.items()])


def config_transportadoras(filial):
    """{transportadora: {"imprimir": bool, "destino": str}} desta filial."""
    with banco() as con:
        return {l["transportadora"]: {"imprimir": bool(l["imprimir"]), "destino": caminho_deste_usuario(l["destino"] or "")}
                for l in con.execute("SELECT transportadora, imprimir, destino FROM filial_transportadora WHERE filial = ?",
                                     (filial,))}


def salvar_filial_transportadora(dados):
    """Flag 'Ao aprovar mandar para pasta destino' e destino da transportadora nesta filial."""
    filial = dados.get("filial", "")
    if not dados_filial(filial).get("origem"):
        raise ErroApp("Filial inválida.")
    transp = str(dados.get("transportadora") or "")
    destino = validar_pasta((dados.get("destino") or "").strip(), "Pasta de destino")
    with banco() as con:
        con.execute("INSERT INTO filial_transportadora (filial, transportadora, imprimir, destino) VALUES (?, ?, ?, ?) "
                    "ON CONFLICT(filial, transportadora) DO UPDATE SET imprimir = excluded.imprimir, "
                    "destino = excluded.destino", (filial, transp, 1 if dados.get("imprimir") else 0, destino))
    return {"ok": True}


def listar_transportadoras(_):
    with banco() as con:
        linhas = con.execute(
            """SELECT t.raiz, t.nome, t.logo IS NOT NULL AS tem_logo, t.criado_em,
                      (SELECT COUNT(*) FROM romaneio r WHERE r.transp = t.raiz) AS romaneios
               FROM transportadora t ORDER BY t.raiz = 'LEGADO' DESC, t.nome COLLATE NOCASE""").fetchall()
    return {"transportadoras": [dict(l, legado=l["raiz"] == TRANSP_LEGADO) for l in linhas]}


def _trocar_chave_transportadora(con, de, para):
    """Junta tudo que estava na transportadora 'de' (ex.: LEGADO) na 'para' (CNPJ raiz)."""
    con.execute("UPDATE romaneio SET transp = ? WHERE transp = ?", (para, de))
    con.execute("UPDATE log SET transportadora = ? WHERE transportadora = ?", (para, de))
    con.execute("UPDATE OR IGNORE filial_transportadora SET transportadora = ? WHERE transportadora = ?", (para, de))
    con.execute("DELETE FROM filial_transportadora WHERE transportadora = ?", (de,))
    con.execute("UPDATE OR IGNORE cidade_bloqueada SET transportadora = ? WHERE transportadora = ?", (para, de))
    con.execute("DELETE FROM cidade_bloqueada WHERE transportadora = ?", (de,))
    antiga = con.execute("SELECT nome, logo FROM transportadora WHERE raiz = ?", (de,)).fetchone()
    existe = con.execute("SELECT nome, logo FROM transportadora WHERE raiz = ?", (para,)).fetchone()
    if existe:
        # o nome e o logo escolhidos pelo usuário (Aparência) valem mais que os lidos do XML
        if antiga and antiga["logo"] is not None and existe["logo"] is None:
            con.execute("UPDATE transportadora SET logo = ? WHERE raiz = ?", (antiga["logo"], para))
        if antiga and antiga["nome"]:
            con.execute("UPDATE transportadora SET nome = ? WHERE raiz = ?", (antiga["nome"], para))
        con.execute("DELETE FROM transportadora WHERE raiz = ?", (de,))
    else:
        con.execute("UPDATE transportadora SET raiz = ? WHERE raiz = ?", (para, de))


def salvar_transportadora(dados):
    raiz = str(dados.get("raiz") or "")
    nome = " ".join(str(dados.get("nome") or "").split())[:60]
    with banco() as con:
        if not con.execute("SELECT 1 FROM transportadora WHERE raiz = ?", (raiz,)).fetchone():
            raise ErroApp("Transportadora não encontrada.")
        if nome:
            con.execute("UPDATE transportadora SET nome = ? WHERE raiz = ?", (nome, raiz))
        if raiz == TRANSP_LEGADO and dados.get("nova_raiz"):
            nova = raiz_cnpj(dados["nova_raiz"])
            if not nova:
                raise ErroApp("Informe o CNPJ (14 dígitos) ou a raiz (8 primeiros dígitos) da transportadora.")
            _trocar_chave_transportadora(con, raiz, nova)
    return {"ok": True}


def enviar_logo_transportadora(params, corpo):
    raiz = params.get("raiz", "")
    with banco() as con:
        if not con.execute("SELECT 1 FROM transportadora WHERE raiz = ?", (raiz,)).fetchone():
            raise ErroApp("Transportadora não encontrada.")
        con.execute("UPDATE transportadora SET logo = ? WHERE raiz = ?", (_imagem_png(corpo), raiz))
    return {"ok": True}


def excluir_logo_transportadora(dados):
    with banco() as con:
        con.execute("UPDATE transportadora SET logo = NULL WHERE raiz = ?", (str(dados.get("raiz") or ""),))
    return {"ok": True}


def obter_logo_transportadora(params):
    with banco() as con:
        linha = con.execute("SELECT logo FROM transportadora WHERE raiz = ?", (params.get("raiz", ""),)).fetchone()
    if not linha or linha["logo"] is None:
        raise ErroApp("Logo não encontrado.")
    return Arquivo(linha["logo"], "image/png")


def excluir_cidade(dados):
    with banco() as con:
        con.execute("DELETE FROM cidade_bloqueada WHERE id = ?", (_id(dados),))
    return {"ok": True}


def periodo(params, dias_padrao=30):
    """Intervalo de datas (inclusivo) de um filtro: 'inicio' e 'fim' (AAAA-MM-DD). Sem datas,
    usa os últimos 'dias' (padrão dias_padrao). Devolve (inicio, fim) em AAAA-MM-DD."""
    ini, fim = params.get("inicio") or "", params.get("fim") or ""
    if not ini and not fim and params.get("data"):  # compatibilidade: um dia só
        ini = fim = params["data"]
    if ini or fim:
        hoje = datetime.now().strftime("%Y-%m-%d")
        ini = _data_iso(ini) if ini else "0000-01-01"
        fim = _data_iso(fim) if fim else hoje
        if fim < ini:
            raise ErroApp("A data final é anterior à inicial.")
        return ini, fim
    try:
        dias = max(1, int(params.get("dias") or dias_padrao))
    except ValueError:
        dias = dias_padrao
    agora = datetime.now()
    return (agora - timedelta(days=dias)).strftime("%Y-%m-%d"), agora.strftime("%Y-%m-%d")


def filtro_data_hora(coluna, ini, fim):
    """Condição SQL para uma coluna 'AAAA-MM-DD HH:MM:SS' dentro do intervalo de datas (inclusivo)."""
    return f"{coluna} BETWEEN ? AND ?", [ini + " 00:00:00", fim + " 23:59:59"]


def dashboard(params):
    """Resumo das ações no período: totais, remoções por motivo e por filial."""
    filial = params.get("filial", "")
    inicio, fim = periodo(params)
    filtro, args = filtro_data_hora("data_hora", inicio, fim)
    filtro += " AND resultado = 'OK'"
    if filial:
        filtro += " AND filial = ?"
        args.append(filial)
    transp = params.get("transp")
    if transp is not None and transp != "*":
        filtro += " AND COALESCE(transportadora, '') = ?"
        args.append(transp)
    with banco() as con:
        totais = {l["acao"]: l["qtd"] for l in con.execute(
            f"SELECT acao, COUNT(*) AS qtd FROM log WHERE {filtro} GROUP BY acao", args)}
        # registros antigos não têm motivo_base: usa o texto antes da observação
        por_motivo = [dict(l) for l in con.execute(
            f"""SELECT COALESCE(NULLIF(motivo_base, ''),
                         CASE WHEN instr(motivo, ' – ') > 0 THEN substr(motivo, 1, instr(motivo, ' – ') - 1)
                              ELSE NULLIF(motivo, '') END,
                         '(sem motivo)') AS motivo,
                       COUNT(*) AS qtd
                FROM log WHERE {filtro} AND acao = 'REMOVIDA'
                GROUP BY 1 ORDER BY qtd DESC, motivo""", args)]
        por_filial = [dict(l) for l in con.execute(
            f"""SELECT filial,
                       SUM(acao = 'APROVADA') AS aprovadas,
                       SUM(acao = 'REMOVIDA') AS removidas,
                       SUM(acao = 'RESTAURADA') AS restauradas
                FROM log WHERE {filtro} AND acao IN ('APROVADA', 'REMOVIDA', 'RESTAURADA')
                GROUP BY filial ORDER BY removidas DESC, filial""", args)]
        filiais = [l["filial"] for l in con.execute(
            "SELECT DISTINCT filial FROM log WHERE filial <> '' ORDER BY filial")]
        transps = [l["t"] for l in con.execute(
            "SELECT DISTINCT transportadora AS t FROM log WHERE transportadora IS NOT NULL")]
        mais_antigo = con.execute("SELECT MIN(data_hora) AS d FROM log").fetchone()["d"]
    return {
        "inicio": inicio,
        "fim": fim,
        "aprovadas": totais.get("APROVADA", 0),
        "removidas": totais.get("REMOVIDA", 0),
        "restauradas": totais.get("RESTAURADA", 0),
        "por_motivo": por_motivo,
        "por_filial": por_filial,
        "filiais": filiais,
        "transportadoras": sorted(({"chave": t, "nome": nome_transportadora(t)} for t in transps),
                                  key=lambda x: x["nome"].lower()),
        "dias_historico": dias_historico(),
        "mais_antigo": mais_antigo or "",
    }


def historico(params):
    with banco() as con:
        linhas = con.execute(
            "SELECT data_hora, usuario, acao, arquivo, numero_nf, motivo, resultado "
            "FROM log WHERE filial = ? ORDER BY id DESC LIMIT 50",
            (params.get("filial", ""),),
        ).fetchall()
    return {"log": [dict(l) for l in linhas]}


# --------------------------------------------------------------------------
# Romaneio
# --------------------------------------------------------------------------
# o logo da transportadora fica no cadastro de cada transportadora
TIPOS_LOGO = {"empresa": "Logo da empresa", "parceiro": "Logo do rodapé"}
MAX_PARCEIROS = 3


def _docs():
    """Importa o gerador só quando precisa: o programa abre mesmo sem as bibliotecas."""
    import romaneio_docs
    return romaneio_docs


def _data_iso(valor):
    try:
        return datetime.strptime(str(valor), "%Y-%m-%d").strftime("%Y-%m-%d")
    except ValueError:
        raise ErroApp("Data inválida.")


def _id(dados, campo="id"):
    try:
        return int(dados.get(campo))
    except (TypeError, ValueError):
        raise ErroApp("Identificador inválido.")


def romaneio_config(_):
    with banco() as con:
        logos = [dict(l) for l in con.execute("SELECT id, tipo, nome FROM logo ORDER BY tipo, id")]
    return {"transportadora": ler_config("romaneio_transportadora"), "logos": logos,
            "tipos": TIPOS_LOGO, "max_parceiros": MAX_PARCEIROS}


def salvar_romaneio_config(dados):
    gravar_config("romaneio_transportadora", " ".join((dados.get("transportadora") or "").split())[:60])
    return {"ok": True}


def _imagem_png(corpo):
    """Imagem enviada (PNG/JPG) convertida para PNG e reduzida, para não pesar o banco."""
    try:
        from PIL import Image
    except ImportError:
        raise ErroApp("Biblioteca Pillow não instalada. Abra o programa pelo Iniciar.bat para instalar.")
    try:
        with Image.open(io.BytesIO(corpo)) as im:
            im.load()
            im = im.convert("RGBA") if im.mode not in ("RGB", "RGBA") else im.copy()
    except Exception:
        raise ErroApp("Arquivo de imagem inválido. Use PNG ou JPG.")
    im.thumbnail((1200, 1200))  # reduz logos grandes para não pesar o banco
    saida = io.BytesIO()
    im.save(saida, "PNG", optimize=True)
    return saida.getvalue()


def enviar_logo(params, corpo):
    tipo = params.get("tipo", "")
    if tipo not in TIPOS_LOGO:
        raise ErroApp("Tipo de logo inválido.")
    png = _imagem_png(corpo)
    with banco() as con:
        if tipo == "parceiro":
            qtd = con.execute("SELECT COUNT(*) FROM logo WHERE tipo = 'parceiro'").fetchone()[0]
            if qtd >= MAX_PARCEIROS:
                raise ErroApp(f"Máximo de {MAX_PARCEIROS} logos no rodapé. Exclua um antes de incluir outro.")
        else:
            con.execute("DELETE FROM logo WHERE tipo = ?", (tipo,))  # empresa: só um
        con.execute("INSERT INTO logo (tipo, nome, dados) VALUES (?, ?, ?)",
                    (tipo, unquote(params.get("nome", ""))[:100], png))
    return {"ok": True}


def excluir_logo(dados):
    with banco() as con:
        con.execute("DELETE FROM logo WHERE id = ?", (_id(dados),))
    return {"ok": True}


def obter_logo(params):
    with banco() as con:
        linha = con.execute("SELECT dados FROM logo WHERE id = ?", (_id(params),)).fetchone()
    if not linha:
        raise ErroApp("Logo não encontrado.")
    return Arquivo(linha["dados"], "image/png")


def _logos_para_documento(transp=""):
    with banco() as con:
        linhas = con.execute("SELECT tipo, dados FROM logo WHERE tipo IN ('empresa', 'parceiro') ORDER BY id").fetchall()
        t = con.execute("SELECT logo FROM transportadora WHERE raiz = ?", (transp or "",)).fetchone()
    logos = {"empresa": None, "transportadora": t["logo"] if t else None, "parceiros": []}
    for l in linhas:
        if l["tipo"] == "parceiro":
            logos["parceiros"].append(l["dados"])
        else:
            logos[l["tipo"]] = l["dados"]
    return logos


def listar_romaneios(params):
    filtro, args = "", []
    if params.get("filial"):
        filtro, args = "WHERE r.filial = ?", [params["filial"]]
    with banco() as con:
        linhas = con.execute(
            f"""SELECT r.id, r.filial, r.data, r.criado_em, r.atualizado_em, r.usuario, r.transp,
                       COUNT(i.id) AS notas, COALESCE(SUM(i.volumes), 0) AS volumes,
                       SUM(CASE WHEN COALESCE(i.delivery, '') = '' THEN 1 ELSE 0 END) AS sem_delivery,
                       (SELECT COUNT(*) FROM romaneio_grupo g WHERE g.romaneio_id = r.id) AS ctes,
                       (SELECT SUM(g.frete_total) FROM romaneio_grupo g WHERE g.romaneio_id = r.id) AS frete,
                       (SELECT COUNT(*) FROM romaneio_grupo g WHERE g.romaneio_id = r.id
                          AND COALESCE(g.frete_status, '') <> 'ok') AS frete_pendente
                FROM romaneio r LEFT JOIN romaneio_item i ON i.romaneio_id = r.id
                {filtro} GROUP BY r.id ORDER BY r.data DESC, r.id DESC""", args).fetchall()
    nomes = nomes_transportadoras()
    return {"romaneios": [dict(l, transp=l["transp"] or "", transportadora=nome_transportadora(l["transp"] or "", nomes))
                          for l in linhas], "dias_historico": dias_historico()}


CAMPOS_GRUPO = ("emit_doc", "data_emissao", "dest_doc", "dest_nome", "endereco", "cidade", "uf", "cmun")
CAMPOS_NUM = ("peso", "valor_nf")  # da NF, usados no cálculo do frete


def pastas_de_aprovadas(filial):
    """Onde um XML aprovado pode estar: destino da filial, destinos das transportadoras e a pasta
    de aprovadas sem impressão."""
    f = dados_filial(filial)
    pastas = [f.get("destino")] + [c["destino"] for c in config_transportadoras(filial).values()]
    if f.get("origem"):
        pastas.append(f.get("sem_impressao") or str(Path(f["origem"]) / PASTA_SEM_IMPRESSAO_PADRAO))
    return [Path(p) for p in dict.fromkeys(p for p in pastas if p)]


def _dados_log(linha):
    """Volumes, série, delivery e dados de CT-e guardados na aprovação.
    Aprovações feitas antes de cada versão podem não ter algum desses dados: o programa tenta ler
    o XML na pasta de destino; se ele já saiu de lá (o fluxo de envio move), os dados ficam indisponíveis."""
    volumes, serie, delivery = linha["volumes"], linha["serie"], linha["delivery"]
    try:
        grupo = json.loads(linha["grupo"]) if linha["grupo"] else None
    except ValueError:
        grupo = None
    completo = volumes is not None and delivery is not None
    if not completo or grupo is None:
        arq = next((p / linha["arquivo"] for p in pastas_de_aprovadas(linha["filial"])
                    if (p / linha["arquivo"]).is_file()), None)
        if arq:
            nota = ler_nota(arq)
            volumes = volumes if volumes is not None else nota.get("volumes")
            serie = serie or nota.get("serie", "")
            delivery = delivery if delivery is not None else nota.get("delivery", "")
            grupo = grupo or nota.get("grupo")
            completo = "erro" not in nota
    return {"volumes": int(volumes or 0), "serie": serie or "", "delivery": delivery or "",
            "completo": completo, "grupo": grupo or {}}


def romaneio_disponiveis(params):
    """Notas aprovadas na filial no período de aprovação e/ou de emissão, indicando as que já estão
    em algum romaneio. Sem período de aprovação (só emissão), vale todo o histórico guardado."""
    filial = params.get("filial", "")
    emi_ini, emi_fim = params.get("emissao_inicio") or "", params.get("emissao_fim") or ""
    por_aprovacao = bool(params.get("inicio") or params.get("fim") or params.get("data"))
    if not por_aprovacao and not (emi_ini or emi_fim):
        raise ErroApp("Informe o período de aprovação ou de emissão.")
    if por_aprovacao:
        inicio, fim = periodo(params)
        de, ate = inicio + " 00:00:00", fim + " 23:59:59"
    else:
        de, ate = "0000-01-01 00:00:00", "9999-12-31 23:59:59"
    emi_ini = _data_iso(emi_ini) if emi_ini else ""
    emi_fim = _data_iso(emi_fim) if emi_fim else ""
    if emi_ini and emi_fim and emi_fim < emi_ini:
        raise ErroApp("A data final de emissão é anterior à inicial.")
    with banco() as con:
        linhas = con.execute(
            """SELECT l.id, l.data_hora, l.usuario, l.filial, l.arquivo, l.numero_nf, l.volumes, l.serie,
                      l.delivery, l.grupo, l.transportadora
               FROM log l
               WHERE l.filial = ? AND l.acao = 'APROVADA' AND l.resultado = 'OK' AND l.data_hora BETWEEN ? AND ?
                 AND l.id = (SELECT MAX(id) FROM log l2 WHERE l2.arquivo = l.arquivo AND l2.filial = l.filial
                             AND l2.acao = 'APROVADA' AND l2.resultado = 'OK' AND l2.data_hora BETWEEN ? AND ?)
               ORDER BY l.data_hora""", (filial, de, ate, de, ate)).fetchall()
        em_romaneio = {}
        for l in con.execute("SELECT chave, romaneio_id FROM romaneio_item WHERE chave <> ''"):
            em_romaneio.setdefault(l["chave"], []).append(l["romaneio_id"])
    # a mesma NF pode ter sido aprovada mais de uma vez (arquivo recebido de novo com outro nome):
    # mostra uma linha por NF, preferindo a aprovação com dados completos e, depois, a mais recente
    por_nf, nomes = {}, nomes_transportadoras()
    for l in linhas:
        d = _dados_log(l)
        chave = Path(l["arquivo"]).stem
        nota = {"log_id": l["id"], "hora": l["data_hora"][11:16], "data": l["data_hora"][:10], "usuario": l["usuario"],
                "nf": l["numero_nf"], "serie": d["serie"], "chave": chave, "volumes": d["volumes"],
                "delivery": d["delivery"], "dados_completos": d["completo"], "aprovacoes": 1,
                "dest_nome": d["grupo"].get("dest_nome", ""), "cidade": d["grupo"].get("cidade", ""),
                "uf": d["grupo"].get("uf", ""), "romaneios": sorted(set(em_romaneio.get(chave, []))),
                "emissao": d["grupo"].get("data_emissao", ""),  # vazio: aprovação antiga sem o dado
                # com hora só nas aprovações feitas a partir desta versão
                "emissao_hora": d["grupo"].get("dh_emissao") or d["grupo"].get("data_emissao", ""),
                # aprovações de versões anteriores não guardaram a transportadora (None)
                "transp": l["transportadora"],
                "transp_nome": nome_transportadora(l["transportadora"], nomes) if l["transportadora"] is not None
                else "não registrada"}
        chave_nf = l["numero_nf"] or chave
        atual = por_nf.get(chave_nf)
        if atual:
            nota["aprovacoes"] = atual["aprovacoes"] + 1
            nota["romaneios"] = sorted(set(nota["romaneios"]) | set(atual["romaneios"]))
            if atual["dados_completos"] and not d["completo"]:
                atual.update(aprovacoes=nota["aprovacoes"], romaneios=nota["romaneios"])
                continue
        por_nf[chave_nf] = nota
    notas = sorted(por_nf.values(), key=lambda n: (len(n["nf"] or ""), n["nf"] or ""))
    if emi_ini or emi_fim:  # nota sem data de emissão guardada não entra no filtro de emissão
        notas = [n for n in notas if n["emissao"] and (not emi_ini or n["emissao"] >= emi_ini)
                 and (not emi_fim or n["emissao"] <= emi_fim)]
    return {"notas": notas}


def _chave_grupo(chave):
    """Chave do CT-e: emitente|destinatário|rua|número|município|CEP. Chaves gravadas pela versão
    anterior tinham também a data de emissão da nota (7 partes): ela é descartada."""
    partes = (chave or "").split("|")
    return "|".join(partes[:1] + partes[2:]) if len(partes) == 7 else (chave or "")


def _ordem_nf(nf):
    return (len(nf or ""), nf or "")


def recalcular_grupos(con, rid, cte_informado=None, ajustes_informados=None):
    """Agrupa os itens do romaneio em CT-e e grava na tabela romaneio_grupo.
    Mesma chave (emitente|data|destinatário|endereço de entrega) = mesmo CT-e. Item sem dados do
    XML (incluído à mão ou aprovado em versão antiga) forma um CT-e sozinho. Os grupos ficam em
    ordem de destinatário e as notas, em ordem de número; o número do CT-e digitado é mantido."""
    itens = [dict(i) for i in con.execute(
        "SELECT id, nf, volumes, grupo_chave, " + ", ".join(CAMPOS_GRUPO + CAMPOS_NUM) +
        " FROM romaneio_item WHERE romaneio_id = ? ORDER BY ordem", (rid,))]
    cte = {_chave_grupo(l["chave"]): l["cte"] for l in con.execute(
        "SELECT chave, cte FROM romaneio_grupo WHERE romaneio_id = ?", (rid,)) if l["cte"]}
    cte.update({_chave_grupo(k): v for k, v in (cte_informado or {}).items()})
    # taxas ligadas/desligadas à mão em cada CT-e (ex.: cliente retira → sem T-CPF)
    ajustes = {}
    for l in con.execute("SELECT chave, frete_ajustes FROM romaneio_grupo WHERE romaneio_id = ?", (rid,)):
        try:
            if l["frete_ajustes"]:
                ajustes[_chave_grupo(l["chave"])] = json.loads(l["frete_ajustes"])
        except ValueError:
            pass
    ajustes.update({_chave_grupo(k): v for k, v in (ajustes_informados or {}).items()})
    rom_linha = con.execute("SELECT data, transp FROM romaneio WHERE id = ?", (rid,)).fetchone()
    data_romaneio, transp = rom_linha["data"], rom_linha["transp"]
    grupos = {}
    for i in itens:
        chave = _chave_grupo(i["grupo_chave"]) or f"avulso:{i['id']}"
        if i["grupo_chave"] and i["grupo_chave"] != chave:
            con.execute("UPDATE romaneio_item SET grupo_chave = ? WHERE id = ?", (chave, i["id"]))
        grupos.setdefault(chave, []).append(i)
    ordem = sorted(grupos.items(), key=lambda kv: (
        kv[0].startswith("avulso:"), (kv[1][0]["dest_nome"] or "").upper(), kv[1][0]["cidade"] or "",
        _ordem_nf(min((x["nf"] for x in kv[1]), key=_ordem_nf))))
    con.execute("DELETE FROM romaneio_grupo WHERE romaneio_id = ?", (rid,))
    posicao = 0
    for numero, (chave, membros) in enumerate(ordem, start=1):
        membros.sort(key=lambda x: _ordem_nf(x["nf"]))
        for m in membros:
            posicao += 1
            con.execute("UPDATE romaneio_item SET ordem = ?, grupo_num = ? WHERE id = ?", (posicao, numero, m["id"]))
        p = membros[0]
        con.execute(
            "INSERT INTO romaneio_grupo (romaneio_id, numero, chave, emit_doc, data_romaneio, data_emissao, dest_doc, "
            "dest_nome, endereco, cidade, uf, qtd_notas, volumes, notas, cte) "
            "VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)",
            (rid, numero, chave, p["emit_doc"], data_romaneio,
             ", ".join(sorted({m["data_emissao"] for m in membros if m["data_emissao"]})),
             p["dest_doc"], p["dest_nome"], p["endereco"],
             p["cidade"], p["uf"], len(membros), sum(int(m["volumes"] or 0) for m in membros),
             ", ".join(m["nf"] or "" for m in membros), str(cte.get(chave) or "")[:30]))
        gid = con.execute("SELECT last_insert_rowid()").fetchone()[0]
        _gravar_frete(con, gid, data_romaneio, chave, membros, ajustes.get(chave), transp)


def _num_ou_none(v):
    try:
        return None if v in (None, "") else float(v)
    except (TypeError, ValueError):
        return None


def _tabela_frete(con, emit_doc, data, transp=None):
    """Tabela vigente na data para o emitente das notas (romaneio = sempre frete de saída, fluxo normal)
    e para a transportadora do romaneio (pela raiz; sem raiz conhecida, não filtra)."""
    return _frete().tabela_vigente(con, data, cnpj_nf=emit_doc, cnpj_cte=transp if raiz_cnpj(transp) else None,
                                   permitir_inverso=False)[0]


def _gravar_frete(con, gid, data_romaneio, chave, membros, ajustes, transp=None):
    """Calcula o frete do CT-e e grava no grupo. Qualquer problema vira um aviso no grupo:
    o romaneio continua funcionando mesmo sem tabela de frete."""
    p = membros[0]
    pesos = [m["peso"] for m in membros]
    valores = [m["valor_nf"] for m in membros]
    peso = round(sum(x or 0 for x in pesos), 3)
    valor = round(sum(x or 0 for x in valores), 2)
    r = {"status": "", "msg": "", "tabela_id": None, "tabela": "", "destino": "", "soma": None, "modo": "",
         "aliquota": None, "icms": None, "total": None, "detalhe": None}
    try:
        if chave.startswith("avulso:") or any(x is None for x in pesos + valores):
            r.update(status="sem_dados", msg="Sem peso/valor do XML (nota incluída à mão ou aprovada antes do cálculo de frete)")
        else:
            tab = _tabela_frete(con, p["emit_doc"], data_romaneio, transp)
            if not tab:
                r.update(status="sem_tabela", msg=f"Nenhuma tabela de frete vigente em {data_romaneio[8:10]}/"
                         f"{data_romaneio[5:7]} para o emitente {p['emit_doc'] or '?'}")
            else:
                import frete
                res = frete.calcular(json.loads(tab["regras"] or "{}"), {
                    "cmun": p["cmun"], "cidade": p["cidade"], "uf": p["uf"], "peso": peso, "valor": valor,
                    "uf_ini": tab["origem_uf"] or "", "uf_fim": p["uf"],
                    "dest_doc": p["dest_doc"] or "", "rem_doc": p["emit_doc"] or "",
                    "cpf": len(re.sub(r"\D", "", p["dest_doc"] or "")) == 11}, ajustes)
                r.update(tabela_id=tab["id"], tabela=tab["nome"])
                if res["status"] != "ok":
                    r.update(status=res["status"], msg=res["msg"])
                else:
                    r.update(status="ok", msg="; ".join(res["avisos"]), destino=res["destino"], soma=res["soma"],
                             modo=res["icms_modo"], aliquota=res["icms_aliquota"], icms=res["icms"],
                             total=res["total"], detalhe=json.dumps(res["itens"], ensure_ascii=False))
    except Exception as e:  # nunca derruba o romaneio
        traceback.print_exc()
        r.update(status="erro", msg=f"Erro no cálculo do frete: {e}")
    con.execute(
        "UPDATE romaneio_grupo SET cmun = ?, peso = ?, valor_nf = ?, frete_status = ?, frete_msg = ?, "
        "frete_tabela_id = ?, frete_tabela = ?, frete_destino = ?, frete_sem_icms = ?, icms_modo = ?, "
        "icms_aliquota = ?, icms_valor = ?, frete_total = ?, frete_detalhe = ?, frete_ajustes = ? WHERE id = ?",
        (p["cmun"], peso, valor, r["status"], r["msg"], r["tabela_id"], r["tabela"], r["destino"], r["soma"],
         r["modo"], r["aliquota"], r["icms"], r["total"], r["detalhe"],
         json.dumps(ajustes, ensure_ascii=False) if ajustes else None, gid))


def _inserir_item(con, rid, ordem, it):
    con.execute(
        "INSERT INTO romaneio_item (romaneio_id, ordem, nf, serie, chave, delivery, volumes, volumes_auto, obs, "
        "grupo_chave, " + ", ".join(CAMPOS_GRUPO + CAMPOS_NUM) + ") VALUES ("
        + ", ".join("?" * (10 + len(CAMPOS_GRUPO) + len(CAMPOS_NUM))) + ")",
        (rid, ordem, it["nf"], it["serie"], it["chave"], it["delivery"], it["volumes"], it["volumes_auto"],
         it["obs"], it["grupo_chave"], *[it[c] for c in CAMPOS_GRUPO], *[it.get(c) for c in CAMPOS_NUM]))


def _transp_valida(valor):
    transp = str(valor or "")
    if transp not in NOMES_GRUPO and transp not in nomes_transportadoras():
        raise ErroApp("Transportadora inválida.")
    return transp


def criar_romaneio(dados):
    filial = dados.get("filial", "")
    if not filial:
        raise ErroApp("Selecione a filial.")
    data = datetime.now().strftime("%Y-%m-%d")  # data automática do romaneio: o dia da criação
    ids = dados.get("log_ids") or []
    if not isinstance(ids, list) or not all(isinstance(i, int) for i in ids):
        raise ErroApp("Seleção inválida.")
    transp = _transp_valida(dados.get("transp"))
    agora = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    with banco() as con:
        linhas = []
        if ids:
            marcas = ",".join("?" * len(ids))
            linhas = con.execute(
                f"""SELECT id, filial, arquivo, numero_nf, volumes, serie, delivery, grupo FROM log
                    WHERE id IN ({marcas}) AND filial = ? AND acao = 'APROVADA'""", [*ids, filial]).fetchall()
        cur = con.execute(
            "INSERT INTO romaneio (filial, data, transportadora, transp, criado_em, atualizado_em, usuario) "
            "VALUES (?, ?, ?, ?, ?, ?, ?)",
            (filial, data, nome_transportadora(transp), transp, agora, agora, getpass.getuser()))
        rid = cur.lastrowid
        vistas = set()
        for ordem, l in enumerate(sorted(linhas, key=lambda x: -x["id"]), start=1):
            if (l["numero_nf"] or l["arquivo"]) in vistas:
                continue  # mesma NF selecionada duas vezes: entra uma só
            vistas.add(l["numero_nf"] or l["arquivo"])
            _inserir_item(con, rid, ordem, _item_de_log(l))
        recalcular_grupos(con, rid)
    return {"id": rid}


def _item_de_log(linha):
    """Item de romaneio a partir de uma aprovação do histórico (dados guardados na aprovação ou,
    se faltarem, lidos do XML que ainda esteja na pasta de destino)."""
    d = _dados_log(linha)
    g = d["grupo"]
    return {"nf": linha["numero_nf"] or "", "serie": d["serie"], "chave": Path(linha["arquivo"]).stem,
            "delivery": d["delivery"], "volumes": d["volumes"], "volumes_auto": d["volumes"], "obs": "",
            "grupo_chave": g.get("chave", ""), **{c: g.get(c, "") for c in CAMPOS_GRUPO},
            **{c: g.get(c) for c in CAMPOS_NUM}}


def _chave_do_arquivo(arq, nota):
    """Chave de acesso (44 dígitos) da nota: o nome do arquivo, se for ela; senão a do XML."""
    for c in (arq.stem, nota.get("chave") or ""):
        if re.fullmatch(r"\d{44}", c):
            return c
    return arq.stem


def _item_de_nota(arq, nota):
    """Item de romaneio a partir de um XML lido da pasta (nota ainda pendente, não aprovada)."""
    g = nota.get("grupo") or {}
    try:
        volumes = int(nota.get("volumes") or 0)
    except (TypeError, ValueError):
        volumes = 0
    return {"nf": nota.get("numero", ""), "serie": nota.get("serie", ""), "chave": _chave_do_arquivo(arq, nota),
            "delivery": nota.get("delivery", ""), "volumes": volumes, "volumes_auto": volumes, "obs": "",
            "grupo_chave": g.get("chave", ""), **{c: g.get(c, "") for c in CAMPOS_GRUPO},
            **{c: g.get(c) for c in CAMPOS_NUM}}


def _romaneios_das_chaves(con, chaves):
    """{chave: [ids dos romaneios que já têm a nota]}."""
    achados = {}
    chaves = list(chaves)
    for i in range(0, len(chaves), 500):
        lote = chaves[i:i + 500]
        for l in con.execute(f"SELECT DISTINCT chave, romaneio_id FROM romaneio_item WHERE chave IN ({','.join('?' * len(lote))})", lote):
            achados.setdefault(l["chave"], []).append(l["romaneio_id"])
    return {k: sorted(v) for k, v in achados.items()}


def romaneio_pendentes(params):
    """Notas ainda pendentes na pasta de origem da filial, para incluir num romaneio em andamento
    (a nota continua pendente: incluir no romaneio não aprova)."""
    filial = params.get("filial", "")
    notas = []
    for arq in arquivos_xml(pasta_origem(filial)):
        nota = ler_nota(arq)
        if "erro" in nota:
            continue
        notas.append({"arquivo": arq.name, "chave": _chave_do_arquivo(arq, nota), "nf": nota.get("numero", ""),
                      "serie": nota.get("serie", ""), "emissao": nota.get("emissao", ""),
                      "dest_nome": nota.get("destinatario", ""), "cidade": nota.get("cidade", ""),
                      "uf": nota.get("uf", ""), "delivery": nota.get("delivery", ""),
                      "volumes": nota.get("volumes") or 0, "devolucao": nota.get("devolucao", False),
                      "transp": nota.get("transp", TRANSP_SEM)})
    registrar_transportadoras([dict(transp=n["transp"]) for n in notas])
    nomes = nomes_transportadoras()
    for n in notas:
        n["transp_nome"] = nome_transportadora(n["transp"], nomes)
    with banco() as con:
        em = _romaneios_das_chaves(con, [n["chave"] for n in notas])
    for n in notas:
        n["romaneios"] = em.get(n["chave"], [])
    notas.sort(key=lambda n: (len(n["nf"] or ""), n["nf"] or ""))
    return {"notas": notas}


def itens_para_romaneio(dados):
    """Itens prontos (com os dados do XML) para a tela de edição incluir no romaneio aberto.
    Nada é gravado aqui: o romaneio só muda quando o usuário salva."""
    filial = dados.get("filial", "")
    ids, arquivos = dados.get("log_ids") or [], dados.get("arquivos") or []
    if not filial or not isinstance(ids, list) or not all(isinstance(i, int) for i in ids) \
            or not isinstance(arquivos, list):
        raise ErroApp("Seleção inválida.")
    itens, ignorados, vistas = [], [], set()
    with banco() as con:
        linhas = []
        if ids:
            linhas = con.execute(
                f"""SELECT id, filial, arquivo, numero_nf, volumes, serie, delivery, grupo FROM log
                    WHERE id IN ({",".join("?" * len(ids))}) AND filial = ? AND acao = 'APROVADA'""",
                [*ids, filial]).fetchall()
    for l in sorted(linhas, key=lambda x: -x["id"]):  # a aprovação mais recente da mesma NF vale
        if (l["numero_nf"] or l["arquivo"]) in vistas:
            continue
        vistas.add(l["numero_nf"] or l["arquivo"])
        itens.append(_item_de_log(l))
    itens.reverse()
    if arquivos:
        origem = pasta_origem(filial)
        for nome in arquivos:
            if not isinstance(nome, str) or Path(nome).name != nome or not nome.lower().endswith(".xml"):
                ignorados.append(f"{nome}: nome de arquivo inválido")
                continue
            arq = origem / nome
            if not arq.is_file():
                ignorados.append(f"{nome}: a nota saiu da pasta (outro usuário já tratou)")
                continue
            nota = ler_nota(arq)
            if "erro" in nota:
                ignorados.append(f"{nome}: {nota['erro']}")
                continue
            if (nota.get("numero") or nome) in vistas:
                continue
            vistas.add(nota.get("numero") or nome)
            itens.append(_item_de_nota(arq, nota))
    return {"itens": itens, "ignorados": ignorados}


def _transp_resposta(transp):
    return {"transp": transp, "transp_nome": nome_transportadora(transp) if transp is not None else "não registrada"}


def nota_por_chave(params):
    """Procura a nota pela chave de acesso: primeiro nas aprovadas da filial, depois nas pendentes
    da pasta. Se não achar, devolve uma linha manual só com número, série e chave (tirados da chave)."""
    filial = params.get("filial", "")
    chave = re.sub(r"\D", "", params.get("chave", ""))
    if len(chave) != 44:
        raise ErroApp("A chave de acesso tem 44 dígitos.")
    with banco() as con:
        linha = con.execute(
            """SELECT id, filial, arquivo, numero_nf, volumes, serie, delivery, grupo, transportadora FROM log
               WHERE filial = ? AND acao = 'APROVADA' AND resultado = 'OK' AND arquivo LIKE ?
               ORDER BY id DESC LIMIT 1""", (filial, chave + "%")).fetchone()
        romaneios = _romaneios_das_chaves(con, [chave]).get(chave, [])
    if linha:
        return {"origem": "aprovada", "item": _item_de_log(linha), "romaneios": romaneios,
                "dados_completos": _dados_log(linha)["completo"], **_transp_resposta(linha["transportadora"])}
    try:
        arquivos = arquivos_xml(pasta_origem(filial))
    except ErroApp:
        arquivos = []
    achada = next((a for a in arquivos if a.stem == chave), None)
    if achada is None:
        achada = next((a for a in arquivos if ler_nota(a).get("chave") == chave), None)
    if achada is not None:
        nota = ler_nota(achada)
        return {"origem": "pendente", "item": _item_de_nota(achada, nota), "romaneios": romaneios,
                "dados_completos": True, **_transp_resposta(nota.get("transp", TRANSP_SEM))}
    return {"origem": "manual", "romaneios": romaneios, "dados_completos": False, "transp": None,
            "transp_nome": "desconhecida",
            "item": {"nf": str(int(chave[25:34])), "serie": str(int(chave[22:25])), "chave": chave, "delivery": "",
                     "volumes": 1, "volumes_auto": None, "obs": "", "grupo_chave": "",
                     **{c: "" for c in CAMPOS_GRUPO}, **{c: None for c in CAMPOS_NUM}}}


def _carregar_romaneio(rid):
    with banco() as con:
        rom = con.execute("SELECT * FROM romaneio WHERE id = ?", (rid,)).fetchone()
        if not rom:
            raise ErroApp("Romaneio não encontrado (pode ter sido apagado pelo prazo de histórico).")
        itens = con.execute(
            "SELECT nf, serie, chave, delivery, volumes, volumes_auto, obs, grupo_num, grupo_chave, "
            + ", ".join(CAMPOS_GRUPO + CAMPOS_NUM) + " FROM romaneio_item WHERE romaneio_id = ? ORDER BY ordem", (rid,)).fetchall()
        grupos = con.execute("SELECT * FROM romaneio_grupo WHERE romaneio_id = ? ORDER BY numero", (rid,)).fetchall()
    rom = dict(rom)
    rom["transp"] = rom.get("transp") or ""
    # o nome vem do cadastro (renomear a transportadora atualiza os romaneios); sem cadastro, o gravado
    rom["transportadora"] = (nome_transportadora(rom["transp"]) if rom["transp"] not in NOMES_GRUPO
                             else rom["transportadora"] or nome_transportadora(rom["transp"]))
    rom["itens"] = [dict(i, grupo_chave=_chave_grupo(i["grupo_chave"])) for i in itens]
    rom["grupos"] = [dict(g, chave=_chave_grupo(g["chave"])) for g in grupos]
    return rom


def obter_romaneio(params):
    rom = _carregar_romaneio(_id(params))
    rom["data_auto"] = rom["criado_em"][:10]
    return rom


def salvar_romaneio(dados):
    rid = _id(dados)
    _carregar_romaneio(rid)  # confere se existe
    data = _data_iso(dados.get("data", ""))
    itens = dados.get("itens")
    if not isinstance(itens, list):
        raise ErroApp("Itens inválidos.")
    limpos = []
    for n, i in enumerate(itens, start=1):
        nf = str(i.get("nf") or "").strip()
        if not nf:
            raise ErroApp(f"Linha {n}: informe o número da nota fiscal.")
        try:
            volumes = int(i.get("volumes") or 0)
        except (TypeError, ValueError):
            raise ErroApp(f"NF {nf}: quantidade de volumes inválida.")
        if not 0 <= volumes <= 9999:
            raise ErroApp(f"NF {nf}: quantidade de volumes inválida.")
        auto = i.get("volumes_auto")
        limpos.append({
            "nf": nf[:20], "serie": str(i.get("serie") or "")[:5], "chave": str(i.get("chave") or "")[:60],
            "delivery": str(i.get("delivery") or "").strip()[:60], "volumes": volumes,
            "volumes_auto": int(auto) if isinstance(auto, (int, float)) else None,
            "obs": str(i.get("obs") or "").strip()[:200],
            # dados do CT-e vêm do XML: a tela só devolve o que recebeu
            "grupo_chave": str(i.get("grupo_chave") or "")[:300],
            **{c: str(i.get(c) or "")[:150] for c in CAMPOS_GRUPO},
            **{c: _num_ou_none(i.get(c)) for c in CAMPOS_NUM}})
    cte = dados.get("grupos_cte") if isinstance(dados.get("grupos_cte"), dict) else {}
    ajustes = dados.get("grupos_ajustes") if isinstance(dados.get("grupos_ajustes"), dict) else {}
    with banco() as con:
        if "transp" in dados:
            transp = _transp_valida(dados.get("transp"))
            con.execute("UPDATE romaneio SET transp = ?, transportadora = ? WHERE id = ?",
                        (transp, nome_transportadora(transp), rid))
        con.execute("UPDATE romaneio SET data = ?, atualizado_em = ? WHERE id = ?",
                    (data, datetime.now().strftime("%Y-%m-%d %H:%M:%S"), rid))
        con.execute("DELETE FROM romaneio_item WHERE romaneio_id = ?", (rid,))
        for ordem, it in enumerate(limpos, start=1):
            _inserir_item(con, rid, ordem, it)
        recalcular_grupos(con, rid, {str(k): str(v).strip() for k, v in cte.items()},
                          {str(k): v for k, v in ajustes.items() if isinstance(v, dict)})
    return {"ok": True}


def excluir_romaneio(dados):
    rid = _id(dados)
    with banco() as con:
        con.execute("DELETE FROM romaneio_item WHERE romaneio_id = ?", (rid,))
        con.execute("DELETE FROM romaneio_grupo WHERE romaneio_id = ?", (rid,))
        con.execute("DELETE FROM romaneio WHERE id = ?", (rid,))
    return {"ok": True}


def arquivo_romaneio(params):
    """Gera o documento na hora (nada é guardado em disco nem no banco)."""
    rom = _carregar_romaneio(_id(params))
    formato = params.get("formato", "pdf")
    try:
        docs = _docs()
        logos = _logos_para_documento(rom["transp"])
        nome = f"Romaneio_{rom['filial']}_{rom['data']}_n{rom['id']}"
        nome = re.sub(r"[^\w\-.]", "_", nome)
        if formato == "xlsx":
            return Arquivo(docs.gerar_xlsx(rom, logos),
                           "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", nome + ".xlsx")
        return Arquivo(docs.gerar_pdf(rom, logos), "application/pdf", nome + ".pdf")
    except ImportError:
        raise ErroApp("Bibliotecas do romaneio não instaladas. Abra o programa pelo Iniciar.bat para instalar.")
    except Exception as e:
        if type(e).__name__ == "DependenciaFaltando":
            raise ErroApp(str(e))
        raise


# --------------------------------------------------------------------------
# Planilha de deliveries
# --------------------------------------------------------------------------
PLANILHAS = {}  # token -> {"cabecalhos", "linhas"} (memória; só as últimas enviadas)
_trava_planilhas = threading.Lock()


def _texto_celula(v):
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    if isinstance(v, datetime):
        return v.strftime("%d/%m/%Y")
    return str(v).strip()


def _chave_nf(v):
    """Normaliza o número da NF para comparar: só dígitos, sem zeros à esquerda ('NF: 000474190' -> '474190')."""
    digitos = re.sub(r"\D", "", _texto_celula(v))
    return digitos.lstrip("0") or None


def enviar_planilha(params, corpo):
    nome = unquote(params.get("nome", ""))
    try:
        cabecalhos, linhas = _docs().ler_planilha(corpo, nome)
    except ValueError as e:
        raise ErroApp(str(e))
    except ImportError:
        raise ErroApp("Bibliotecas do romaneio não instaladas. Abra o programa pelo Iniciar.bat para instalar.")
    except Exception as e:
        if type(e).__name__ == "DependenciaFaltando":
            raise ErroApp(str(e))
        raise ErroApp(f"Não foi possível ler a planilha: {e}")
    token = secrets.token_hex(8)
    with _trava_planilhas:
        if len(PLANILHAS) >= 3:
            PLANILHAS.pop(next(iter(PLANILHAS)))
        PLANILHAS[token] = {"cabecalhos": cabecalhos, "linhas": linhas}

    # mapeamento salvo: procura as colunas pelo nome do cabeçalho (sem diferenciar maiúsculas)
    baixo = [c.strip().lower() for c in cabecalhos]
    salvo = {"nf": ler_config("planilha_col_nf"), "delivery": ler_config("planilha_col_delivery")}

    def pelo_nome(nome_col):
        return baixo.index(nome_col.strip().lower()) if nome_col and nome_col.strip().lower() in baixo else None

    col_nf, col_del = pelo_nome(salvo["nf"]), pelo_nome(salvo["delivery"])
    automatico = col_nf is not None and col_del is not None
    # sem mapeamento salvo (ou com nomes que não existem nesta planilha): sugere pelo nome
    if col_nf is None:
        col_nf = next((i for i, c in enumerate(baixo) if any(p in c for p in ("nota", "nf", "fiscal"))), None)
    if col_del is None:
        col_del = next((i for i, c in enumerate(baixo) if any(p in c for p in ("delivery", "remessa", "entrega"))), None)

    return {
        "token": token, "nome": nome, "cabecalhos": cabecalhos, "total": len(linhas),
        "amostra": [[_texto_celula(v) for v in l[:len(cabecalhos)]] for l in linhas[:5]],
        "col_nf": col_nf, "col_delivery": col_del,
        "mapeamento_salvo": salvo if salvo["nf"] and salvo["delivery"] else None,
        "automatico": automatico,
    }


def esquecer_mapeamento(_):
    gravar_config("planilha_col_nf", "")
    gravar_config("planilha_col_delivery", "")
    return {"ok": True}


def aplicar_planilha(dados):
    with _trava_planilhas:
        plan = PLANILHAS.get(dados.get("token"))
    if not plan:
        raise ErroApp("A planilha expirou. Envie o arquivo de novo.")
    try:
        col_nf, col_del = int(dados.get("col_nf")), int(dados.get("col_delivery"))
    except (TypeError, ValueError):
        raise ErroApp("Selecione as duas colunas.")
    n_col = len(plan["cabecalhos"])
    if not (0 <= col_nf < n_col and 0 <= col_del < n_col) or col_nf == col_del:
        raise ErroApp("Selecione duas colunas diferentes.")
    mapa = {}
    for l in plan["linhas"]:
        if max(col_nf, col_del) >= len(l):
            continue
        nf, delivery = _chave_nf(l[col_nf]), _texto_celula(l[col_del])
        if nf and delivery:
            mapa.setdefault(nf, [])
            if delivery not in mapa[nf]:
                mapa[nf].append(delivery)
    if dados.get("salvar_mapeamento"):
        gravar_config("planilha_col_nf", plan["cabecalhos"][col_nf])
        gravar_config("planilha_col_delivery", plan["cabecalhos"][col_del])
    resultado = {}
    for nf in dados.get("nfs") or []:
        chave = _chave_nf(nf)
        if chave and chave in mapa:
            resultado[str(nf)] = " / ".join(mapa[chave])  # mais de um delivery para a mesma NF
    return {"deliveries": resultado, "linhas_lidas": len(plan["linhas"])}



# --------------------------------------------------------------------------
# Tabelas de frete (cadastro e simulação)
# --------------------------------------------------------------------------
def _frete():
    import frete
    return frete


def listar_tabelas_frete(_):
    hoje = datetime.now().strftime("%Y-%m-%d")
    with banco() as con:
        linhas = [dict(l) for l in con.execute(
            "SELECT id, nome, transportadora, emit_cnpj, cnpjs_nf, cnpjs_cte, inverso, fluxo, origem_uf, vig_inicio, vig_fim, "
            "regras, atualizado_em FROM frete_tabela ORDER BY nome, vig_inicio DESC")]
    for l in linhas:
        l["cnpjs_nf"] = json.loads(l["cnpjs_nf"] or "[]")
        l["cnpjs_cte"] = json.loads(l["cnpjs_cte"] or "[]")
        l["fluxo"] = _frete().fluxo_da_tabela(l)
        regras = json.loads(l.pop("regras") or "{}")
        l["destinos"] = len(regras.get("destinos", []))
        l["taxas"] = len(regras.get("taxas", []))
        l["vigente"] = l["vig_inicio"] <= hoje and (not l["vig_fim"] or l["vig_fim"] >= hoje)
    return {"tabelas": linhas}


def _catalogo():
    f = _frete()
    return {"tipos": f.TIPOS, "condicoes": f.CONDICOES, "modos_icms": f.MODOS_ICMS, "fluxos": f.FLUXOS,
            "regras_icms": f.REGRAS_ICMS, "bases_icms": f.BASES_ICMS, "rotas": f.ROTAS}


def obter_tabela_frete(params):
    with banco() as con:
        l = con.execute("SELECT * FROM frete_tabela WHERE id = ?", (_id(params),)).fetchone()
    if not l:
        raise ErroApp("Tabela de frete não encontrada.")
    t = dict(l)
    t["regras"] = json.loads(t["regras"] or "{}")
    t["cnpjs_nf"] = json.loads(t["cnpjs_nf"] or "[]")
    t["cnpjs_cte"] = json.loads(t["cnpjs_cte"] or "[]")
    t["fluxo"] = _frete().fluxo_da_tabela(t)
    return {"tabela": t, **_catalogo()}


def novo_frete_catalogo(_):
    return _catalogo()


def salvar_tabela_frete(dados):
    nome = " ".join(str(dados.get("nome") or "").split())[:100]
    if not nome:
        raise ErroApp("Informe o nome da tabela.")
    try:
        cnpjs_nf = _frete().ler_cnpjs(dados.get("cnpjs_nf") if "cnpjs_nf" in dados else dados.get("emit_cnpj"))
        cnpjs_cte = _frete().ler_raizes(dados.get("cnpjs_cte"))
    except ValueError as e:
        raise ErroApp(str(e))
    fluxo = dados.get("fluxo") or ("destinatario" if dados.get("inverso") else "emitente")
    if fluxo not in _frete().FLUXOS:
        raise ErroApp("Fluxo inválido.")
    inverso = 1 if fluxo == "destinatario" else 0
    inicio = _data_iso(dados.get("vig_inicio") or "")
    fim = _data_iso(dados["vig_fim"]) if dados.get("vig_fim") else ""
    if fim and fim < inicio:
        raise ErroApp("O fim da vigência é anterior ao início.")
    try:
        regras = _frete().validar_regras(dados.get("regras") or {})
    except ValueError as e:
        raise ErroApp(str(e))
    tid = dados.get("id")
    campos = (nome, str(dados.get("transportadora") or "").strip()[:100], cnpjs_nf[0] if cnpjs_nf else "",
              json.dumps(cnpjs_nf), json.dumps(cnpjs_cte), inverso, fluxo,
              str(dados.get("origem_uf") or "").strip().upper()[:2], inicio, fim,
              json.dumps(regras, ensure_ascii=False), datetime.now().strftime("%Y-%m-%d %H:%M:%S"))
    with banco() as con:
        if tid:
            cur = con.execute("UPDATE frete_tabela SET nome = ?, transportadora = ?, emit_cnpj = ?, cnpjs_nf = ?, "
                              "cnpjs_cte = ?, inverso = ?, fluxo = ?, origem_uf = ?, vig_inicio = ?, vig_fim = ?, regras = ?, "
                              "atualizado_em = ? WHERE id = ?", (*campos, int(tid)))
            if cur.rowcount == 0:
                raise ErroApp("Tabela de frete não encontrada.")
        else:
            tid = con.execute("INSERT INTO frete_tabela (nome, transportadora, emit_cnpj, cnpjs_nf, cnpjs_cte, inverso, "
                              "fluxo, origem_uf, vig_inicio, vig_fim, regras, atualizado_em) "
                              "VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)", campos).lastrowid
        # aviso (não bloqueia): outra tabela do mesmo fluxo, com CNPJs em comum e vigência sobreposta
        sobre = []
        for x in con.execute("SELECT nome, cnpjs_nf, cnpjs_cte, inverso, fluxo FROM frete_tabela WHERE id <> ? "
                             "AND vig_inicio <= ? AND (vig_fim IS NULL OR vig_fim = '' OR vig_fim >= ?)",
                             (int(tid), fim or "9999-12-31", inicio)):
            nf_x, cte_x = json.loads(x["cnpjs_nf"] or "[]"), json.loads(x["cnpjs_cte"] or "[]")
            mesmo_nf = (not nf_x and not cnpjs_nf) or set(nf_x) & set(cnpjs_nf)
            mesmo_cte = not cte_x or not cnpjs_cte or set(cte_x) & set(cnpjs_cte)
            fx = _frete().fluxo_da_tabela(x)
            mesmo_fluxo = fx == fluxo or "ambos" in (fx, fluxo)
            if mesmo_fluxo and mesmo_nf and mesmo_cte:
                sobre.append(x["nome"])
    aviso = ("Atenção: a vigência se sobrepõe à tabela " + ", ".join(f'"{n}"' for n in sobre) +
             " para os mesmos CNPJs. Quando as duas servirem, vale a mais específica (CNPJ da empresa, depois "
             "transportadora informados) e, empatando, a de início mais recente.") if sobre else ""
    return {"id": int(tid), "aviso": aviso}


def excluir_tabela_frete(dados):
    with banco() as con:
        con.execute("DELETE FROM frete_tabela WHERE id = ?", (_id(dados),))
        con.execute("DELETE FROM auditoria_equivalencia WHERE tabela_id = ?", (_id(dados),))
    return {"ok": True}


def duplicar_tabela_frete(dados):
    """Cópia para reajuste: mesma estrutura, vigência começando hoje."""
    with banco() as con:
        l = con.execute("SELECT * FROM frete_tabela WHERE id = ?", (_id(dados),)).fetchone()
        if not l:
            raise ErroApp("Tabela de frete não encontrada.")
        tid = con.execute(
            "INSERT INTO frete_tabela (nome, transportadora, emit_cnpj, cnpjs_nf, cnpjs_cte, inverso, fluxo, origem_uf, "
            "vig_inicio, vig_fim, regras, atualizado_em) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, '', ?, ?)",
            (l["nome"] + " (cópia)", l["transportadora"], l["emit_cnpj"], l["cnpjs_nf"], l["cnpjs_cte"], l["inverso"],
             l["fluxo"],
             l["origem_uf"],
             datetime.now().strftime("%Y-%m-%d"), l["regras"], datetime.now().strftime("%Y-%m-%d %H:%M:%S"))).lastrowid
        # a cópia herda o que foi apontado na auditoria (componente do CT-e = taxas da tabela)
        con.execute("INSERT INTO auditoria_equivalencia (tabela_id, componente_norm, componente, taxas, atualizado_em) "
                    "SELECT ?, componente_norm, componente, taxas, atualizado_em FROM auditoria_equivalencia "
                    "WHERE tabela_id = ?", (tid, l["id"]))
    return {"id": tid}


def modelo_frete_sao_miguel(_):
    meta, regras = _frete().modelo_sao_miguel()
    with banco() as con:
        tid = con.execute(
            "INSERT INTO frete_tabela (nome, transportadora, emit_cnpj, cnpjs_nf, cnpjs_cte, inverso, origem_uf, "
            "vig_inicio, vig_fim, regras, atualizado_em, fluxo) VALUES (?, ?, ?, ?, '[]', 0, ?, ?, '', ?, ?, 'emitente')",
            (meta["nome"], meta["transportadora"], meta["emit_cnpj"], json.dumps(meta["cnpjs_nf"]), meta["origem_uf"],
             datetime.now().strftime("%Y-%m-%d"), json.dumps(_frete().validar_regras(regras), ensure_ascii=False),
             datetime.now().strftime("%Y-%m-%d %H:%M:%S"))).lastrowid
    return {"id": tid}


def simular_frete(dados):
    """Calcula com as regras da tela (mesmo sem salvar), para conferir a tabela."""
    f = _frete()
    try:
        regras = f.validar_regras(dados.get("regras") or {})
        ctx = {"cmun": re.sub(r"\D", "", str(dados.get("cmun") or "")), "cidade": str(dados.get("cidade") or ""),
               "uf": str(dados.get("uf") or "").upper(), "peso": f.numero(dados.get("peso")) or 0.0,
               "valor": f.numero(dados.get("valor")) or 0.0, "cpf": bool(dados.get("cpf")),
               "uf_ini": str(dados.get("uf_ini") or "").upper(), "uf_fim": str(dados.get("uf") or "").upper()}
    except ValueError as e:
        raise ErroApp(str(e))
    return f.calcular(regras, ctx, {"off": dados.get("off") or [], "on": dados.get("on") or []})


def ler_lista_cidades(dados):
    return {"cidades": _frete().ler_lista_cidades(dados.get("texto") or "")}


def cidades_da_uf(dados):
    """Todas as cidades de uma UF, para montar uma lista de cidades do frete."""
    import municipios
    uf = str(dados.get("uf") or "").strip().upper()
    if uf not in municipios.UFS:
        raise ErroApp("Informe uma UF válida (2 letras), por exemplo SP.")
    try:
        with banco() as con:
            return {"cidades": municipios.cidades_da_uf(con, uf)}
    except municipios.SemAcesso as e:
        raise ErroApp(str(e))


def completar_cidades_ibge(dados):
    """Padroniza a lista de cidades consultando IBGE (nome/UF, código) e ViaCEP (CEP)."""
    import municipios
    texto = dados.get("texto") or ""
    if len(texto.splitlines()) > 3000:
        raise ErroApp("Lista muito grande: envie no máximo 3.000 linhas por vez.")
    with banco() as con:
        return municipios.resolver(con, texto)



# --------------------------------------------------------------------------
# Relatórios de frete (usam o frete já gravado em cada CT-e; nada é recalculado)
# --------------------------------------------------------------------------
def _relatorios():
    import relatorios
    return relatorios


def _arquivo_relatorio(gerar, dados, nome, formato):
    try:
        if formato == "xlsx":
            return Arquivo(gerar["xlsx"](dados), "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                           nome + ".xlsx")
        return Arquivo(gerar["pdf"](dados), "application/pdf", nome + ".pdf")
    except ImportError:
        raise ErroApp("Bibliotecas do romaneio não instaladas. Abra o programa pelo Iniciar.bat para instalar.")
    except Exception as e:
        if type(e).__name__ == "DependenciaFaltando":
            raise ErroApp(str(e))
        raise


def relatorio_frete_romaneio(params):
    rel = _relatorios()
    rom = _carregar_romaneio(_id(params))
    dados = rel.montar_romaneio(rom)
    nome = re.sub(r"[^\w\-.]", "_", f"Frete_romaneio_{rom['filial']}_{rom['data']}_n{rom['id']}")
    return _arquivo_relatorio({"pdf": rel.pdf_romaneio, "xlsx": rel.xlsx_romaneio}, dados, nome,
                              params.get("formato", "pdf"))


def relatorio_frete_geral(params):
    rel = _relatorios()
    inicio = _data_iso(params.get("inicio", ""))
    fim = _data_iso(params.get("fim", ""))
    if fim < inicio:
        raise ErroApp("A data final é anterior à inicial.")
    filial = params.get("filial", "")
    transp = params.get("transp")
    filtro, args = "data BETWEEN ? AND ?", [inicio, fim]
    if filial:
        filtro += " AND filial = ?"
        args.append(filial)
    if transp is not None and transp != "*":
        filtro += " AND COALESCE(transp, '') = ?"
        args.append(transp)
    with banco() as con:
        romaneios = [dict(r) for r in con.execute(
            f"SELECT id, filial, data FROM romaneio WHERE {filtro} ORDER BY data, id", args)]
        transps = [l["t"] for l in con.execute("SELECT DISTINCT COALESCE(transp, '') AS t FROM romaneio")]
        grupos = {}
        if romaneios:
            marcas = ",".join("?" * len(romaneios))
            for g in con.execute(f"SELECT * FROM romaneio_grupo WHERE romaneio_id IN ({marcas}) ORDER BY numero",
                                 [r["id"] for r in romaneios]):
                grupos.setdefault(g["romaneio_id"], []).append(dict(g))
        filiais = [l["filial"] for l in con.execute("SELECT DISTINCT filial FROM romaneio ORDER BY filial")]
    dados = rel.montar_geral(romaneios, grupos, inicio, fim, filial)
    formato = params.get("formato", "json")
    if formato == "json":
        dados.pop("linhas")
        nomes = nomes_transportadoras()
        return {**dados, "filiais": filiais, "dias_historico": dias_historico(),
                "transportadoras": sorted(({"chave": t, "nome": nome_transportadora(t, nomes)} for t in transps),
                                          key=lambda x: x["nome"].lower())}
    nome = f"Frete_{inicio}_a_{fim}" + (f"_{re.sub(r'[^\w]', '_', filial)}" if filial else "")
    return _arquivo_relatorio({"pdf": rel.pdf_geral, "xlsx": rel.xlsx_geral}, dados, nome, formato)


# --------------------------------------------------------------------------
# Auditoria de CT-e (pós-fatura)
# --------------------------------------------------------------------------
def _tolerancia(v, padrao=0.10):
    t = _frete().numero(v) if v not in (None, "") else padrao
    if t is None or t < 0:
        raise ErroApp("Tolerância inválida.")
    return round(t, 2)


def listar_auditorias(_):
    with banco() as con:
        linhas = [dict(l) for l in con.execute(
            "SELECT a.*, (SELECT COUNT(*) FROM auditoria_cte c WHERE c.auditoria_id = a.id) AS qtde "
            "FROM auditoria a ORDER BY a.id DESC")]
    for l in linhas:
        l["resumo"] = json.loads(l["resumo"]) if l["resumo"] else None
        if l["resumo"]:
            l["resumo"].pop("grupos", None)
    return {"auditorias": linhas}


def nova_auditoria(dados):
    nome = " ".join(str(dados.get("nome") or "").split())[:120]
    if not nome:
        raise ErroApp("Dê um nome para a auditoria (ex.: número da fatura).")
    with banco() as con:
        cur = con.execute("INSERT INTO auditoria (nome, criado_em, usuario, tolerancia) VALUES (?, ?, ?, ?)",
                          (nome, datetime.now().strftime("%Y-%m-%d %H:%M:%S"), getpass.getuser(),
                           _tolerancia(dados.get("tolerancia"))))
        return {"id": cur.lastrowid}


def enviar_xml_auditoria(params, corpo):
    import auditoria
    aid = _id(params)
    nome = unquote(params.get("nome", "")) or "arquivo.xml"
    ctes, ignorados, erros = auditoria.ler_arquivo(nome, corpo)
    novos = repetidos = 0
    with banco() as con:
        if not con.execute("SELECT 1 FROM auditoria WHERE id = ?", (aid,)).fetchone():
            raise ErroApp("Auditoria não encontrada.")
        ja = {l["chave"] for l in con.execute("SELECT chave FROM auditoria_cte WHERE auditoria_id = ?", (aid,))}
        for c in ctes:
            if c["chave"] in ja:
                repetidos += 1
                continue
            ja.add(c["chave"])
            con.execute("INSERT INTO auditoria_cte (auditoria_id, arquivo, chave, numero, emissao, dados, cobrado) "
                        "VALUES (?, ?, ?, ?, ?, ?, ?)",
                        (aid, c["arquivo"], c["chave"], c["numero"], c["emissao"],
                         json.dumps(c, ensure_ascii=False), c["vtprest"]))
            novos += 1
    return {"novos": novos, "repetidos": repetidos, "ignorados": len(ignorados), "erros": erros}


def processar_auditoria(dados):
    import auditoria
    aid = _id(dados)
    with banco() as con:
        a = con.execute("SELECT * FROM auditoria WHERE id = ?", (aid,)).fetchone()
        if not a:
            raise ErroApp("Auditoria não encontrada.")
        tol = _tolerancia(dados.get("tolerancia"), a["tolerancia"] if a["tolerancia"] is not None else 0.10)
        nome = " ".join(str(dados.get("nome") or "").split())[:120]
        if nome:
            con.execute("UPDATE auditoria SET nome = ? WHERE id = ?", (nome, aid))
        auditoria.processar(con, aid, tol)
    return obter_auditoria({"id": aid})


def _carregar_auditoria(aid):
    import auditoria
    with banco() as con:
        a = con.execute("SELECT * FROM auditoria WHERE id = ?", (aid,)).fetchone()
        if not a:
            raise ErroApp("Auditoria não encontrada.")
        a = dict(a)
        a["resumo"] = json.loads(a["resumo"]) if a["resumo"] else None
        ctes = []
        for l in con.execute("SELECT * FROM auditoria_cte WHERE auditoria_id = ? ORDER BY emissao, numero", (aid,)):
            c = dict(l)
            c["dados"] = json.loads(c["dados"])
            c["resultado"] = json.loads(c["resultado"]) if c["resultado"] else {}
            ctes.append(c)
    return a, auditoria._ordenar(ctes)


def obter_auditoria(params):
    a, ctes = _carregar_auditoria(_id(params))
    return {"auditoria": a, "ctes": ctes}


def equivalencia_auditoria(dados):
    """O usuário aponta que um componente do CT-e corresponde a uma ou mais taxas da tabela.
    Vale para a tabela de frete inteira (todas as auditorias); reprocessa a auditoria aberta."""
    import auditoria
    aid, tid = _id(dados), _id(dados, "tabela_id")
    taxas = [str(t) for t in (dados.get("taxas") or [])]
    with banco() as con:
        if not con.execute("SELECT 1 FROM frete_tabela WHERE id = ?", (tid,)).fetchone():
            raise ErroApp("Tabela de frete não encontrada.")
        try:
            auditoria.salvar_equivalencia(con, tid, str(dados.get("componente") or ""), taxas)
        except ValueError as e:
            raise ErroApp(str(e))
    return processar_auditoria({"id": aid})


def _cte_e_tabela(con, aid, cte_id, tabela_id=None):
    l = con.execute("SELECT dados, resultado FROM auditoria_cte WHERE id = ? AND auditoria_id = ?", (cte_id, aid)).fetchone()
    if not l:
        raise ErroApp("CT-e não encontrado nesta auditoria.")
    c, r = json.loads(l["dados"]), json.loads(l["resultado"] or "{}")
    tid = tabela_id or r.get("tabela_id")
    if not tid:
        raise ErroApp("Este CT-e não foi calculado por nenhuma tabela de frete.")
    t = con.execute("SELECT * FROM frete_tabela WHERE id = ?", (int(tid),)).fetchone()
    if not t:
        raise ErroApp("Tabela de frete não encontrada.")
    return c, t


def listas_auditoria(params):
    """Taxas da tabela que dependem de lista e se o destinatário, remetente e cidades do CT-e estão em cada uma."""
    import auditoria
    with banco() as con:
        c, t = _cte_e_tabela(con, _id(params), _id(params, "cte"))
    regras = json.loads(t["regras"] or "{}")
    listas = {l["id"]: l for l in regras.get("listas", [])}
    taxas = []
    for x in regras.get("taxas", []):
        if x.get("condicao") == "lista" and x.get("lista_id") in listas:
            lst = listas[x["lista_id"]]
            taxas.append({"id": x["id"], "nome": x.get("nome"), "lista_id": lst["id"], "lista": lst["nome"],
                          "membro": auditoria.membros_lista(lst, c)})
    return {"tabela_id": t["id"], "tabela": t["nome"], "taxas": taxas, "alvos": auditoria.alvos_cte(c),
            "rotulos": auditoria.ALVOS_LISTA}


def salvar_listas_auditoria(dados):
    """Inclui/tira o destinatário, remetente ou cidades do CT-e da lista da taxa, grava a tabela e reprocessa."""
    import auditoria
    aid = _id(dados)
    with banco() as con:
        c, t = _cte_e_tabela(con, aid, _id(dados, "cte"), dados.get("tabela_id"))
        regras = json.loads(t["regras"] or "{}")
        taxa = next((x for x in regras.get("taxas", []) if x.get("id") == dados.get("taxa_id")), None)
        if not taxa or taxa.get("condicao") != "lista":
            raise ErroApp("Escolha uma taxa que dependa de lista.")
        lista = next((l for l in regras.get("listas", []) if l.get("id") == taxa.get("lista_id")), None)
        if not lista:
            raise ErroApp("A lista da taxa não existe mais na tabela.")
        mudou = auditoria.alterar_lista(lista, c, {k: bool(v) for k, v in (dados.get("itens") or {}).items()})
        if mudou:
            try:
                regras = _frete().validar_regras(regras)
            except ValueError as e:
                raise ErroApp(str(e))
            con.execute("UPDATE frete_tabela SET regras = ?, atualizado_em = ? WHERE id = ?",
                        (json.dumps(regras, ensure_ascii=False), datetime.now().strftime("%Y-%m-%d %H:%M:%S"), t["id"]))
    r = processar_auditoria({"id": aid})
    r["mudancas"] = mudou
    r["lista"] = lista["nome"]
    return r


def excluir_auditoria(dados):
    aid = _id(dados)
    with banco() as con:
        con.execute("DELETE FROM auditoria_cte WHERE auditoria_id = ?", (aid,))
        con.execute("DELETE FROM auditoria WHERE id = ?", (aid,))
    return {"ok": True}


def exportar_auditoria(params):
    import auditoria
    a, ctes = _carregar_auditoria(_id(params))
    if not a["resumo"]:
        raise ErroApp("Processe a auditoria antes de exportar.")
    sem_acento = unicodedata.normalize("NFKD", a["nome"]).encode("ascii", "ignore").decode()
    nome = re.sub(r"_+", "_", re.sub(r"[^A-Za-z0-9\-.]", "_", f"Auditoria_{sem_acento}")).strip("_")
    memoria = params.get("memoria", "1") != "0"
    if not memoria:
        nome += "_sem_memoria"
    return _arquivo_relatorio({"pdf": lambda d: auditoria.pdf(*d, memoria=memoria),
                               "xlsx": lambda d: auditoria.xlsx(*d, memoria=memoria)},
                              (a, ctes), nome, params.get("formato", "pdf"))


ROTAS_BINARIAS = {  # POST com o arquivo no corpo (sem JSON)
    "/api/romaneio/logo": enviar_logo,
    "/api/transportadora/logo": enviar_logo_transportadora,
    "/api/planilha": enviar_planilha,
    "/api/auditoria/upload": enviar_xml_auditoria,
}


ROTAS = {
    ("GET", "/api/versao"): lambda _: {"versao": VERSAO},
    ("GET", "/api/frete/tabelas"): listar_tabelas_frete,
    ("GET", "/api/frete/tabela"): obter_tabela_frete,
    ("GET", "/api/frete/catalogo"): novo_frete_catalogo,
    ("POST", "/api/frete/tabela/salvar"): salvar_tabela_frete,
    ("POST", "/api/frete/tabela/excluir"): excluir_tabela_frete,
    ("POST", "/api/frete/tabela/duplicar"): duplicar_tabela_frete,
    ("POST", "/api/frete/modelo-sao-miguel"): modelo_frete_sao_miguel,
    ("POST", "/api/frete/simular"): simular_frete,
    ("POST", "/api/frete/cidades"): ler_lista_cidades,
    ("POST", "/api/frete/cidades/ibge"): completar_cidades_ibge,
    ("POST", "/api/frete/cidades/uf"): cidades_da_uf,
    ("GET", "/api/relatorio/frete/romaneio"): relatorio_frete_romaneio,
    ("GET", "/api/relatorio/frete/geral"): relatorio_frete_geral,
    ("GET", "/api/auditorias"): listar_auditorias,
    ("POST", "/api/auditoria/nova"): nova_auditoria,
    ("POST", "/api/auditoria/processar"): processar_auditoria,
    ("GET", "/api/auditoria"): obter_auditoria,
    ("POST", "/api/auditoria/excluir"): excluir_auditoria,
    ("POST", "/api/auditoria/equivalencia"): equivalencia_auditoria,
    ("GET", "/api/auditoria/listas"): listas_auditoria,
    ("POST", "/api/auditoria/listas"): salvar_listas_auditoria,
    ("GET", "/api/auditoria/exportar"): exportar_auditoria,
    ("GET", "/api/cidades"): listar_cidades,
    ("POST", "/api/cidades/incluir"): incluir_cidade,
    ("POST", "/api/cidades/excluir"): excluir_cidade,
    ("GET", "/api/romaneio/config"): romaneio_config,
    ("POST", "/api/romaneio/config"): salvar_romaneio_config,
    ("POST", "/api/romaneio/logo/excluir"): excluir_logo,
    ("GET", "/api/logo"): obter_logo,
    ("GET", "/api/romaneios"): listar_romaneios,
    ("GET", "/api/romaneio/disponiveis"): romaneio_disponiveis,
    ("GET", "/api/romaneio/pendentes"): romaneio_pendentes,
    ("POST", "/api/romaneio/itens"): itens_para_romaneio,
    ("GET", "/api/romaneio/nota-chave"): nota_por_chave,
    ("POST", "/api/romaneio/criar"): criar_romaneio,
    ("GET", "/api/romaneio"): obter_romaneio,
    ("POST", "/api/romaneio/salvar"): salvar_romaneio,
    ("POST", "/api/romaneio/excluir"): excluir_romaneio,
    ("GET", "/api/romaneio/arquivo"): arquivo_romaneio,
    ("POST", "/api/planilha/aplicar"): aplicar_planilha,
    ("POST", "/api/planilha/esquecer"): esquecer_mapeamento,
    ("GET", "/api/config"): obter_config,
    ("POST", "/api/config"): salvar_config,
    ("GET", "/api/filiais"): listar_filiais,
    ("POST", "/api/filial/incluir"): incluir_filial,
    ("POST", "/api/filial/transportadora"): salvar_filial_transportadora,
    ("POST", "/api/limpar-sem-impressao"): limpar_sem_impressao,
    ("GET", "/api/transportadoras"): listar_transportadoras,
    ("POST", "/api/transportadora/salvar"): salvar_transportadora,
    ("POST", "/api/transportadora/logo/excluir"): excluir_logo_transportadora,
    ("GET", "/api/transportadora/logo"): obter_logo_transportadora,
    ("POST", "/api/filial/retirar"): retirar_filial,
    ("GET", "/api/notas"): listar_notas,
    ("POST", "/api/filial"): salvar_filial,
    ("POST", "/api/aprovar"): aprovar,
    ("POST", "/api/remover"): remover,
    ("GET", "/api/removidas"): listar_removidas,
    ("POST", "/api/restaurar"): restaurar,
    ("POST", "/api/limpar-removidas"): limpar_removidas,
    ("GET", "/api/dashboard"): dashboard,
    ("GET", "/api/motivos"): listar_motivos,
    ("POST", "/api/motivos/incluir"): incluir_motivo,
    ("POST", "/api/motivos/editar"): editar_motivo,
    ("POST", "/api/motivos/excluir"): excluir_motivo,
    ("GET", "/api/historico"): historico,
}


# --------------------------------------------------------------------------
# Servidor HTTP
# --------------------------------------------------------------------------
class Handler(BaseHTTPRequestHandler):
    def log_message(self, *args):  # silencia o log de cada requisição
        pass

    def _responder(self, corpo, tipo, status=200, nome_download=None):
        self.send_response(status)
        self.send_header("Content-Type", tipo)
        self.send_header("Content-Length", str(len(corpo)))
        self.send_header("Cache-Control", "no-store")
        if nome_download:
            self.send_header("Content-Disposition",
                             f"attachment; filename=\"{nome_download}\"; filename*=UTF-8''{quote(nome_download)}")
        self.end_headers()
        self.wfile.write(corpo)

    def _json(self, dados, status=200):
        corpo = json.dumps(dados, ensure_ascii=False).encode("utf-8")
        self._responder(corpo, "application/json; charset=utf-8", status)

    def do_GET(self):
        self._rotear("GET")

    def do_POST(self):
        # cabeçalho exigido para impedir que outros sites façam POST nesta página local
        if self.headers.get("X-Requested-With") != "etiquetas":
            return self._json({"erro": "Requisição não permitida."}, 403)
        self._rotear("POST")

    def _rotear(self, metodo):
        url = urlparse(self.path)
        try:
            if metodo == "GET" and url.path in ("/", "/index.html"):
                return self._responder(ARQ_HTML.read_bytes(), "text/html; charset=utf-8")
            params = {k: v[0] for k, v in parse_qs(url.query).items()}
            tamanho = int(self.headers.get("Content-Length") or 0) if metodo == "POST" else 0
            limite = 200 if url.path == "/api/auditoria/upload" else 20  # ZIP de XMLs da fatura pode ser grande
            if tamanho > limite * 1024 * 1024:
                return self._json({"erro": f"Arquivo muito grande (máximo {limite} MB)."}, 413)
            if metodo == "POST" and url.path in ROTAS_BINARIAS:
                resultado = ROTAS_BINARIAS[url.path](params, self.rfile.read(tamanho))
            else:
                rota = ROTAS.get((metodo, url.path))
                if rota is None:
                    return self._json({"erro": "Rota não encontrada."}, 404)
                dados = params if metodo == "GET" else json.loads(self.rfile.read(tamanho) or b"{}")
                resultado = rota(dados)
            if isinstance(resultado, Arquivo):
                return self._responder(resultado.corpo, resultado.tipo, nome_download=resultado.nome)
            self._json(resultado)
        except ErroApp as e:
            self._json({"erro": str(e)}, 400)
        except Exception as e:  # erro inesperado: mostra na tela e no console
            traceback.print_exc()
            self._json({"erro": f"Erro inesperado: {e}"}, 500)


def main():
    try:
        info = preparar_banco()
    except ErroBanco as e:
        print("\nERRO:", e)
        try:
            input("\nTecle Enter para fechar.")  # a janela fica aberta para ler a mensagem
        except EOFError:
            pass
        sys.exit(1)
    print(f"Computador {info['computador']} · banco: {info['caminho']} ({info['regra']})")
    if info["copiado_de"]:
        print(f"Primeira vez neste computador: banco copiado de {info['copiado_de']}.")
    if info["aviso_onedrive"]:
        print("ATENÇÃO: o banco está numa pasta do OneDrive/SharePoint ou ao lado do programa. "
              "Isso gera cópias de conflito; use uma pasta local (veja bancos.ini).")
    iniciar_banco()
    apagados, romaneios = limpar_historico_antigo()
    if apagados or romaneios:
        print(f"Limpeza (mais de {dias_historico()} dias): {apagados} registro(s) de histórico "
              f"e {romaneios} romaneio(s) apagado(s).")
    url = f"http://{HOST}:{PORTA}/"
    try:
        servidor = ThreadingHTTPServer((HOST, PORTA), Handler)
    except OSError:
        print("O programa já está aberto. Abrindo o navegador...")
        webbrowser.open(url)
        return
    print(f"Aprovação de etiquetas rodando em {url}")
    print("Feche esta janela para encerrar o programa.")
    if "--sem-navegador" not in sys.argv:
        threading.Timer(1.0, webbrowser.open, args=(url,)).start()
    try:
        servidor.serve_forever()
    except KeyboardInterrupt:
        pass


if __name__ == "__main__":
    main()
