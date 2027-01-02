#!/usr/bin/env python3
"""
Auditoria de frete de CT-e com servidor local, interface HTML e SQLite.

Uso: python app.py (ou Iniciar.bat, que instala as bibliotecas se faltarem).
"""
import configparser
import getpass
import json
import os
import re
import shutil
import socket
import sqlite3
import sys
import threading
import traceback
import unicodedata
import webbrowser
from contextlib import contextmanager
from datetime import datetime
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import parse_qs, quote, unquote, urlparse

import auditoria
import cotacao
import frete
import municipios
from auditoria_exportacao import DependenciaFaltando

HOST, PORTA = "127.0.0.1", 8765
VERSAO = "2026.11.25-3"  # precisa ser igual à do index.html (avisa se só um dos arquivos foi trocado)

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
ARQ_HTML = PASTA_RECURSOS / "index.html"


class ErroApp(Exception):
    """Erro com mensagem para mostrar ao usuário."""


class Arquivo:
    """Resposta binária (PDF ou Excel) em vez de JSON."""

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
    Formato (seção = nome do computador; [padrao] vale para os demais):
        [padrao]
        banco = %LOCALAPPDATA%\\EtiquetasNFe\\etiquetas.db
        [BR16W005]
        banco = C:\\EtiquetasNFe\\etiquetas.db"""
    pc = nome_computador()
    info = {"computador": pc, "caminho": _expandir(BANCO_PADRAO), "regra": "padrão do programa",
            "erro": ""}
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
    global ARQ_BANCO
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
    ARQ_BANCO = destino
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
            """
        )
        # Atualiza somente a tabela de frete. Os dados dos fluxos antigos ficam no banco.
        colunas = {c["name"] for c in con.execute("PRAGMA table_info(frete_tabela)")}
        novas = {"cnpjs_nf": "TEXT", "cnpjs_cte": "TEXT", "inverso": "INTEGER", "fluxo": "TEXT"}
        for coluna, tipo in novas.items():
            if coluna not in colunas:
                con.execute(f"ALTER TABLE frete_tabela ADD COLUMN {coluna} {tipo}")
        # Tabelas antigas guardavam apenas um CNPJ emitente e uma flag de frete de entrada.
        for t in con.execute("SELECT id, emit_cnpj FROM frete_tabela WHERE cnpjs_nf IS NULL").fetchall():
            con.execute("UPDATE frete_tabela SET cnpjs_nf = ?, cnpjs_cte = COALESCE(cnpjs_cte, '[]'), "
                        "inverso = COALESCE(inverso, 0) WHERE id = ?",
                        (json.dumps([t["emit_cnpj"]] if t["emit_cnpj"] else []), t["id"]))
        con.execute("UPDATE frete_tabela SET fluxo = CASE WHEN inverso = 1 THEN 'destinatario' ELSE 'emitente' END "
                    "WHERE fluxo IS NULL OR fluxo = ''")
        auditoria.criar_tabelas(con)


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


# --------------------------------------------------------------------------
# Tabelas de frete (cadastro e simulação)
# --------------------------------------------------------------------------
def listar_tabelas_frete(_):
    hoje = datetime.now().strftime("%Y-%m-%d")
    with banco() as con:
        linhas = [dict(l) for l in con.execute(
            "SELECT id, nome, transportadora, emit_cnpj, cnpjs_nf, cnpjs_cte, inverso, fluxo, origem_uf, vig_inicio, vig_fim, "
            "regras, atualizado_em FROM frete_tabela ORDER BY nome, vig_inicio DESC")]
    for l in linhas:
        l["cnpjs_nf"] = json.loads(l["cnpjs_nf"] or "[]")
        l["cnpjs_cte"] = json.loads(l["cnpjs_cte"] or "[]")
        l["fluxo"] = frete.fluxo_da_tabela(l)
        regras = json.loads(l.pop("regras") or "{}")
        l["destinos"] = len(regras.get("destinos", []))
        l["taxas"] = len(regras.get("taxas", []))
        l["vigente"] = l["vig_inicio"] <= hoje and (not l["vig_fim"] or l["vig_fim"] >= hoje)
    return {"tabelas": linhas}


def _catalogo():
    f = frete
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
    t["fluxo"] = frete.fluxo_da_tabela(t)
    return {"tabela": t, **_catalogo()}


def novo_frete_catalogo(_):
    return _catalogo()


def salvar_tabela_frete(dados):
    nome = " ".join(str(dados.get("nome") or "").split())[:100]
    if not nome:
        raise ErroApp("Informe o nome da tabela.")
    try:
        cnpjs_nf = frete.ler_cnpjs(dados.get("cnpjs_nf") if "cnpjs_nf" in dados else dados.get("emit_cnpj"))
        cnpjs_cte = frete.ler_raizes(dados.get("cnpjs_cte"))
    except ValueError as e:
        raise ErroApp(str(e))
    fluxo = dados.get("fluxo") or ("destinatario" if dados.get("inverso") else "emitente")
    if fluxo not in frete.FLUXOS:
        raise ErroApp("Fluxo inválido.")
    inverso = 1 if fluxo == "destinatario" else 0
    inicio = _data_iso(dados.get("vig_inicio") or "")
    fim = _data_iso(dados["vig_fim"]) if dados.get("vig_fim") else ""
    if fim and fim < inicio:
        raise ErroApp("O fim da vigência é anterior ao início.")
    try:
        regras = frete.validar_regras(dados.get("regras") or {})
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
            fx = frete.fluxo_da_tabela(x)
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
    meta, regras = frete.modelo_sao_miguel()
    with banco() as con:
        tid = con.execute(
            "INSERT INTO frete_tabela (nome, transportadora, emit_cnpj, cnpjs_nf, cnpjs_cte, inverso, origem_uf, "
            "vig_inicio, vig_fim, regras, atualizado_em, fluxo) VALUES (?, ?, ?, ?, '[]', 0, ?, ?, '', ?, ?, 'emitente')",
            (meta["nome"], meta["transportadora"], meta["emit_cnpj"], json.dumps(meta["cnpjs_nf"]), meta["origem_uf"],
             datetime.now().strftime("%Y-%m-%d"), json.dumps(frete.validar_regras(regras), ensure_ascii=False),
             datetime.now().strftime("%Y-%m-%d %H:%M:%S"))).lastrowid
    return {"id": tid}


def simular_frete(dados):
    """Calcula com as regras da tela (mesmo sem salvar), para conferir a tabela."""
    f = frete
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
    return {"cidades": frete.ler_lista_cidades(dados.get("texto") or "")}


def cidades_da_uf(dados):
    """Todas as cidades de uma UF, para montar uma lista de cidades do frete."""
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
    texto = dados.get("texto") or ""
    if len(texto.splitlines()) > 3000:
        raise ErroApp("Lista muito grande: envie no máximo 3.000 linhas por vez.")
    with banco() as con:
        return municipios.resolver(con, texto)



# --------------------------------------------------------------------------


# --------------------------------------------------------------------------
# Auditoria de CT-e (pós-fatura)
# --------------------------------------------------------------------------
def _tolerancia(v, padrao=0.10):
    t = frete.numero(v) if v not in (None, "") else padrao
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
    aid = _id(dados)
    with banco() as con:
        con.execute("BEGIN IMMEDIATE")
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


def historico_auditoria(params):
    aid = _id(params)
    with banco() as con:
        execucoes = con.execute(
            "SELECT id, processado_em, tolerancia, esperado, diferenca FROM auditoria_execucao "
            "WHERE auditoria_id = ? ORDER BY id DESC", (aid,)
        )
        return {"execucoes": [dict(execucao) for execucao in execucoes]}


def obter_execucao_auditoria(params):
    with banco() as con:
        row = con.execute(
            "SELECT dados FROM auditoria_execucao WHERE auditoria_id = ? AND id = ?",
            (_id(params), _id(params, "execucao")),
        ).fetchone()
    if not row:
        raise ErroApp("Processamento não encontrado nesta auditoria.")
    return json.loads(row["dados"])


def equivalencia_auditoria(dados):
    """O usuário aponta que um componente do CT-e corresponde a uma ou mais taxas da tabela.
    Vale para a tabela de frete inteira (todas as auditorias); reprocessa a auditoria aberta."""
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
                regras = frete.validar_regras(regras)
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
        con.execute("DELETE FROM auditoria_execucao WHERE auditoria_id = ?", (aid,))
        con.execute("DELETE FROM auditoria WHERE id = ?", (aid,))
    return {"ok": True}


def exportar_auditoria(params):
    a, ctes = _carregar_auditoria(_id(params))
    if not a["resumo"]:
        raise ErroApp("Processe a auditoria antes de exportar.")
    sem_acento = unicodedata.normalize("NFKD", a["nome"]).encode("ascii", "ignore").decode()
    nome = re.sub(r"_+", "_", re.sub(r"[^A-Za-z0-9\-.]", "_", f"Auditoria_{sem_acento}")).strip("_")
    memoria = params.get("memoria", "1") != "0"
    if not memoria:
        nome += "_sem_memoria"
    try:
        if params.get("formato") == "xlsx":
            return Arquivo(auditoria.xlsx(a, ctes, memoria=memoria),
                           "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                           nome + ".xlsx")
        return Arquivo(auditoria.pdf(a, ctes, memoria=memoria), "application/pdf", nome + ".pdf")
    except DependenciaFaltando as e:
        raise ErroApp(str(e)) from e


def importar_entregas(params, corpo):
    try:
        return cotacao.importar(params.get("nome", ""), corpo, params.get("aba", ""))
    except ValueError as e:
        raise ErroApp(str(e)) from e


def calcular_cotacoes(dados):
    try:
        with banco() as con:
            return cotacao.calcular(con, dados)
    except ValueError as e:
        raise ErroApp(str(e)) from e


ROTAS_BINARIAS = {  # POST com o arquivo no corpo (sem JSON)
    "/api/auditoria/upload": enviar_xml_auditoria,
    "/api/cotacao/importar": importar_entregas,
}


ROTAS = {
    ("GET", "/api/versao"): lambda _: {"versao": VERSAO},
    ("POST", "/api/cotacao/calcular"): calcular_cotacoes,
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
    ("GET", "/api/auditorias"): listar_auditorias,
    ("POST", "/api/auditoria/nova"): nova_auditoria,
    ("POST", "/api/auditoria/processar"): processar_auditoria,
    ("GET", "/api/auditoria"): obter_auditoria,
    ("GET", "/api/auditoria/historico"): historico_auditoria,
    ("GET", "/api/auditoria/execucao"): obter_execucao_auditoria,
    ("POST", "/api/auditoria/excluir"): excluir_auditoria,
    ("POST", "/api/auditoria/equivalencia"): equivalencia_auditoria,
    ("GET", "/api/auditoria/listas"): listas_auditoria,
    ("POST", "/api/auditoria/listas"): salvar_listas_auditoria,
    ("GET", "/api/auditoria/exportar"): exportar_auditoria,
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
            if metodo == "GET" and url.path == "/cotacao.js":
                return self._responder((PASTA_RECURSOS / "cotacao.js").read_bytes(), "text/javascript; charset=utf-8")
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
    url = f"http://{HOST}:{PORTA}/"
    try:
        servidor = ThreadingHTTPServer((HOST, PORTA), Handler)
    except OSError:
        print("O programa já está aberto. Abrindo o navegador...")
        if "--sem-navegador" not in sys.argv:
            webbrowser.open(url)
        return
    print(f"Auditoria de frete de CT-e rodando em {url}")
    print("Feche esta janela para encerrar o programa.")
    if "--sem-navegador" not in sys.argv:
        threading.Timer(1.0, webbrowser.open, args=(url,)).start()
    try:
        servidor.serve_forever()
    except KeyboardInterrupt:
        pass


if __name__ == "__main__":
    main()
