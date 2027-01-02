"""
Auditoria pós-fatura de CT-e.

Para cada XML de CT-e enviado:
  1. lê o que a transportadora cobrou (vTPrest, componentes, ICMS) e os dados da carga
     (peso, valor, remetente, destinatário, cidade de entrega, NF-e cobertas);
  2. recalcula o frete pela tabela cadastrada (frete.py) do remetente vigente na data
     de emissão do CT-e, com memória de cálculo;
  3. compara total e componentes, com tolerância;
  4. aponta CT-e que deveriam ter sido um só (mesmo dia de emissão, mesmo remetente,
     mesmo destinatário e mesmo endereço de entrega) e quanto se perdeu por isso;
  5. aponta NF-e cobertas por mais de um CT-e, CT-e repetidos e CT-e complementares,
     de anulação ou substitutos (listados para conferência manual).
"""
import io
import json
import re
import unicodedata
import xml.etree.ElementTree as ET
import zipfile
from datetime import datetime

import frete

TIPOS_CTE = {"0": "normal", "1": "complementar", "2": "anulação", "3": "substituto"}
STATUS = {
    "ok": "OK",
    "a_mais": "Cobrado a mais",
    "a_menos": "Cobrado a menos",
    "sem_tabela": "Sem tabela de frete",
    "sem_destino": "Destino fora da tabela",
    "sem_peso": "Sem peso no CT-e",
    "nao_auditavel": "Não auditado (conferir)",
    "duplicado": "CT-e repetido",
    "erro": "Erro",
}


# --------------------------------------------------------------------------
# Banco
# --------------------------------------------------------------------------
def criar_tabelas(con):
    con.executescript("""
        CREATE TABLE IF NOT EXISTS auditoria (
            id            INTEGER PRIMARY KEY AUTOINCREMENT,
            nome          TEXT,        -- ex.: Fatura 12345 São Miguel
            criado_em     TEXT,
            processado_em TEXT,
            usuario       TEXT,
            tolerancia    REAL,        -- R$: diferença aceita por CT-e
            resumo        TEXT         -- JSON com os totais do último processamento
        );
        CREATE TABLE IF NOT EXISTS auditoria_cte (
            id            INTEGER PRIMARY KEY AUTOINCREMENT,
            auditoria_id  INTEGER NOT NULL,
            arquivo       TEXT,
            chave         TEXT,
            numero        TEXT,
            emissao       TEXT,
            dados         TEXT,        -- JSON: o que foi lido do XML
            status        TEXT,
            cobrado       REAL,
            esperado      REAL,        -- frete pela tabela, CT-e sozinho
            diferenca     REAL,        -- cobrado - esperado
            grupo         TEXT,        -- chave do agrupamento quando deveria ter sido um CT-e só
            resultado     TEXT         -- JSON: memória de cálculo, pareamento e avisos
        );
        CREATE INDEX IF NOT EXISTS ix_aud_cte ON auditoria_cte (auditoria_id);
        CREATE TABLE IF NOT EXISTS auditoria_execucao (
            id INTEGER PRIMARY KEY,
            auditoria_id INTEGER NOT NULL,
            processado_em TEXT NOT NULL,
            tolerancia REAL NOT NULL,
            esperado REAL NOT NULL,
            diferenca REAL NOT NULL,
            dados TEXT NOT NULL
        );
        CREATE INDEX IF NOT EXISTS ix_aud_execucao ON auditoria_execucao (auditoria_id, id);
        -- componente do CT-e que corresponde a uma ou mais taxas da tabela (ex.: "TAXAS" = Pedágio + GRIS).
        -- Vale para todos os CT-e auditados com a mesma tabela de frete.
        CREATE TABLE IF NOT EXISTS auditoria_equivalencia (
            tabela_id       INTEGER NOT NULL,
            componente_norm TEXT NOT NULL,   -- nome do componente sem acento/espaços, para comparar
            componente      TEXT,            -- nome como veio no CT-e
            taxas           TEXT,            -- JSON: ids das taxas da tabela ("_icms" = ICMS)
            atualizado_em   TEXT,
            PRIMARY KEY (tabela_id, componente_norm)
        );
    """)


# --------------------------------------------------------------------------
# Leitura do XML do CT-e
# --------------------------------------------------------------------------
def _num(v):
    try:
        return float(v)
    except (TypeError, ValueError):
        return None


def _digitos(s):
    return re.sub(r"\D", "", s or "")


def _norm(s):
    s = unicodedata.normalize("NFKD", s or "").encode("ascii", "ignore").decode()
    return re.sub(r"[^A-Z0-9]", "", s.upper())


def ler_cte(dados):
    """Devolve um dicionário com os dados do CT-e, ou None se o XML não for um CT-e."""
    try:
        raiz = ET.fromstring(dados)
    except ET.ParseError as e:
        raise ValueError(f"XML inválido: {e}")
    for el in raiz.iter():
        if isinstance(el.tag, str) and "}" in el.tag:
            el.tag = el.tag.split("}", 1)[1]
    inf = raiz if raiz.tag == "infCte" else raiz.find(".//infCte")
    if inf is None:
        return None

    def t(caminho, base=inf):
        el = base.find(caminho) if base is not None else None
        return el.text.strip() if el is not None and el.text else ""

    # componentes cobrados
    comps = []
    for c in inf.findall("vPrest/Comp"):
        v = _num(t("vComp", c))
        if v is not None:
            comps.append({"nome": t("xNome", c), "valor": v})

    # ICMS: o primeiro grupo dentro de imp/ICMS (ICMS00, ICMS20, ICMS45, ICMS60, ICMS90, ICMSOutraUF, ICMSSN)
    icms = {"grupo": "", "cst": "", "aliquota": None, "valor": None, "base": None, "red_base": None}
    no = inf.find("imp/ICMS")
    if no is not None and len(no):
        g = list(no)[0]
        icms.update(grupo=g.tag, cst=t("CST", g) or t("CSOSN", g),
                    aliquota=_num(t("pICMS", g) or t("pICMSOutraUF", g)),
                    valor=_num(t("vICMS", g) or t("vICMSOutraUF", g)),
                    base=_num(t("vBC", g) or t("vBCOutraUF", g)),
                    red_base=_num(t("pRedBC", g) or t("pRedBCOutraUF", g)))

    # quantidades da carga: escolhe o peso bruto/real em kg
    medidas = []
    for q in inf.findall("infCTeNorm/infCarga/infQ"):
        unid, tipo, qtd = t("cUnid", q), t("tpMed", q), _num(t("qCarga", q))
        if qtd is None:
            continue
        if unid == "02":  # tonelada
            qtd *= 1000
        medidas.append({"unidade": {"00": "m³", "01": "kg", "02": "kg", "03": "un", "04": "l"}.get(unid, unid),
                        "tipo": tipo, "qtd": qtd})
    pesos = [m for m in medidas if m["unidade"] == "kg"]

    def escolhe(*palavras):
        for m in pesos:
            if any(p in _norm(m["tipo"]) for p in palavras):
                return m
        return None
    peso_m = escolhe("BRUTO", "REAL", "DECLARADO", "AFERIDO") or escolhe("BASE") or (pesos[0] if pesos else None)
    cubado = escolhe("CUBADO")

    # local de entrega: recebedor, se houver; senão o destinatário
    receb = inf.find("receb")
    ent, end_tag = (receb, "enderReceb") if receb is not None else (inf.find("dest"), "enderDest")
    end = ent.find(end_tag) if ent is not None else None

    rem_doc = t("rem/CNPJ") or t("rem/CPF")
    dest_doc = t("dest/CNPJ") or t("dest/CPF")
    return {
        "chave": (inf.get("Id") or "").replace("CTe", ""),
        "numero": t("ide/nCT"), "serie": t("ide/serie"),
        "emissao": t("ide/dhEmi")[:10] or t("ide/dEmi")[:10],
        "tipo": TIPOS_CTE.get(t("ide/tpCTe"), t("ide/tpCTe") or "normal"),
        "emit_cnpj": t("emit/CNPJ"), "emit_nome": t("emit/xNome"),
        "rem_doc": _digitos(rem_doc), "rem_nome": t("rem/xNome"),
        "dest_doc": _digitos(dest_doc), "dest_nome": t("dest/xNome"), "dest_cpf": len(_digitos(dest_doc)) == 11,
        "ent_nome": t("xNome", ent) if ent is not None else "",
        "receb_doc": _digitos(t("receb/CNPJ") or t("receb/CPF")),
        "ent_lgr": t("xLgr", end) if end is not None else "", "ent_nro": t("nro", end) if end is not None else "",
        "ent_cpl": t("xCpl", end) if end is not None else "", "ent_bairro": t("xBairro", end) if end is not None else "",
        "ent_cep": _digitos(t("CEP", end)) if end is not None else "",
        "ent_cmun": t("cMun", end) if end is not None else "",
        "uf_ini": t("ide/UFIni"), "cmun_ini": t("ide/cMunIni"), "cidade_ini": t("ide/xMunIni"),
        "cmun_fim": t("ide/cMunFim"), "cidade_fim": t("ide/xMunFim"), "uf_fim": t("ide/UFFim"),
        "vtprest": _num(t("vPrest/vTPrest")) or 0.0, "vrec": _num(t("vPrest/vRec")),
        "comps": comps, "icms": icms,
        "vcarga": _num(t("infCTeNorm/infCarga/vCarga")),
        "peso": peso_m["qtd"] if peso_m else None, "peso_tipo": peso_m["tipo"] if peso_m else "",
        "peso_cubado": cubado["qtd"] if cubado else None, "medidas": medidas,
        "nfes": [t("chave", n) for n in inf.findall("infCTeNorm/infDoc/infNFe") if t("chave", n)],
        "cstat": t(".//infProt/cStat", raiz) if raiz.find(".//infProt") is not None else "",
        "tomador": _tomador(inf, t),
    }


PAPEIS_TOMADOR = {"0": "remetente", "1": "expedidor", "2": "recebedor", "3": "destinatário", "4": "outro"}


def _tomador(inf, t):
    """Quem paga o frete: {papel, doc, nome}. toma3 aponta uma das partes; toma4 traz outro CNPJ."""
    cod = t("ide/toma3/toma") or t("ide/toma03/toma") or t("ide/toma4/toma") or t("ide/toma4/toma4")
    if not cod:
        return {"papel": "", "doc": "", "nome": ""}
    if cod == "4":
        return {"papel": "outro", "doc": _digitos(t("ide/toma4/CNPJ") or t("ide/toma4/CPF")), "nome": t("ide/toma4/xNome")}
    tag = {"0": "rem", "1": "exped", "2": "receb", "3": "dest"}.get(cod, "")
    return {"papel": PAPEIS_TOMADOR.get(cod, cod), "doc": _digitos(t(f"{tag}/CNPJ") or t(f"{tag}/CPF")),
            "nome": t(f"{tag}/xNome")}


def ler_arquivo(nome, conteudo):
    """XML ou ZIP (com XMLs dentro, em qualquer pasta). Devolve (ctes, ignorados, erros)."""
    ctes, ignorados, erros = [], [], []

    def um(nome_xml, dados):
        try:
            c = ler_cte(dados)
        except ValueError as e:
            erros.append(f"{nome_xml}: {e}")
            return
        if c is None:
            ignorados.append(nome_xml)  # NF-e, evento, outro XML
        elif not c["chave"]:
            erros.append(f"{nome_xml}: CT-e sem chave")
        else:
            c["arquivo"] = nome_xml
            ctes.append(c)

    if nome.lower().endswith(".zip") or conteudo[:2] == b"PK":
        try:
            with zipfile.ZipFile(io.BytesIO(conteudo)) as z:
                for info in z.infolist():
                    if info.filename.lower().endswith(".xml") and not info.is_dir():
                        um(info.filename.split("/")[-1], z.read(info))
        except zipfile.BadZipFile:
            erros.append(f"{nome}: ZIP inválido")
    else:
        um(nome, conteudo)
    return ctes, ignorados, erros


# --------------------------------------------------------------------------
# Processamento
# --------------------------------------------------------------------------
PALAVRAS_GENERICAS = {"FRETE", "TAXA", "SOBRE", "PARA", "ENTREGA", "VALOR", "TOTAL", "QUILO", "ADMINISTRACAO"}
SINONIMOS_TIPO = {
    "kg": ["PESO", "FRETEPESO", "FPESO", "QUILO", "KG"],
    "pct_valor": ["ADVALOREM", "ADVAL", "FRETEVALOR", "FVALOR", "VALOR"],
    "faixa_peso": ["PESO", "FRETEPESO", "FAIXA"],
    "fracao_kg": [], "fracao_valor": [], "fixo": [], "pct_frete": [],
}


def _chaves_taxa(nome, tipo):
    palavras = [_norm(p) for p in re.split(r"[\s()/%\-.,]+", nome or "")]
    chaves = [p for p in palavras if len(p) >= 3 and p not in PALAVRAS_GENERICAS]
    if _norm(nome) in ("TAXA", "TAXAFIXA"):
        chaves += ["TAXA", "DESPACHO", "CTRC", "TXDESP", "COLETA"]
    return chaves + SINONIMOS_TIPO.get(tipo, [])


def memoria_icms(res):
    a = res["icms_aliquota"]
    soma = res.get("soma_base", res["soma"])
    fora = res.get("soma_fora_base") or 0
    regra = f" ({res['icms_regra']})" if res.get("icms_regra") else ""
    nota_fora = f"; fora da base: {frete.br(fora)}" if fora else ""
    if res["icms_modo"] == "dentro":
        return (f"{frete.br(a)}%{regra} por dentro: base {frete.br(soma)} ÷ (1 − {frete.br(a / 100, 4)}) = "
                f"{frete.br(res.get('base_icms', 0))} × {frete.br(a)}%{nota_fora}")
    if res["icms_modo"] == "fora":
        return f"{frete.br(a)}%{regra} por fora: {frete.br(soma)} × {frete.br(a)}%{nota_fora}"
    return f"{frete.br(a)}%{regra} × {frete.br(soma)} (não somado ao total, conforme a tabela){nota_fora}"


def carregar_equivalencias(con, tabela_id):
    """{componente_norm: [ids das taxas]} definidos pelo usuário para a tabela."""
    return {l["componente_norm"]: json.loads(l["taxas"] or "[]") for l in con.execute(
        "SELECT componente_norm, taxas FROM auditoria_equivalencia WHERE tabela_id = ?", (tabela_id,))}


def salvar_equivalencia(con, tabela_id, componente, taxas):
    """Grava (ou apaga, com taxas vazia) qual(is) taxa(s) da tabela o componente do CT-e representa."""
    n = _norm(componente)
    if not n:
        raise ValueError("Componente sem nome.")
    if taxas:
        con.execute("INSERT OR REPLACE INTO auditoria_equivalencia (tabela_id, componente_norm, componente, taxas, "
                    "atualizado_em) VALUES (?, ?, ?, ?, ?)",
                    (tabela_id, n, componente, json.dumps(list(dict.fromkeys(taxas))),
                     datetime.now().strftime("%Y-%m-%d %H:%M:%S")))
    else:
        con.execute("DELETE FROM auditoria_equivalencia WHERE tabela_id = ? AND componente_norm = ?", (tabela_id, n))


def diagnostico_base(res, base_cte):
    """Procura qual taxa, mudada de lado (dentro/fora da base), faz a base calculada bater com a do CT-e."""
    a = (res["icms_aliquota"] or 0) / 100

    def base(soma_base):
        return frete.r2(soma_base / (1 - a)) if res["icms_modo"] == "dentro" and a < 1 else frete.r2(soma_base)
    achados = []
    for i in res["itens"]:
        if not i.get("ativa") or not i.get("valor"):
            continue
        fora = i.get("fora_base_icms")
        nova = res["soma_base"] + (i["valor"] if fora else -i["valor"])
        if abs(base(nova) - base_cte) <= 0.02:
            achados.append(f"{i['nome']} {'DENTRO' if fora else 'FORA'} da base")
    if achados:
        return (" — bate com o CT-e se " + " ou ".join(achados) +
                " (ajuste \"Base do ICMS\" da taxa na tabela, se for a regra)")
    return ""


def parear(itens_calc, tipos, comps, icms_calc, icms_memoria="imposto", icms_cte=None, equivalencias=None):
    """Alinha cada componente cobrado no CT-e com a taxa calculada correspondente (pelo nome).
    Componentes com equivalência definida pelo usuário são comparados com a SOMA das taxas apontadas.
    Sobras dos dois lados ficam em linhas próprias. O ICMS entra como mais uma linha."""
    todos = {i["id"]: i for i in itens_calc}
    calc = [dict(i) for i in itens_calc if i.get("ativa")]
    calc.append({"id": "_icms", "nome": "ICMS", "valor": icms_calc, "memoria": icms_memoria})
    todos["_icms"] = calc[-1]
    tipos = dict(tipos, _icms="icms")
    usados, linhas = set(), []
    equivalencias = equivalencias or {}
    manuais = {}
    for k, comp in enumerate(comps):  # primeiro as equivalências do usuário, para as taxas não irem para outro par
        ids = [i for i in equivalencias.get(_norm(comp["nome"]), []) if i in todos and i not in usados]
        if not ids:
            continue
        usados.update(ids)
        partes = [todos[i] for i in ids]
        ativas = [p for p in partes if p["id"] == "_icms" or p.get("ativa")]
        manuais[k] = {
            "calculado": " + ".join(p["nome"] for p in partes),
            "valor_calc": round(sum(p["valor"] or 0 for p in ativas), 2),
            "memoria": " | ".join(f"{p['nome']}: {p.get('memoria') or ''} = {frete.br(p['valor'] or 0)}"
                                  if p in ativas else f"{p['nome']}: não se aplica" for p in partes),
            "cobrado": comp["nome"], "valor_cobrado": comp["valor"], "ids": ids, "manual": True}
    # ICMS com outro nome (ex.: "OUTROS"): componente de valor igual ao ICMS destacado no CT-e
    tem_nome_icms = any(any(p in _norm(c["nome"]) for p in ("ICMS", "IMPOSTO", "TRIBUTO")) for c in comps)
    if "_icms" not in usados and icms_cte and not tem_nome_icms:
        for k, comp in enumerate(comps):
            if k not in manuais and abs((comp["valor"] or 0) - icms_cte) < 0.005:
                usados.add("_icms")
                manuais[k] = {"calculado": "ICMS", "valor_calc": icms_calc, "memoria": icms_memoria,
                              "cobrado": comp["nome"], "valor_cobrado": comp["valor"], "ids": ["_icms"],
                              "pelo_valor": True}
                break
    for k, comp in enumerate(comps):
        if k in manuais:
            linhas.append(manuais[k])
            continue
        n = _norm(comp["nome"])
        melhor, nota = None, 0
        for c in calc:
            if c["id"] in usados:
                continue
            if c["id"].startswith(frete.PREFIXO_MINIMO):
                # Um complemento não deve tomar o lugar de uma taxa com nome parecido.
                pontos = len(n) if n == _norm(c["nome"]) else 0
                if pontos > nota:
                    melhor, nota = c, pontos
                continue
            if c["id"] == "_icms":
                chaves = ["ICMS", "IMPOSTO", "IMPOSTOS", "TRIBUTO"]
            else:
                chaves = _chaves_taxa(c["nome"], tipos.get(c["id"]))
            pontos = 3 if n == _norm(c["nome"]) else max([len(k) for k in chaves if k and (k in n or n in k)] or [0])
            if pontos > nota:
                melhor, nota = c, pontos
        if melhor:
            usados.add(melhor["id"])
            linhas.append({"calculado": melhor["nome"], "valor_calc": melhor["valor"], "memoria": melhor.get("memoria", ""),
                           "cobrado": comp["nome"], "valor_cobrado": comp["valor"], "ids": [melhor["id"]]})
        else:
            linhas.append({"calculado": "", "valor_calc": None, "memoria": "", "cobrado": comp["nome"],
                           "valor_cobrado": comp["valor"]})
    if "_icms" not in usados and icms_cte is not None:
        # o ICMS não veio como componente: compara com o ICMS destacado no CT-e
        usados.add("_icms")
        linhas.append({"calculado": "ICMS", "valor_calc": icms_calc, "memoria": icms_memoria,
                       "cobrado": "ICMS destacado no CT-e", "valor_cobrado": icms_cte, "ids": ["_icms"], "destacado": True})
    for c in calc:
        if c["id"] not in usados and (c["valor"] or c["id"] != "_icms"):
            linhas.append({"calculado": c["nome"], "valor_calc": c["valor"], "memoria": c.get("memoria", ""),
                           "cobrado": "", "valor_cobrado": None, "ids": [c["id"]]})
    for l in linhas:
        l["diferenca"] = round((l["valor_cobrado"] or 0) - (l["valor_calc"] or 0), 2)
    return linhas


def info_peso(d):
    """Pesos do CT-e a partir das quantidades (infQ): real (bruto/declarado), base de cálculo, cubagem (m³ e kg).
    situacao: 'cubado' (peso base de cálculo maior que o real: cobrado pela cubagem), 'cubagem_informada'
    (tem m³/peso cubado, mas a base é o peso real) ou 'sem_cubagem'."""
    medidas = d.get("medidas") or []
    kg = [m for m in medidas if m.get("unidade") == "kg"]

    def acha(palavras, fora=()):
        for m in kg:
            n = _norm(m.get("tipo"))
            if any(p in n for p in palavras) and not any(p in n for p in fora):
                return m["qtd"]
        return None
    real = acha(("BRUTO", "REAL", "DECLARADO", "AFERIDO", "LIQUIDO", "MERCADORIA"),
                ("BASE", "CUBAD", "CUBAG", "CALCULO", "TAXAD"))
    base = acha(("BASE", "CALCULO", "TAXAD"))
    cub_kg = acha(("CUBAD", "CUBAG"))
    m3 = next((m["qtd"] for m in medidas if m.get("unidade") == "m³" and m.get("qtd")), None)
    if real is None and base is None and cub_kg is None and kg:
        real = kg[0]["qtd"]
    if real is None and base is None and d.get("peso") is not None:
        real = d["peso"]  # auditorias antigas sem medidas
    ref = base if base is not None else cub_kg
    fator_cte = round(ref / m3, 1) if ref and m3 else None
    if base is not None and real is not None and base > real + 0.0005:
        situacao = "cubado"
    elif base is None and cub_kg is not None and real is not None and cub_kg > real + 0.0005:
        situacao = "cubado"
    elif m3 or cub_kg:
        situacao = "cubagem_informada"
    else:
        situacao = "sem_cubagem"
    return {"real": real, "base": base, "cub_kg": cub_kg, "m3": m3, "fator_cte": fator_cte, "situacao": situacao}


def peso_taxado(info, fator_tab):
    """(peso para a tabela, explicação). Com fator de cubagem na tabela: maior entre o peso real e m³ × fator.
    Sem fator: o peso real (ou, sem ele, a base do CT-e)."""
    real = info["real"] if info["real"] is not None else info["base"]
    if real is None and info["cub_kg"] is not None:
        real = info["cub_kg"]
    if real is None:
        return None, ""
    if fator_tab and info["m3"]:
        cub = round(info["m3"] * fator_tab, 3)
        if cub > real:
            return cub, (f"cubado: {frete.br(info['m3'], 4)} m³ × {frete.br(fator_tab, 1)} kg/m³ = {frete.br(cub, 3)} kg "
                         f"(peso real {frete.br(real, 3)} kg)")
        return real, (f"peso real {frete.br(real, 3)} kg (cubagem {frete.br(info['m3'], 4)} m³ × "
                      f"{frete.br(fator_tab, 1)} = {frete.br(cub, 3)} kg é menor)")
    return real, f"peso real {frete.br(real, 3)} kg"


def avisos_cubagem(p):
    """Avisos sobre cubagem comparando o CT-e com a regra da tabela."""
    av = []
    if not p:
        return av
    fator = p.get("fator_tab")
    if p.get("situacao") == "cubado" and not fator:
        av.append(f"CT-e cobrado pela CUBAGEM: base {frete.br(p.get('base') or p.get('cub_kg') or 0, 3)} kg × peso real "
                  f"{frete.br(p.get('real') or 0, 3)} kg"
                  + (f" ({frete.br(p['m3'], 4)} m³, fator {frete.br(p['fator_cte'], 1)} kg/m³)" if p.get("m3") else "")
                  + ". A tabela não tem fator de cubagem: calculado pelo peso real. Cadastre o fator (kg/m³) se o "
                    "contrato permite cubagem.")
    if fator and p.get("fator_cte") and abs(p["fator_cte"] - fator) > 0.5:
        av.append(f"Fator de cubagem do CT-e {frete.br(p['fator_cte'], 1)} kg/m³ × tabela {frete.br(fator, 1)} kg/m³")
    if fator and p.get("base") is not None and p.get("taxado") is not None and abs(p["base"] - p["taxado"]) > 0.5:
        av.append(f"Peso base de cálculo do CT-e {frete.br(p['base'], 3)} kg × peso taxado pela tabela "
                  f"{frete.br(p['taxado'], 3)} kg")
    if fator and p.get("situacao") == "cubado" and not p.get("m3"):
        av.append("CT-e cobrado por peso maior que o real, mas sem a cubagem (m³) no XML para conferir")
    return av


ALVOS_LISTA = {"dest_doc": "CNPJ/CPF do destinatário", "rem_doc": "CNPJ/CPF do remetente",
               "cidade_fim": "Cidade de destino", "cidade_ini": "Cidade de origem"}


def alvos_cte(c):
    """O que pode ser incluído numa lista a partir do CT-e."""
    return {"dest_doc": {"doc": c["dest_doc"], "nome": c["dest_nome"]},
            "rem_doc": {"doc": c["rem_doc"], "nome": c["rem_nome"]},
            "cidade_fim": {"cmun": c["cmun_fim"] or c["ent_cmun"], "nome": c["cidade_fim"], "uf": c["uf_fim"]},
            "cidade_ini": {"cmun": c["cmun_ini"], "nome": c["cidade_ini"], "uf": c["uf_ini"]}}


def _mesma_cidade(x, alvo):
    if x.get("cmun") and alvo.get("cmun"):
        return x["cmun"] == alvo["cmun"]
    return frete.normalizar(x.get("nome")) == frete.normalizar(alvo.get("nome")) and \
        (not x.get("uf") or x["uf"].upper() == (alvo.get("uf") or "").upper())


CAMPO_LISTA = {"dest_doc": "docs_dest", "rem_doc": "docs_rem", "cidade_fim": "cidades", "cidade_ini": "cidades_origem"}


def membros_lista(lista, c):
    """{alvo: está na lista?} para o CT-e."""
    alvos = alvos_cte(c)
    saida = {}
    for alvo, campo in CAMPO_LISTA.items():
        itens = lista.get(campo) or []
        if alvo.endswith("_doc"):
            saida[alvo] = frete.doc_na_lista(itens, alvos[alvo]["doc"])
        else:
            saida[alvo] = any(_mesma_cidade(x, alvos[alvo]) for x in itens)
    return saida


def alterar_lista(lista, c, marcar):
    """Inclui (True) ou tira (False) do CT-e cada alvo informado em marcar. Devolve a lista de mudanças."""
    alvos, mudou = alvos_cte(c), []
    for alvo, quer in marcar.items():
        if alvo not in CAMPO_LISTA:
            continue
        campo, a = CAMPO_LISTA[alvo], alvos[alvo]
        itens = lista.setdefault(campo, [])
        if alvo.endswith("_doc"):
            if not a["doc"]:
                continue
            esta = frete.doc_na_lista(itens, a["doc"])
            if quer and not esta:
                itens.append({"doc": a["doc"], "nome": a["nome"]})
                mudou.append(f"+ {ALVOS_LISTA[alvo]} {a['doc']}")
            elif not quer and esta:
                lista[campo] = [x for x in itens if re.sub(r"\D", "", x.get("doc") or "") != a["doc"]]
                mudou.append(f"− {ALVOS_LISTA[alvo]} {a['doc']}")
        else:
            if not (a["cmun"] or a["nome"]):
                continue
            esta = any(_mesma_cidade(x, a) for x in itens)
            if quer and not esta:
                itens.append({"cmun": a["cmun"], "nome": a["nome"], "uf": a["uf"]})
                mudou.append(f"+ {ALVOS_LISTA[alvo]} {a['nome']}/{a['uf']}")
            elif not quer and esta:
                lista[campo] = [x for x in itens if not _mesma_cidade(x, a)]
                mudou.append(f"− {ALVOS_LISTA[alvo]} {a['nome']}/{a['uf']}")
    return mudou


def _tabela(con, cte):
    """Tabela vigente na emissão do CT-e: pelo remetente (fluxo normal) ou pelo destinatário/recebedor (fluxo
    inverso), e pela transportadora (emitente do CT-e). Devolve (linha, inverso)."""
    return frete.tabela_vigente(con, cte["emissao"], cnpj_nf=cte["rem_doc"],
                                cnpjs_dest=[cte["dest_doc"], cte.get("receb_doc", "")],
                                cnpj_cte=cte.get("emit_cnpj") or "")


def _calcular(con, cte, peso=None, valor=None):
    """Frete pela tabela para os dados do CT-e (ou para peso/valor somados de um grupo).
    No fluxo inverso (frete de entrada) o "destino" da tabela é a ORIGEM do CT-e e a T-CPF olha o remetente."""
    tab, inverso = _tabela(con, cte)
    if not tab:
        return {"status": "sem_tabela", "inverso": False,
                "msg": f"Nenhuma tabela de frete vigente em {_data_br(cte['emissao'])} para o remetente "
                       f"{cte['rem_doc'] or '?'}, destinatário {cte['dest_doc'] or '?'} e transportadora "
                       f"{cte.get('emit_cnpj') or '?'}"}, None
    regras = json.loads(tab["regras"] or "{}")
    fator = frete.numero((regras.get("cubagem") or {}).get("fator"))
    info = info_peso(cte)
    pinfo = {**info, "fator_tab": fator}
    if peso is None:
        peso, pinfo["motivo"] = peso_taxado(info, fator)
    else:
        pinfo["motivo"] = f"peso do grupo {frete.br(peso, 3)} kg"
    pinfo["taxado"] = peso
    if peso is None:
        return {"status": "sem_peso", "inverso": inverso, "peso_info": pinfo,
                "msg": "O CT-e não informa peso em kg (infQ)"}, tab
    if inverso:
        ctx = {"cmun": cte["cmun_ini"], "cidade": cte["cidade_ini"], "uf": cte["uf_ini"],
               "cpf": len(cte["rem_doc"] or "") == 11}
    else:
        ctx = {"cmun": cte["cmun_fim"] or cte["ent_cmun"], "cidade": cte["cidade_fim"], "uf": cte["uf_fim"],
               "cpf": cte["dest_cpf"]}
    ctx.update(uf_ini=cte["uf_ini"], uf_fim=cte["uf_fim"],  # alíquota do ICMS pela rota real do CT-e
               cmun_ini=cte["cmun_ini"], cidade_ini=cte["cidade_ini"],  # listas: cidades de origem/destino e CNPJ/CPF
               cmun_fim=cte["cmun_fim"] or cte["ent_cmun"], cidade_fim=cte["cidade_fim"],
               rem_doc=cte["rem_doc"], dest_doc=cte["dest_doc"])
    valor = (cte["vcarga"] or 0.0) if valor is None else valor
    res = frete.calcular(regras, {**ctx, "peso": peso, "valor": valor})
    res["inverso"] = inverso
    res["peso_info"] = pinfo
    # quanto a cubagem custou: frete pelo peso taxado − frete pelo peso real
    real = info["real"]
    if res["status"] == "ok" and real is not None and peso > real + 0.0005:
        res_real = frete.calcular(regras, {**ctx, "peso": real, "valor": valor})
        if res_real["status"] == "ok":
            pinfo["custo_cubagem"] = round(res["total"] - res_real["total"], 2)
    if res["status"] != "ok" and inverso:
        res["msg"] = f"Fluxo inverso: origem {cte['cidade_ini'] or '?'}/{cte['uf_ini'] or '?'} não está na tabela de frete"
    res["tipos"] = {t["id"]: t["tipo"] for t in regras.get("taxas", [])}
    return res, tab


def _chave_grupo(c):
    """Mesmo dia de emissão + remetente + destinatário + endereço de entrega = um CT-e só."""
    return "|".join([c["emissao"], c["rem_doc"], c["dest_doc"] or _norm(c["dest_nome"]),
                     _norm(c["ent_lgr"]), _norm(c["ent_nro"]), c["ent_cmun"] or _norm(c["cidade_fim"]),
                     c["ent_cep"]])


def processar(con, aud_id, tolerancia):
    """Recalcula toda a auditoria e grava resultados por CT-e e o resumo."""
    linhas = [dict(l) for l in con.execute(
        "SELECT id, dados FROM auditoria_cte WHERE auditoria_id = ? ORDER BY id", (aud_id,))]
    ctes = []
    for l in linhas:
        c = json.loads(l["dados"])
        c["_id"] = l["id"]
        ctes.append(c)

    # CT-e repetido (mesma chave enviada mais de uma vez): só o primeiro conta
    vistos, repetidos = {}, set()
    for c in ctes:
        if c["chave"] in vistos:
            repetidos.add(c["_id"])
        else:
            vistos[c["chave"]] = c["_id"]
    validos = [c for c in ctes if c["_id"] not in repetidos]

    # NF-e cobertas por mais de um CT-e normal
    por_nfe = {}
    for c in validos:
        if c["tipo"] == "normal":
            for n in c["nfes"]:
                por_nfe.setdefault(n, []).append(c["numero"])
    nfe_dup = {n: cts for n, cts in por_nfe.items() if len(cts) > 1}

    resultados, tabelas = {}, {}

    def registrar_tabela(tab):
        tid = tab["id"]
        if tid not in tabelas:
            copia = dict(tab)
            copia["regras"] = json.loads(copia["regras"] or "{}")
            copia["equivalencias"] = carregar_equivalencias(con, tid)
            tabelas[tid] = copia
        return tid

    for c in ctes:
        r = {"avisos": [], "pareamento": [], "itens": [], "grupo": None, "peso_info": info_peso(c)}
        if c["_id"] in repetidos:
            r.update(status="duplicado", esperado=None, msg="Mesma chave já enviada nesta auditoria; não somado.")
        elif c["tipo"] != "normal":
            r.update(status="nao_auditavel", esperado=None,
                     msg=f"CT-e {c['tipo']}: não recalculado pela tabela; conferir o motivo da cobrança.")
        else:
            res, tab = _calcular(con, c)
            r["tabela"] = tab["nome"] if tab else ""
            r["tabela_id"] = registrar_tabela(tab) if tab else None
            r["inverso"] = bool(res.get("inverso"))
            r["peso_info"] = res.get("peso_info") or r["peso_info"]
            if res["status"] != "ok":
                r.update(status=res["status"], esperado=None, msg=res["msg"])
            else:
                dif = round(c["vtprest"] - res["total"], 2)
                r.update(status="ok" if abs(dif) <= tolerancia else ("a_mais" if dif > 0 else "a_menos"),
                         esperado=res["total"], diferenca=dif, msg="", destino=res["destino"],
                         sem_icms=res["soma"], icms_modo=res["icms_modo"], icms_aliquota=res["icms_aliquota"],
                         icms=res["icms"], itens=res["itens"], base_icms=res.get("base_icms"),
                         soma_fora_base=res.get("soma_fora_base") or 0, icms_regra=res.get("icms_regra", ""),
                         pareamento=parear(res["itens"], res["tipos"], c["comps"],
                                           res["icms"] if res["icms_modo"] != "nao" else 0, memoria_icms(res), c["icms"]["valor"],
                                           tabelas[tab["id"]]["equivalencias"]))
                r["avisos"] += res.get("avisos", [])
                ic = c["icms"]
                if ic["aliquota"] is not None and res["icms_modo"] != "nao" and \
                        abs((ic["aliquota"] or 0) - (res["icms_aliquota"] or 0)) > 0.001:
                    r["avisos"].append(f"Alíquota de ICMS no CT-e {frete.br(ic['aliquota'])}% × "
                                       f"tabela {frete.br(res['icms_aliquota'])}% ({res.get('icms_regra', '')})")
                if ic["base"] is not None and res["icms_modo"] != "nao" and \
                        abs(ic["base"] - (res.get("base_icms") or 0)) > max(tolerancia, 0.01):
                    r["avisos"].append(f"Base do ICMS no CT-e {frete.br(ic['base'])} × tabela "
                                       f"{frete.br(res.get('base_icms') or 0)}" + diagnostico_base(res, ic["base"]))
                for p in r["pareamento"]:
                    if p.get("pelo_valor"):
                        r["avisos"].append(f"Componente \"{p['cobrado']}\" tratado como ICMS (mesmo valor do ICMS "
                                           f"destacado no CT-e)")
                ponta = c["uf_fim"] if r["inverso"] else c["uf_ini"]  # no fluxo inverso a "origem" da tabela é o destino
                if tab and tab["origem_uf"] and ponta and tab["origem_uf"].upper() != ponta.upper():
                    r["avisos"].append(f"{'Destino' if r['inverso'] else 'Origem'} do CT-e {ponta} diferente da origem "
                                       f"da tabela {tab['origem_uf']}")
                r["avisos"] += avisos_cubagem(res.get("peso_info") or {})
            for n in c["nfes"]:
                if n in nfe_dup:
                    r["avisos"].append(f"NF-e {n[25:34].lstrip('0')} (chave …{n[-8:]}) também está no(s) CT-e "
                                       f"{', '.join(x for x in nfe_dup[n] if x != c['numero'])}")
            if c["cstat"] and c["cstat"] != "100":
                r["avisos"].append(f"Situação do CT-e no XML: cStat {c['cstat']} (100 = autorizado)")
        resultados[c["_id"]] = r

    # CT-e que deveriam ter sido um só
    grupos = {}
    for c in validos:
        if c["tipo"] == "normal":
            grupos.setdefault(_chave_grupo(c), []).append(c)
    resumo_grupos = []
    for chave, membros in grupos.items():
        if len(membros) < 2:
            continue
        ind = [resultados[m["_id"]] for m in membros]
        g = {"chave": chave, "ctes": [m["numero"] for m in membros], "dest_nome": membros[0]["dest_nome"],
             "cidade": membros[0]["cidade_fim"], "uf": membros[0]["uf_fim"], "emissao": membros[0]["emissao"],
             "cobrado": round(sum(m["vtprest"] for m in membros), 2),
             "peso": round(sum((resultados[m["_id"]].get("peso_info") or {}).get("real") or m["peso"] or 0
                               for m in membros), 3),
             "valor": round(sum(m["vcarga"] or 0 for m in membros), 2)}
        fator = (ind[0].get("peso_info") or {}).get("fator_tab")
        m3s = [(r.get("peso_info") or {}).get("m3") for r in ind]
        if fator and all(m3s):
            g["peso"] = max(g["peso"], round(sum(m3s) * fator, 3))  # cubagem da carga consolidada
        if all(r.get("esperado") is not None for r in ind):
            junto = dict(membros[0])
            res, tab = _calcular(con, junto, peso=g["peso"], valor=g["valor"])
            if res["status"] == "ok":
                g.update(esperado_separados=round(sum(r["esperado"] for r in ind), 2), esperado_agrupado=res["total"],
                         tabela_id=registrar_tabela(tab),
                         itens=res["itens"], sem_icms=res["soma"], icms=res["icms"], icms_aliquota=res["icms_aliquota"])
                g["perda"] = round(g["esperado_separados"] - g["esperado_agrupado"], 2)
                g["diferenca"] = round(g["cobrado"] - g["esperado_agrupado"], 2)
        resumo_grupos.append(g)
        for m in membros:
            resultados[m["_id"]]["grupo"] = chave
            resultados[m["_id"]]["avisos"].insert(0, f"Deveria estar num CT-e só com o(s) CT-e "
                                                     f"{', '.join(x for x in g['ctes'] if x != m['numero'])} "
                                                     f"(mesmo dia, destinatário e endereço de entrega)")

    # grava por CT-e
    for c in ctes:
        r = resultados[c["_id"]]
        con.execute("UPDATE auditoria_cte SET status = ?, cobrado = ?, esperado = ?, diferenca = ?, grupo = ?, "
                    "resultado = ? WHERE id = ?",
                    (r["status"], c["vtprest"], r.get("esperado"), r.get("diferenca"), r.get("grupo"),
                     json.dumps(r, ensure_ascii=False), c["_id"]))

    # resumo
    normais = [c for c in validos if c["tipo"] == "normal"]
    calculados = [c for c in normais if resultados[c["_id"]].get("esperado") is not None]
    cobrado_calc = round(sum(c["vtprest"] for c in calculados), 2)
    esperado_ind = round(sum(resultados[c["_id"]]["esperado"] for c in calculados), 2)
    perda = round(sum(g.get("perda") or 0 for g in resumo_grupos), 2)
    contagem = {}
    for c in ctes:
        s = resultados[c["_id"]]["status"]
        contagem[s] = contagem.get(s, 0) + 1
    resumo = {
        "ctes": len(ctes), "validos": len(validos), "repetidos": len(repetidos), "calculados": len(calculados),
        "cobrado_total": round(sum(c["vtprest"] for c in validos), 2),
        "cobrado_calculados": cobrado_calc,
        "esperado_separados": esperado_ind,
        "dif_tarifa": round(cobrado_calc - esperado_ind, 2),
        "perda_agrupamento": perda,
        "esperado": round(esperado_ind - perda, 2),
        "diferenca": round(cobrado_calc - esperado_ind + perda, 2),
        "a_mais": round(sum(resultados[c["_id"]]["diferenca"] for c in calculados
                            if resultados[c["_id"]]["status"] == "a_mais"), 2),
        "a_menos": round(sum(resultados[c["_id"]]["diferenca"] for c in calculados
                             if resultados[c["_id"]]["status"] == "a_menos"), 2),
        "contagem": contagem, "grupos": resumo_grupos,
        "nfe_duplicadas": [{"nfe": n, "ctes": cts} for n, cts in nfe_dup.items()],
        "nao_auditaveis": round(sum(c["vtprest"] for c in validos if c["tipo"] != "normal"), 2),
        "sem_calculo": round(sum(c["vtprest"] for c in normais if resultados[c["_id"]].get("esperado") is None), 2),
        "tolerancia": tolerancia,
    }
    processado_em = datetime.now().isoformat(sep=" ", timespec="seconds")
    historico = {
        "tabelas": list(tabelas.values()),
        "ctes": [
            {"id": c["_id"], "numero": c["numero"], "chave": c["chave"], "cobrado": c["vtprest"],
             **{k: resultados[c["_id"]].get(k) for k in ("tabela_id", "esperado", "diferenca", "status", "inverso")}}
            for c in ctes
        ],
        "resumo": resumo,
    }
    con.execute(
        "INSERT INTO auditoria_execucao (auditoria_id, processado_em, tolerancia, esperado, diferenca, dados) "
        "VALUES (?, ?, ?, ?, ?, ?)",
        (aud_id, processado_em, tolerancia, resumo["esperado"], resumo["diferenca"],
         json.dumps(historico, ensure_ascii=False)),
    )
    con.execute("UPDATE auditoria SET processado_em = ?, tolerancia = ?, resumo = ? WHERE id = ?",
                (processado_em, tolerancia, json.dumps(resumo, ensure_ascii=False), aud_id))
    return resumo


# --------------------------------------------------------------------------
# Exportação (PDF e Excel)
# --------------------------------------------------------------------------
def _data_br(s):
    return f"{s[8:10]}/{s[5:7]}/{s[:4]}" if s and len(s) >= 10 else (s or "")


def _ordenar(ctes):
    peso = {"a_mais": 0, "a_menos": 1, "sem_destino": 2, "sem_tabela": 3, "sem_peso": 4, "nao_auditavel": 5,
            "erro": 6, "ok": 7, "duplicado": 8}
    return sorted(ctes, key=lambda c: (peso.get(c["status"], 9), -abs(c.get("diferenca") or 0), c["numero"] or ""))


SIT_CUBAGEM = {"cubado": "CUBADO (cobrado pela cubagem)", "cubagem_informada": "cubagem informada, cobrado pelo peso real",
               "sem_cubagem": "não cubado"}


def _pi(c):
    return (c.get("resultado") or {}).get("peso_info") or {}


def texto_cubagem(p):
    partes = [f"Cubagem: {SIT_CUBAGEM.get(p.get('situacao'), '—')}"]
    if p.get("real") is not None:
        partes.append(f"peso real {frete.br(p['real'], 3)} kg")
    if p.get("m3"):
        partes.append(f"{frete.br(p['m3'], 4)} m³")
    if p.get("base") is not None:
        partes.append(f"peso base de cálculo no CT-e {frete.br(p['base'], 3)} kg")
    if p.get("fator_cte"):
        partes.append(f"fator do CT-e {frete.br(p['fator_cte'], 1)} kg/m³")
    if p.get("motivo"):
        partes.append(f"tabela: {p['motivo']}")
    if p.get("custo_cubagem"):
        partes.append(f"a cubagem acrescentou {frete.brl(p['custo_cubagem'])}")
    return " · ".join(partes)


def _tomador_txt(d):
    t = d.get("tomador") or {}
    if not t.get("papel"):
        return ""
    return f"{t['papel']}: {t.get('nome') or t.get('doc') or ''}"


def _situacao(c):
    r = c["resultado"]
    s = STATUS.get(c["status"], c["status"])
    if c["status"] in ("a_mais", "a_menos", "ok") and r.get("grupo"):
        s += " · deveria ser agrupado"
    return s


def pdf(aud, ctes, memoria=True):
    import auditoria_exportacao as R
    res = aud["resumo"] or {}
    doc = R._PDF(f"Auditoria de frete · {aud['nome']}",
                 f"{res.get('ctes', 0)} CT-e · tolerância {R.brl(aud['tolerancia'])} por CT-e · "
                 f"processada em {_data_br(aud['processado_em'] or '')} {(aud['processado_em'] or '')[11:16]}",
                 f"Auditoria {aud['nome']}")
    doc.indicadores([("Cobrado (CT-e calculados)", R.brl(res.get("cobrado_calculados"))),
                     ("Deveria ser (tabela + agrupamento)", R.brl(res.get("esperado"))),
                     ("Diferença de tarifa", R.brl(res.get("dif_tarifa"))),
                     ("Perda por não agrupar", R.brl(res.get("perda_agrupamento"))),
                     ("Diferença total", R.brl(res.get("diferenca")))])
    cont = res.get("contagem", {})
    doc.indicadores([("CT-e lidos", str(res.get("ctes", 0))), ("Conferem", str(cont.get("ok", 0))),
                     ("Cobrados a mais", str(cont.get("a_mais", 0))), ("Cobrados a menos", str(cont.get("a_menos", 0))),
                     ("Sem cálculo / não auditados", str(res.get("ctes", 0) - res.get("calculados", 0)))])
    normais = [c for c in ctes if c["dados"]["tipo"] == "normal" and c["status"] != "duplicado"]
    cob = sum(c["cobrado"] for c in normais)
    com_nf = [c for c in normais if c["dados"]["vcarga"]]
    com_kg = [c for c in normais if c["dados"]["peso"]]
    nf, kg = sum(c["dados"]["vcarga"] for c in com_nf), sum(c["dados"]["peso"] for c in com_kg)
    doc.indicadores([("Ticket médio por CT-e", R.brl(cob / len(normais)) if normais else "—"),
                     ("% NF (frete ÷ NFs)", R.pct(sum(c["cobrado"] for c in com_nf), nf)),
                     ("Frete por kg", R.brl(sum(c["cobrado"] for c in com_kg) / kg) if kg else "—"),
                     ("Peso médio por CT-e", f"{R.num(kg / len(com_kg), 1)} kg" if com_kg else "—"),
                     ("ICMS cobrado", R.brl(sum((c["dados"]["icms"]["valor"] or 0) for c in normais)))])
    doc.nota("Diferença total = (cobrado − tabela, CT-e por CT-e) + perda por não agrupar. "
             f"Fora da conta: {R.brl(res.get('sem_calculo'))} em CT-e sem cálculo (sem tabela, destino ou peso) e "
             f"{R.brl(res.get('nao_auditaveis'))} em CT-e complementares/substitutos/anulação.")

    cols = [("CT-e", 14, "C"), ("Emissão", 21, "C"), ("Destinatário", 52, "L"), ("Cidade/UF", 36, "L"),
            ("Peso kg", 16, "R"), ("Valor NF", 22, "R"), ("Cobrado", 20, "R"), ("% NF", 13, "R"), ("Tabela", 20, "R"),
            ("Diferença", 20, "R"), ("Situação", 44, "L")]

    def linha(c):
        d = c["dados"]
        return [d["numero"], _data_br(d["emissao"]), d["dest_nome"], f"{d['cidade_fim']}/{d['uf_fim']}",
                R.num(d["peso"], 1), R.brl(d["vcarga"]), R.brl(c["cobrado"]), R.pct(c["cobrado"], d["vcarga"] or 0),
                R.brl(c["esperado"]),
                R.brl(c["diferenca"]) if c["diferenca"] is not None else "—", _situacao(c)]

    div = [c for c in ctes if c["status"] in ("a_mais", "a_menos")]
    if div:
        doc.secao(f"CT-e com diferença acima da tolerância ({len(div)})")
        doc.tabela(cols, [linha(c) for c in div],
                   total=["", "", "", "", "", "", R.brl(sum(c["cobrado"] for c in div)), "",
                          R.brl(sum(c["esperado"] for c in div)), R.brl(sum(c["diferenca"] for c in div)), ""])
    grupos = res.get("grupos") or []
    if grupos:
        doc.secao(f"CT-e que deveriam ter sido um só ({len(grupos)} caso{"s" if len(grupos) > 1 else ""})")
        doc.tabela([("Emissão", 21, "C"), ("Destinatário", 50, "L"), ("Cidade/UF", 32, "L"), ("CT-e", 30, "L"),
                    ("Peso kg", 16, "R"), ("Valor NF", 22, "R"), ("Cobrado", 22, "R"), ("Tabela separados", 30, "R"),
                    ("Tabela agrupado", 30, "R"), ("Perda", 22, "R")],
                   [[_data_br(g["emissao"]), g["dest_nome"], f"{g['cidade']}/{g['uf']}", ", ".join(g["ctes"]),
                     R.num(g["peso"], 1), R.brl(g["valor"]), R.brl(g["cobrado"]), R.brl(g.get("esperado_separados")),
                     R.brl(g.get("esperado_agrupado")), R.brl(g.get("perda"))] for g in grupos],
                   total=["", "", "", "", "", "", R.brl(sum(g["cobrado"] for g in grupos)),
                          R.brl(sum(g.get("esperado_separados") or 0 for g in grupos)),
                          R.brl(sum(g.get("esperado_agrupado") or 0 for g in grupos)),
                          R.brl(sum(g.get("perda") or 0 for g in grupos))])
    sem = [c for c in ctes if c["esperado"] is None]
    if sem:
        doc.secao(f"CT-e não recalculados ({len(sem)})")
        doc.tabela([("CT-e", 14, "C"), ("Emissão", 21, "C"), ("Tipo", 20, "L"), ("Destinatário", 56, "L"),
                    ("Cidade/UF", 36, "L"), ("Cobrado", 22, "R"), ("Motivo", 110, "L")],
                   [[c["dados"]["numero"], _data_br(c["dados"]["emissao"]), c["dados"]["tipo"], c["dados"]["dest_nome"],
                     f"{c['dados']['cidade_fim']}/{c['dados']['uf_fim']}", R.brl(c["cobrado"]),
                     c["resultado"].get("msg") or STATUS.get(c["status"])] for c in sem])
    if res.get("nfe_duplicadas"):
        doc.secao("NF-e cobradas em mais de um CT-e")
        doc.tabela([("Chave da NF-e", 120, "L"), ("NF", 30, "C"), ("CT-e", 80, "L")],
                   [[n["nfe"], n["nfe"][25:34].lstrip("0"), ", ".join(n["ctes"])] for n in res["nfe_duplicadas"]],
                   esticar=False)

    if not memoria:
        doc.nota("Relatório sem memória de cálculo. Gere com memória para ver, CT-e por CT-e, cada taxa da tabela "
                 "ao lado do componente cobrado.")
        return doc.bytes()
    doc.pdf.add_page()
    doc.fonte(13, True)
    doc.pdf.cell(0, 8, doc.txt("Memória de cálculo por CT-e"), new_x="LMARGIN", new_y="NEXT")
    for c in ctes:
        d, r = c["dados"], c["resultado"]
        doc.espaco(30)
        doc.pdf.ln(1)
        doc.fonte(9.5, True)
        doc.pdf.cell(0, 6, doc.caber(
            f"CT-e {d['numero']} · {_data_br(d['emissao'])} · {d['dest_nome']} · {d['cidade_fim']}/{d['uf_fim']} · "
            f"{R.num(d['peso'], 3)} kg · NF {R.brl(d['vcarga'])} · {_situacao(c)}", doc.largura),
            new_x="LMARGIN", new_y="NEXT")
        if _pi(c).get("situacao") != "sem_cubagem" or _pi(c).get("motivo"):
            doc.nota(texto_cubagem(_pi(c)))
        if r.get("pareamento"):
            lin = [[(p["calculado"] or "—") + (" (apontado)" if p.get("manual") else ""), p["memoria"], R.brl(p["valor_calc"]), p["cobrado"] or "—",
                    R.brl(p["valor_cobrado"]), R.brl(p["diferenca"]) if p["diferenca"] else ""] for p in r["pareamento"]]
            doc.tabela([("Tabela: taxa", 40, "L"), ("Memória de cálculo", 117, "L"), ("Calculado", 24, "R"),
                        ("CT-e: componente", 40, "L"), ("Cobrado", 24, "R"), ("Diferença", 24, "R")], lin,
                       total=[f"Total ({r.get('tabela', '')})",
                              f"sem ICMS {R.brl(r['sem_icms'])} · base ICMS {R.brl(r.get('base_icms'))} × "
                              f"{R.num(r['icms_aliquota'], 2)}% "
                              f"{'por dentro' if r['icms_modo'] == 'dentro' else 'por fora' if r['icms_modo'] == 'fora' else 'fora do total'}"
                              f" · CT-e: base {R.brl(c['dados']['icms']['base'])} × {R.num(c['dados']['icms']['aliquota'], 2)}%"
                              f" · destino {r.get('destino', '')}",
                              R.brl(c["esperado"]), "vTPrest", R.brl(c["cobrado"]), R.brl(c["diferenca"])],
                       alt=5.6)
        elif r.get("msg"):
            doc.nota(r["msg"])
        for a in r.get("avisos", []):
            doc.nota("⚠ " + a if doc.unicode else "! " + a)
    return doc.bytes()


def xlsx(aud, ctes, memoria=True):
    import auditoria_exportacao as R
    xl = R._xl()
    res = aud["resumo"] or {}
    wb = xl["Workbook"]()
    ws = wb.active
    ws.title = "Resumo"
    F = xl["Font"]
    ws["A1"] = f"Auditoria de frete · {aud['nome']}"
    ws["A1"].font = F(bold=True, size=14)
    ws["A2"] = f"Tolerância R$ {aud['tolerancia']:.2f} por CT-e · processada em {aud['processado_em']}"
    ws["A2"].font = F(color="666666")
    itens = [("CT-e lidos", res.get("ctes"), "n"), ("CT-e recalculados pela tabela", res.get("calculados"), "n"),
             ("Cobrado (todos os CT-e)", res.get("cobrado_total"), "R$"),
             ("Cobrado (CT-e recalculados)", res.get("cobrado_calculados"), "R$"),
             ("Tabela, CT-e por CT-e", res.get("esperado_separados"), "R$"),
             ("Diferença de tarifa", res.get("dif_tarifa"), "R$"),
             ("   a mais", res.get("a_mais"), "R$"), ("   a menos", res.get("a_menos"), "R$"),
             ("Perda por não agrupar", res.get("perda_agrupamento"), "R$"),
             ("Deveria ser (tabela + agrupamento)", res.get("esperado"), "R$"),
             ("Diferença total", res.get("diferenca"), "R$"),
             ("Sem cálculo (sem tabela/destino/peso)", res.get("sem_calculo"), "R$"),
             ("Complementares/substitutos/anulação", res.get("nao_auditaveis"), "R$")]
    for i, (rot, v, fmt) in enumerate(itens, start=4):
        ws.cell(row=i, column=1, value=rot)
        c = ws.cell(row=i, column=2, value=v)
        c.number_format = R.FORMATOS[fmt]
        if rot in ("Diferença total", "Deveria ser (tabela + agrupamento)"):
            ws.cell(row=i, column=1).font = F(bold=True)
            c.font = F(bold=True)
    ws.column_dimensions["A"].width = 40
    ws.column_dimensions["B"].width = 18
    r = len(itens) + 5
    for s, n in sorted((res.get("contagem") or {}).items()):
        ws.cell(row=r, column=1, value=STATUS.get(s, s))
        ws.cell(row=r, column=2, value=n)
        r += 1

    ws = wb.create_sheet("CT-e")
    R._planilha(xl, ws, "CT-e auditados", "", [
        ("CT-e", "t", 10), ("Série", "t", 6), ("Emissão", "data", 11), ("Tipo", "t", 12), ("Chave", "t", 46),
        ("Remetente", "t", 30), ("Destinatário", "t", 32), ("CNPJ/CPF", "t", 17), ("Tomador", "t", 26), ("Cidade", "t", 18),
        ("UF", "t", 5), ("NF-e", "n", 6), ("Peso real kg", "kg", 11), ("Cubagem", "t", 22), ("m³", "t", 8),
        ("Peso base CT-e kg", "kg", 12), ("Peso taxado tabela kg", "kg", 12), ("Custo da cubagem", "R$", 12),
        ("Valor NF", "R$", 14), ("Cobrado", "R$", 14), ("% NF", "%", 8), ("Base ICMS CT-e", "R$", 13), ("ICMS CT-e %", "%", 9),
        ("ICMS CT-e", "R$", 12), ("Tabela", "R$", 14), ("Base ICMS tabela", "R$", 13), ("ICMS tabela %", "%", 9),
        ("ICMS tabela", "R$", 12),
        ("Diferença", "R$", 13), ("Situação", "t", 30), ("Tabela de frete", "t", 28), ("Destino", "t", 9),
        ("Avisos", "t", 60), ("Arquivo", "t", 30)],
        [[c["dados"]["numero"], c["dados"]["serie"], c["dados"]["emissao"], c["dados"]["tipo"], c["dados"]["chave"],
          c["dados"]["rem_nome"], c["dados"]["dest_nome"], c["dados"]["dest_doc"], _tomador_txt(c["dados"]),
          c["dados"]["cidade_fim"], c["dados"]["uf_fim"], len(c["dados"]["nfes"]), _pi(c).get("real"),
          SIT_CUBAGEM.get(_pi(c).get("situacao"), ""), _pi(c).get("m3"), _pi(c).get("base"), _pi(c).get("taxado"),
          _pi(c).get("custo_cubagem"), c["dados"]["vcarga"], c["cobrado"],
          round(100 * c["cobrado"] / c["dados"]["vcarga"], 2) if c["dados"]["vcarga"] else None, c["dados"]["icms"]["base"], c["dados"]["icms"]["aliquota"],
          c["dados"]["icms"]["valor"], c["esperado"], c["resultado"].get("base_icms"), c["resultado"].get("icms_aliquota"),
          c["resultado"].get("icms"), c["diferenca"], _situacao(c), c["resultado"].get("tabela"),
          c["resultado"].get("destino"), " | ".join(c["resultado"].get("avisos") or [c["resultado"].get("msg") or ""]),
          c["arquivo"]] for c in ctes])

    if memoria:
        ws = wb.create_sheet("Memória")
        linhas = []
        for c in ctes:
            r = c["resultado"]
            for p in r.get("pareamento") or []:
                linhas.append([c["dados"]["numero"], p["calculado"] + (" (apontado)" if p.get("manual") else ""), p["memoria"], p["valor_calc"], p["cobrado"],
                               p["valor_cobrado"], p["diferenca"]])
            if r.get("pareamento"):
                linhas.append([c["dados"]["numero"], "TOTAL", f"sem ICMS {r['sem_icms']:.2f} · base ICMS "
                               f"{(r.get('base_icms') or 0):.2f} × {r['icms_aliquota']}% ({r['icms_modo']}; "
                               f"{r.get('icms_regra', '')}) · CT-e: base {c['dados']['icms']['base']} × "
                               f"{c['dados']['icms']['aliquota']}%", c["esperado"], "vTPrest", c["cobrado"], c["diferenca"]])
            elif r.get("msg"):
                linhas.append([c["dados"]["numero"], "", r["msg"], None, "vTPrest", c["cobrado"], None])
        R._planilha(xl, ws, "Memória de cálculo", "Uma linha por taxa: o que a tabela dá × o que o CT-e cobrou", [
            ("CT-e", "t", 10), ("Taxa (tabela)", "t", 26), ("Memória de cálculo", "t", 70), ("Calculado", "R$", 14),
            ("Componente (CT-e)", "t", 26), ("Cobrado", "R$", 14), ("Diferença", "R$", 13)], linhas, total=False)

    ws = wb.create_sheet("Agrupamento")
    grupos = res.get("grupos") or []
    R._planilha(xl, ws, "CT-e que deveriam ter sido um só",
                "Mesmo dia de emissão, remetente, destinatário e endereço de entrega", [
                    ("Emissão", "data", 11), ("Destinatário", "t", 32), ("Cidade", "t", 18), ("UF", "t", 5),
                    ("CT-e", "t", 24), ("Qtde CT-e", "n", 9), ("Peso kg", "kg", 11), ("Valor NF", "R$", 14),
                    ("Cobrado", "R$", 14), ("Tabela separados", "R$", 16), ("Tabela agrupado", "R$", 16),
                    ("Perda", "R$", 13)],
                [[g["emissao"], g["dest_nome"], g["cidade"], g["uf"], ", ".join(g["ctes"]), len(g["ctes"]), g["peso"],
                  g["valor"], g["cobrado"], g.get("esperado_separados"), g.get("esperado_agrupado"), g.get("perda")]
                 for g in grupos])
    if res.get("nfe_duplicadas"):
        ws = wb.create_sheet("NF-e em 2+ CT-e")
        R._planilha(xl, ws, "NF-e cobradas em mais de um CT-e", "", [
            ("Chave da NF-e", "t", 48), ("NF", "t", 10), ("CT-e", "t", 30)],
            [[n["nfe"], n["nfe"][25:34].lstrip("0"), ", ".join(n["ctes"])] for n in res["nfe_duplicadas"]], total=False)
    return R._salvar(wb)
