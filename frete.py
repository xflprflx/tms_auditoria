"""
Cálculo de frete por CT-e a partir de uma tabela de frete cadastrada.

Uma tabela tem:
  - emitente (CNPJ), UF de origem e vigência (início e fim opcional);
  - destinos: cada um vale para uma UF inteira ou para uma lista de cidades
    (a lista vence a UF quando a cidade está nela);
  - taxas: cada uma com um tipo de cálculo, uma condição para ser cobrada e valores
    padrão que podem ser trocados por destino;
  - ICMS: por dentro, por fora ou fora do total, com alíquota padrão e por UF de destino.

Tudo isso fica em `regras` (um dicionário, guardado como JSON no banco):

  {"icms": {"modo": "dentro" | "fora" | "nao", "padrao": 12, "ufs": {"PR": 19.5},
            "regra": "uf_destino" | "rota", "interestadual": null (automático 12%/7%) ou %},
   (cada taxa: "base_icms": "dentro" | "fora" | "condicional" com "base_cond": {ufs_ini, ufs_fim, rota};
    fora da base = não entra na base do ICMS e é somada ao total depois do imposto)
   "listas": [{"id": "l1", "nome": "SP1", "cidades": [{"cmun": "3550308", "nome": "São Paulo", "uf": "SP"}]}],
   "destinos": [{"id": "d1", "nome": "PR", "tipo": "uf", "uf": "PR"},
                {"id": "d2", "nome": "SP1", "tipo": "lista", "lista_id": "l1"}],
   "taxas": [{"id": "t1", "nome": "Frete peso", "tipo": "kg", "n": null, "condicao": "sempre", "lista_id": null,
              "padrao": {"valor": 0.598, "min": null, "max": null, "faixas": ""},
              "por_destino": {"d1": {"valor": 0.581}}}]}

Tipos de taxa (o "valor" de cada destino significa):
  fixo          R$ por CT-e
  kg            R$ por kg de peso
  pct_valor     % do valor das NFs
  fracao_kg     R$ a cada N kg ou fração (N em "n")
  fracao_valor  R$ a cada N reais de NF ou fração (N em "n")
  faixa_peso    faixas "até kg: R$" (em "faixas"); "valor" = R$/kg acima da última faixa
  pct_frete     % sobre a soma das outras taxas (ex.: TDE)
Condições: sempre | cpf (destinatário pessoa física) | lista (cidade numa lista) | manual.
O cálculo aceita ajustes opcionais para ligar taxas manuais ou desligar taxas condicionais.
"""
import json
import math
import re
import unicodedata
from decimal import ROUND_HALF_UP, Decimal


def r2(v):
    """Arredonda dinheiro como na calculadora: meio centavo para cima (2,985 -> 2,99)."""
    return float(Decimal(str(v)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))

TIPOS = {
    "fixo": "Valor fixo por CT-e (R$)",
    "kg": "Por kg (R$/kg)",
    "pct_valor": "% do valor da NF",
    "fracao_kg": "A cada N kg ou fração (R$)",
    "fracao_valor": "A cada N R$ de NF ou fração (R$)",
    "faixa_peso": "Faixas de peso",
    "pct_frete": "% sobre o frete",
}
CONDICOES = {
    "sempre": "Sempre",
    "cpf": "Destinatário CPF",
    "lista": "Na lista (cidade ou CNPJ/CPF)",
    "manual": "Só quando marcada no CT-e",
}
MODOS_ICMS = {"dentro": "Por dentro (embutido)", "fora": "Por fora (somado)", "nao": "Não incluir no total"}


def numero(v):
    """Aceita 1.234,56 / 1234,56 / 1234.56 / números. Vazio = None."""
    if v is None or v == "":
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace("R$", "").replace("%", "").replace(" ", "")
    if not s:
        return None
    if "," in s:
        s = s.replace(".", "").replace(",", ".")
    try:
        return float(s)
    except ValueError:
        raise ValueError(f"Número inválido: {v}")


def brl(v):
    s = f"{v:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
    return f"R$ {s}"


def br(v, casas=2):
    return f"{v:,.{casas}f}".replace(",", "X").replace(".", ",").replace("X", ".")


def normalizar(s):
    s = unicodedata.normalize("NFKD", s or "").encode("ascii", "ignore").decode()
    return re.sub(r"[^A-Z0-9]", "", s.upper())


def ler_faixas(texto):
    """"10:25,00 20:30,00 50:0,90/kg" -> [{"ate": 10, "valor": 25.0, "por_kg": False}, ...] em ordem de peso."""
    faixas = []
    for parte in re.split(r"[;\s]+", (texto or "").strip()):
        if not parte:
            continue
        if ":" not in parte:
            raise ValueError(f"Faixa inválida \"{parte}\": use até_kg:valor, por exemplo 10:25,00")
        ate, valor = parte.split(":", 1)
        por_kg = valor.lower().endswith("/kg")
        faixas.append({"ate": numero(ate), "valor": numero(valor[:-3] if por_kg else valor), "por_kg": por_kg})
    return sorted(faixas, key=lambda f: f["ate"])


def cidade_na_lista(lista, cmun, cidade, uf):
    for c in (lista or {}).get("cidades", []):
        if c.get("cmun") and cmun and c["cmun"] == cmun:
            return True
        if c.get("nome") and normalizar(c["nome"]) == normalizar(cidade) and \
                (not c.get("uf") or c["uf"].upper() == (uf or "").upper()):
            return True
    return False


def doc_na_lista(docs, doc):
    d = re.sub(r"\D", "", doc or "")
    return bool(d) and any(re.sub(r"\D", "", x.get("doc") or "") == d for x in docs or [])


def na_lista(lista, ctx):
    """(está?, motivo) para a condição "na lista" de uma taxa. A lista pode ter:
    cidades (destino do CT-e), cidades_origem (origem do CT-e), docs_dest (CNPJ/CPF do destinatário)
    e docs_rem (CNPJ/CPF do remetente). Basta um bater."""
    if not lista:
        return False, ""
    nome = lista.get("nome") or "lista"
    cm_f = ctx.get("cmun_fim") or ctx.get("cmun")
    cid_f = ctx.get("cidade_fim") or ctx.get("cidade")
    uf_f = ctx.get("uf_fim") or ctx.get("uf")
    if cidade_na_lista(lista, cm_f, cid_f, uf_f):
        return True, f"cidade de destino {cid_f or cm_f}/{uf_f} na lista {nome}"
    if ctx.get("cmun_ini") or ctx.get("cidade_ini"):
        if cidade_na_lista({"cidades": lista.get("cidades_origem")}, ctx.get("cmun_ini"), ctx.get("cidade_ini"),
                           ctx.get("uf_ini")):
            return True, f"cidade de origem {ctx.get('cidade_ini') or ctx.get('cmun_ini')}/{ctx.get('uf_ini')} na lista {nome}"
    if doc_na_lista(lista.get("docs_dest"), ctx.get("dest_doc")):
        return True, f"destinatário {ctx.get('dest_doc')} na lista {nome}"
    if doc_na_lista(lista.get("docs_rem"), ctx.get("rem_doc")):
        return True, f"remetente {ctx.get('rem_doc')} na lista {nome}"
    return False, ""


def ler_lista_docs(texto):
    """Um CNPJ/CPF por linha, opcionalmente com nome: "12.345.678/0001-90 Loja X" ou "12345678000190;Loja X"."""
    docs, vistos = [], set()
    for linha in (texto or "").splitlines():
        m = re.match(r"\s*([\d./\-\s]{11,20})[\s;,\-–]*(.*)$", linha)
        if not m:
            continue
        d = re.sub(r"\D", "", m.group(1))
        if len(d) not in (11, 14) or d in vistos:
            continue
        vistos.add(d)
        docs.append({"doc": d, "nome": m.group(2).strip()})
    return docs


def ler_lista_cidades(texto):
    """Uma cidade por linha: "3550308", "São Paulo/SP", "São Paulo;SP" ou "3550308;São Paulo;SP"."""
    cidades = []
    for linha in (texto or "").splitlines():
        linha = linha.strip()
        if not linha:
            continue
        partes = [p.strip() for p in re.split(r"[;\t/]", linha) if p.strip()]
        c = {"cmun": "", "nome": "", "uf": ""}
        for p in partes:
            if re.fullmatch(r"\d{7}", p):
                c["cmun"] = p
            elif re.fullmatch(r"[A-Za-z]{2}", p) and c["nome"]:
                c["uf"] = p.upper()
            else:
                c["nome"] = p
        cidades.append(c)
    return cidades


def achar_destino(regras, cmun, cidade, uf):
    listas = {l["id"]: l for l in regras.get("listas", [])}
    destinos = regras.get("destinos", [])
    for d in destinos:  # lista de cidades vence a UF
        if d.get("tipo") == "lista" and cidade_na_lista(listas.get(d.get("lista_id")), cmun, cidade, uf):
            return d
    for d in destinos:
        if d.get("tipo") == "uf" and (d.get("uf") or "").upper() == (uf or "").upper():
            return d
    return None


def parametros(taxa, destino_id):
    p = dict(taxa.get("padrao") or {})
    for k, v in ((taxa.get("por_destino") or {}).get(destino_id) or {}).items():
        if v not in (None, ""):
            p[k] = v
    return p


def _calcular_taxa(t, p, ctx, base_frete):
    """Devolve (valor, memória) ou (None, motivo) quando a taxa não tem valor para este destino."""
    tipo, peso, vnf = t.get("tipo"), ctx["peso"], ctx["valor"]
    valor = numero(p.get("valor"))
    if tipo == "faixa_peso":
        faixas = ler_faixas(p.get("faixas"))
        if not faixas:
            return None, "sem faixas para este destino"
        for f in faixas:
            if peso <= f["ate"]:
                if f["por_kg"]:
                    return f["valor"] * peso, f"faixa até {br(f['ate'], 0)} kg: {br(peso, 3)} kg × {br(f['valor'], 3)}"
                return f["valor"], f"faixa até {br(f['ate'], 0)} kg"
        ult = faixas[-1]
        base = ult["valor"] * ult["ate"] if ult["por_kg"] else ult["valor"]
        exc = (peso - ult["ate"]) * (valor or 0)
        return base + exc, (f"acima de {br(ult['ate'], 0)} kg: faixa {br(base)} + "
                            f"{br(peso - ult['ate'], 3)} kg × {br(valor or 0, 3)}")
    if valor is None:
        return None, "sem valor para este destino"
    n = numero(t.get("n")) or 0
    if tipo == "fixo":
        return valor, "valor fixo por CT-e"
    if tipo == "kg":
        return valor * peso, f"{br(peso, 3)} kg × {br(valor, 3)}"
    if tipo == "pct_valor":
        return vnf * valor / 100, f"{br(valor, 2)}% × {brl(vnf)}"
    if tipo == "fracao_kg":
        n = n or 100
        q = max(1, math.ceil(peso / n - 1e-9)) if peso > 0 else 1
        return q * valor, f"{q} × fração de {br(n, 0)} kg × {br(valor)}"
    if tipo == "fracao_valor":
        if not n:
            return None, "informe o N (a cada quantos R$)"
        q = max(1, math.ceil(vnf / n - 1e-9))
        return q * valor, f"{q} × fração de {brl(n)} × {br(valor)}"
    if tipo == "pct_frete":
        return base_frete * valor / 100, f"{br(valor, 2)}% × {brl(base_frete)} (frete)"
    return None, f"tipo desconhecido: {tipo}"


def calcular(regras, ctx, ajustes=None):
    """ctx = {cmun, cidade, uf, peso (kg), valor (R$ das NFs), cpf (bool)}.
    ajustes = {"off": [ids de taxas desligadas], "on": [ids de taxas manuais ligadas]}."""
    ajustes = ajustes or {}
    desligadas, ligadas = set(ajustes.get("off") or []), set(ajustes.get("on") or [])
    destino = achar_destino(regras, ctx.get("cmun"), ctx.get("cidade"), ctx.get("uf"))
    if not destino:
        return {"status": "sem_destino",
                "msg": f"Destino {ctx.get('cidade') or '?'}/{ctx.get('uf') or '?'} não está na tabela de frete"}
    listas = {l["id"]: l for l in regras.get("listas", [])}
    itens, base, avisos = [], 0.0, []
    taxas = regras.get("taxas", [])
    complementos = []
    for fase in (1, 2):  # % sobre o frete por último, sobre a soma das demais
        if fase == 2:
            complementos = _complementos_minimos(regras, itens)
            itens.extend(complementos)
            base += sum(i["valor"] for i in complementos)
        for t in taxas:
            if (t.get("tipo") == "pct_frete") != (fase == 2):
                continue
            cond = t.get("condicao") or "sempre"
            if cond == "sempre":
                auto = True
            elif cond == "cpf":
                auto = bool(ctx.get("cpf"))
            elif cond == "lista":
                auto, motivo_lista = na_lista(listas.get(t.get("lista_id")), ctx)
            else:
                auto = False
            ativa = (auto and t["id"] not in desligadas) or (not auto and t["id"] in ligadas)
            item = {"id": t["id"], "nome": t.get("nome") or "Taxa", "condicao": cond, "automatica": auto,
                    "ativa": ativa, "opcional": cond != "sempre", "valor": 0.0, "memoria": "",
                    "lista_id": t.get("lista_id") if cond == "lista" else None,
                    "motivo": motivo_lista if cond == "lista" and auto else ""}
            if not ativa:
                # taxas condicionais aparecem desligadas, para o usuário poder ligar/desligar no CT-e
                if cond != "sempre" or t["id"] in desligadas:
                    item["memoria"] = ("desligada neste CT-e" if auto else
                                       "manual: marque para cobrar" if cond == "manual" else
                                       "não está na lista" if cond == "lista" else "não se aplica a este CT-e")
                    itens.append(item)
                continue
            p = parametros(t, destino["id"])
            try:
                v, memoria = _calcular_taxa(t, p, ctx, base)
            except ValueError as e:
                v, memoria = None, str(e)
            if v is None:
                item.update(ativa=False, memoria=memoria)
                if cond != "sempre" or "inválid" in memoria or "informe" in memoria:
                    itens.append(item)
                if "inválid" in memoria or "informe" in memoria:
                    avisos.append(f"{item['nome']}: {memoria}")
                continue
            minimo, maximo = numero(p.get("min")), numero(p.get("max"))
            if minimo is not None and v < minimo:
                memoria += f" = {br(v)} → mínimo {br(minimo)}"
                v = minimo
            elif maximo is not None and v > maximo:
                memoria += f" = {br(v)} → máximo {br(maximo)}"
                v = maximo
            item["valor"] = r2(v)
            item["memoria"] = memoria + (f" ({item['motivo']})" if item.get("motivo") else "")
            itens.append(item)
            if fase == 1:
                base += item["valor"]
    soma = r2(sum(i["valor"] for i in itens if i["ativa"]))
    # taxas fora da base do ICMS (ex.: pedágio, quando a regra se aplica) são somadas depois do imposto
    fora_base = {}
    for t in [*taxas, *complementos]:
        fora, motivo = fora_da_base(t, ctx)
        if fora:
            fora_base[t["id"]] = motivo
    soma_fora = r2(sum(i["valor"] for i in itens if i["ativa"] and i["id"] in fora_base))
    soma_base = r2(soma - soma_fora)
    for i in itens:
        i["fora_base_icms"] = i["id"] in fora_base
        if i["id"] in fora_base and i["ativa"]:
            i["memoria"] = (i["memoria"] + " · " if i["memoria"] else "") + fora_base[i["id"]]

    icms_cfg = regras.get("icms") or {}
    modo = icms_cfg.get("modo") or "nao"
    aliquota, origem_aliq = aliquota_icms(icms_cfg, ctx)
    if aliquota is None:
        aliquota = 0.0
        if modo != "nao":
            avisos.append(f"Alíquota de ICMS não cadastrada ({origem_aliq})")
    a = aliquota / 100
    if modo == "dentro" and a < 1:
        base_icms = r2(soma_base / (1 - a))
        icms = r2(base_icms - soma_base)
        total = r2(base_icms + soma_fora)
    elif modo == "fora":
        base_icms = soma_base
        icms = r2(soma_base * a)
        total = r2(soma + icms)
    else:
        base_icms = soma_base
        icms = r2(soma_base * a)
        total = soma
    return {"status": "ok", "destino": destino.get("nome"), "itens": itens, "soma": soma,
            "soma_base": soma_base, "soma_fora_base": soma_fora, "base_icms": base_icms,
            "icms_modo": modo, "icms_aliquota": aliquota, "icms_regra": origem_aliq, "icms": icms, "total": total,
            "avisos": avisos}


PREFIXO_MINIMO = "_minimo_grupo:"


def _complementos_minimos(regras, itens):
    valores = {i["id"]: i["valor"] for i in itens if i["ativa"]}
    complementos = []
    for grupo in regras.get("minimos_grupo", []):
        aplicaveis = [valores[tid] for tid in grupo["taxas"] if tid in valores]
        if not aplicaveis:
            continue
        subtotal = r2(sum(aplicaveis))
        diferenca = r2(grupo["minimo"] - subtotal)
        if diferenca > 0:
            complementos.append({
                "id": PREFIXO_MINIMO + grupo["id"],
                "nome": "Complemento de mínimo · " + grupo["nome"],
                "ativa": True,
                "valor": diferenca,
                "base_icms": grupo["base_icms"],
                "memoria": f"Mínimo {brl(grupo['minimo'])} − subtotal do grupo {brl(subtotal)}",
            })
    return complementos


def _validar_minimos_grupo(grupos, taxas):
    if not isinstance(grupos, list):
        raise ValueError("minimos_grupo deve ser uma lista.")
    tipos = {t["id"]: t["tipo"] for t in taxas}
    ids, usadas, saida = set(), set(), []
    for grupo in grupos:
        if not isinstance(grupo, dict):
            raise ValueError("Cada mínimo de grupo deve ser um objeto.")
        gid, nome = grupo.get("id"), str(grupo.get("nome") or "").strip()
        if not isinstance(gid, str) or not re.fullmatch(r"[A-Za-z0-9_-]+", gid) or gid in ids or not nome:
            raise ValueError("Cada mínimo de grupo precisa de nome e ID único (letras, números, hífen ou sublinhado).")
        membros = grupo.get("taxas")
        if (not isinstance(membros, list) or len(membros) < 2
                or any(not isinstance(t, str) or t not in tipos for t in membros)
                or len(set(membros)) != len(membros)):
            raise ValueError(f"{nome}: informe pelo menos duas taxas válidas e distintas.")
        if usadas.intersection(membros) or any(tipos[t] == "pct_frete" for t in membros):
            raise ValueError(f"{nome}: uma taxa só pode pertencer a um grupo, e % sobre o frete não pode integrar o mínimo.")
        minimo = numero(grupo.get("minimo"))
        if minimo is None or not math.isfinite(minimo) or minimo <= 0 or r2(minimo) <= 0:
            raise ValueError(f"{nome}: informe um mínimo de pelo menos R$ 0,01.")
        base_icms = grupo.get("base_icms", "dentro")
        if base_icms not in ("dentro", "fora"):
            raise ValueError(f"{nome}: use 'dentro' ou 'fora' na base do ICMS do complemento.")
        ids.add(gid)
        usadas.update(membros)
        saida.append({"id": gid, "nome": nome, "taxas": membros, "minimo": r2(minimo), "base_icms": base_icms})
    return saida


BASES_ICMS = {"dentro": "Na base do ICMS", "fora": "Fora da base do ICMS", "condicional": "Fora da base só se..."}
ROTAS = {"": "qualquer rota", "interna": "só CT-e dentro da mesma UF", "interestadual": "só CT-e entre UFs"}


def _ufs(v):
    if isinstance(v, str):
        v = re.split(r"[\s,;/]+", v)
    return [u.strip().upper() for u in (v or []) if re.fullmatch(r"[A-Za-z]{2}", (u or "").strip())]


def fora_da_base(taxa, ctx):
    """(fora?, explicação) da taxa em relação à base do ICMS.
    base_icms: dentro (padrão) | fora | condicional. Na condicional, fica fora quando TODAS as condições preenchidas
    batem: UF de início do CT-e na lista, UF de fim na lista, tipo de rota (interna/interestadual)."""
    modo = taxa.get("base_icms") or ("fora" if taxa.get("fora_base_icms") else "dentro")
    if modo == "fora":
        return True, "fora da base do ICMS"
    if modo != "condicional":
        return False, ""
    c = taxa.get("base_cond") or {}
    ini = (ctx.get("uf_ini") or "").upper()
    fim = (ctx.get("uf_fim") or ctx.get("uf") or "").upper()
    ufs_ini, ufs_fim, rota = _ufs(c.get("ufs_ini")), _ufs(c.get("ufs_fim")), c.get("rota") or ""
    partes = []
    if ufs_ini:
        if ini not in ufs_ini:
            return False, ""
        partes.append(f"início {ini}")
    if ufs_fim:
        if fim not in ufs_fim:
            return False, ""
        partes.append(f"fim {fim}")
    if rota:
        if not ini or not fim or (rota == "interna") != (ini == fim):
            return False, ""
        partes.append("interna" if rota == "interna" else "interestadual")
    return True, "fora da base do ICMS" + (f" ({', '.join(partes)})" if partes else "")


# alíquota interestadual (Resolução do Senado 22/1989): 7% saindo do Sul/Sudeste (menos ES) para N, NE, CO e ES;
# 12% nos demais casos
SUL_SUDESTE_SEM_ES = {"PR", "SC", "RS", "SP", "RJ", "MG"}
REGRAS_ICMS = {"uf_destino": "Pela UF de destino do CT-e",
               "rota": "Pela rota do CT-e (mesma UF = interna; UFs diferentes = interestadual)"}


def aliquota_interestadual(uf_ini, uf_fim):
    return 7.0 if uf_ini in SUL_SUDESTE_SEM_ES and uf_fim not in SUL_SUDESTE_SEM_ES else 12.0


def aliquota_icms(icms_cfg, ctx):
    """(alíquota %, explicação). ctx pode trazer uf_ini/uf_fim (rota real do CT-e); sem elas usa ctx['uf'].
    - uf_destino: alíquota cadastrada para a UF de destino do CT-e (ou a padrão);
    - rota: mesma UF = alíquota interna cadastrada para a UF (ou a padrão);
            UFs diferentes = interestadual informada na tabela ou, em branco, 12% / 7% conforme a regra do Senado."""
    ufs = icms_cfg.get("ufs") or {}
    uf_fim = (ctx.get("uf_fim") or ctx.get("uf") or "").upper()
    uf_ini = (ctx.get("uf_ini") or "").upper()
    padrao = numero(icms_cfg.get("padrao"))
    if (icms_cfg.get("regra") or "uf_destino") == "rota" and uf_ini and uf_fim:
        if uf_ini == uf_fim:
            a = numero(ufs.get(uf_fim))
            return (a if a is not None else padrao), f"interna {uf_fim}"
        inter = numero(icms_cfg.get("interestadual"))
        if inter is not None:
            return inter, f"interestadual {uf_ini}→{uf_fim}"
        return aliquota_interestadual(uf_ini, uf_fim), f"interestadual {uf_ini}→{uf_fim}"
    a = numero(ufs.get(uf_fim))
    return (a if a is not None else padrao), f"UF de destino {uf_fim or '?'}"


def validar_regras(regras):
    """Confere a estrutura antes de gravar; devolve a versão limpa."""
    if not isinstance(regras, dict):
        raise ValueError("Tabela inválida.")
    icms = regras.get("icms") or {}
    if icms.get("modo", "nao") not in MODOS_ICMS:
        raise ValueError("Modo de ICMS inválido.")
    ufs = {}
    for uf, aliq in (icms.get("ufs") or {}).items():
        if aliq in (None, ""):
            continue
        if not re.fullmatch(r"[A-Za-z]{2}", uf or ""):
            raise ValueError(f"UF inválida no ICMS: {uf}")
        ufs[uf.upper()] = numero(aliq)
    regra = icms.get("regra") or "uf_destino"
    if regra not in REGRAS_ICMS:
        raise ValueError("Regra de alíquota de ICMS inválida.")
    limpa = {"icms": {"modo": icms.get("modo", "nao"), "padrao": numero(icms.get("padrao")), "ufs": ufs,
                      "regra": regra, "interestadual": numero(icms.get("interestadual"))},
             "cubagem": {"fator": numero((regras.get("cubagem") or {}).get("fator"))},
             "listas": [], "destinos": [], "taxas": []}
    ids_listas = set()
    for l in regras.get("listas") or []:
        if not l.get("id") or not (l.get("nome") or "").strip():
            raise ValueError("Toda lista de cidades precisa de nome.")
        ids_listas.add(l["id"])
        def cids(lst):
            return [{"cmun": str(c.get("cmun") or ""), "nome": str(c.get("nome") or ""), "uf": str(c.get("uf") or "").upper()}
                    for c in lst or []]

        def docs(lst):
            saida = []
            for x in lst or []:
                d = re.sub(r"\D", "", str(x.get("doc") or ""))
                if len(d) in (11, 14) and all(s["doc"] != d for s in saida):
                    saida.append({"doc": d, "nome": str(x.get("nome") or "").strip()})
            return saida
        limpa["listas"].append({"id": l["id"], "nome": l["nome"].strip(), "cidades": cids(l.get("cidades")),
                                "cidades_origem": cids(l.get("cidades_origem")),
                                "docs_dest": docs(l.get("docs_dest")), "docs_rem": docs(l.get("docs_rem"))})
    ids_destinos = set()
    for d in regras.get("destinos") or []:
        nome = (d.get("nome") or "").strip()
        if not d.get("id") or not nome:
            raise ValueError("Todo destino precisa de nome.")
        if d.get("tipo") == "uf":
            if not re.fullmatch(r"[A-Za-z]{2}", d.get("uf") or ""):
                raise ValueError(f"Destino {nome}: informe a UF com 2 letras.")
            limpa["destinos"].append({"id": d["id"], "nome": nome, "tipo": "uf", "uf": d["uf"].upper()})
        elif d.get("tipo") == "lista":
            if d.get("lista_id") not in ids_listas:
                raise ValueError(f"Destino {nome}: escolha a lista de cidades.")
            limpa["destinos"].append({"id": d["id"], "nome": nome, "tipo": "lista", "lista_id": d["lista_id"]})
        else:
            raise ValueError(f"Destino {nome}: tipo inválido.")
        ids_destinos.add(d["id"])
    for t in regras.get("taxas") or []:
        nome = (t.get("nome") or "").strip()
        if not t.get("id") or not nome:
            raise ValueError("Toda taxa precisa de nome.")
        if not isinstance(t["id"], str) or t["id"].startswith(PREFIXO_MINIMO):
            raise ValueError("ID de taxa inválido ou reservado para complemento de mínimo.")
        if t.get("tipo") not in TIPOS:
            raise ValueError(f"Taxa {nome}: tipo inválido.")
        if (t.get("condicao") or "sempre") not in CONDICOES:
            raise ValueError(f"Taxa {nome}: condição inválida.")
        if t.get("condicao") == "lista" and t.get("lista_id") not in ids_listas:
            raise ValueError(f"Taxa {nome}: escolha a lista de cidades da condição.")

        def limpar(p):
            p = p or {}
            saida = {k: numero(p.get(k)) for k in ("valor", "min", "max")}
            if t["tipo"] == "faixa_peso":
                ler_faixas(p.get("faixas"))  # valida
                saida["faixas"] = (p.get("faixas") or "").strip()
            return saida
        limpa["taxas"].append({
            "id": t["id"], "nome": nome, "tipo": t["tipo"], "n": numero(t.get("n")),
            "condicao": t.get("condicao") or "sempre", "lista_id": t.get("lista_id") if t.get("condicao") == "lista" else None,
            "base_icms": (t.get("base_icms") if t.get("base_icms") in BASES_ICMS
                          else ("fora" if t.get("fora_base_icms") else "dentro")),
            "base_cond": {"ufs_ini": _ufs((t.get("base_cond") or {}).get("ufs_ini")),
                          "ufs_fim": _ufs((t.get("base_cond") or {}).get("ufs_fim")),
                          "rota": (t.get("base_cond") or {}).get("rota") if (t.get("base_cond") or {}).get("rota") in ROTAS else ""},
            "padrao": limpar(t.get("padrao")),
            "por_destino": {d: limpar(p) for d, p in (t.get("por_destino") or {}).items() if d in ids_destinos}})
    limpa["minimos_grupo"] = _validar_minimos_grupo(regras.get("minimos_grupo", []), limpa["taxas"])
    return limpa


def modelo_sao_miguel():
    """Tabela da Expresso São Miguel enviada (origem Maringá-PR). As cidades de SP1 a SP4 e a
    lista de difícil entrega ficam vazias para preencher com a relação do site; ICMS por dentro
    com 12% para fora do PR e a alíquota interna do PR a conferir."""
    destinos = [("sp1", "SP1", "lista"), ("sp2", "SP2", "lista"), ("sp3", "SP3", "lista"), ("sp4", "SP4", "lista"),
                ("pr", "PR", "uf"), ("sc", "SC", "uf"), ("rs", "RS", "uf")]
    regras = {
        # rota: PR→SP/SC/RS = 12% (interestadual); dentro do PR = alíquota interna do PR (completar)
        "icms": {"modo": "dentro", "padrao": None, "ufs": {}, "regra": "rota", "interestadual": None},
        "listas": [{"id": f"l_{d}", "nome": nome, "cidades": []} for d, nome, tipo in destinos if tipo == "lista"]
                  + [{"id": "l_tde", "nome": "Difícil entrega (TDE)", "cidades": []}],
        "destinos": [({"id": d, "nome": nome, "tipo": "lista", "lista_id": f"l_{d}"} if tipo == "lista"
                      else {"id": d, "nome": nome, "tipo": "uf", "uf": nome}) for d, nome, tipo in destinos],
        "taxas": [],
    }
    valores = {  # Taxa, Quilo, % NF
        "sp1": (37.37, 0.598), "sp2": (37.37, 0.598), "sp3": (60.53, 0.995), "sp4": (37.37, 0.598),
        "pr": (32.15, 0.581), "sc": (48.55, 0.842), "rs": (59.58, 1.103),
    }
    sp = ("sp1", "sp2", "sp3", "sp4")

    def taxa(id_, nome, tipo, padrao, por_destino=None, n=None, condicao="sempre", lista_id=None, fora_base=False):
        regras["taxas"].append({"id": id_, "nome": nome, "tipo": tipo, "n": n, "condicao": condicao,
                                "lista_id": lista_id, "padrao": padrao, "por_destino": por_destino or {},
                                "base_icms": "fora" if fora_base else "dentro"})

    taxa("taxa", "Taxa", "fixo", {}, {d: {"valor": v[0]} for d, v in valores.items()})
    taxa("quilo", "Frete peso (quilo)", "kg", {}, {d: {"valor": v[1]} for d, v in valores.items()})
    taxa("advalorem", "% NF (ad valorem)", "pct_valor", {"valor": 0.30})
    taxa("pedagio", "Pedágio", "fracao_kg", {"valor": 3.79}, {d: {"valor": 7.08} for d in sp}, n=100, fora_base=True)
    taxa("gris", "GRIS", "pct_valor", {"valor": 0.17, "min": 3.79}, {d: {"valor": 0.22, "min": 7.08} for d in sp})
    taxa("tas", "TAS (Administração SEFAZ)", "fixo", {"valor": 3.00})
    taxa("tcpf", "T-CPF (entrega para CPF)", "fixo", {"valor": 58.00}, condicao="cpf")
    taxa("tde", "TDE (difícil entrega)", "pct_frete", {"valor": 20, "min": 222.00}, condicao="lista", lista_id="l_tde")
    meta = {"nome": "Expresso São Miguel – origem Maringá", "transportadora": "Expresso São Miguel",
            "emit_cnpj": "00489050001903", "cnpjs_nf": ["00489050001903"], "cnpjs_cte": [], "fluxo": "emitente",
            "origem_uf": "PR"}
    return meta, regras


# --------------------------------------------------------------------------
# Qual tabela vale para um CT-e
# --------------------------------------------------------------------------
def ler_cnpjs(valor):
    """Lista de CNPJ/CPF (só números) a partir de lista ou texto (um por linha, ou separados por vírgula/;).
    Lança ValueError se algum não tiver 11 ou 14 dígitos."""
    if isinstance(valor, str):
        partes = re.split(r"[\s,;]+", valor)
    else:
        partes = [str(v) for v in (valor or [])]
    saida = []
    for p in partes:
        d = re.sub(r"\D", "", p)
        if not d:
            continue
        if len(d) not in (11, 14):
            raise ValueError(f"CNPJ/CPF inválido: {p} (use 14 dígitos para CNPJ ou 11 para CPF)")
        if d not in saida:
            saida.append(d)
    return saida


def ler_raizes(valor):
    """Lista de CNPJ raiz (8 primeiros dígitos) das transportadoras, a partir de CNPJs completos ou raízes,
    em lista ou texto. Qualquer filial da transportadora casa com a raiz."""
    partes = re.split(r"[\s,;]+", valor) if isinstance(valor, str) else [str(v) for v in (valor or [])]
    saida = []
    for p in partes:
        d = re.sub(r"\D", "", p)
        if not d:
            continue
        if len(d) not in (8, 14):
            raise ValueError(f"CNPJ da transportadora inválido: {p} (informe o CNPJ com 14 dígitos ou a raiz com 8)")
        if d[:8] not in saida:
            saida.append(d[:8])
    return saida


FLUXOS = {"emitente": "Emitente (frete de saída)", "destinatario": "Destinatário/recebedor (frete de entrada)",
          "ambos": "Ambos"}


def fluxo_da_tabela(t):
    """'emitente', 'destinatario' ou 'ambos' (tabelas antigas: pela flag inverso)."""
    chaves = t.keys() if hasattr(t, "keys") else []
    f = t["fluxo"] if "fluxo" in chaves else None
    if f in FLUXOS:
        return f
    return "destinatario" if ("inverso" in chaves and t["inverso"]) else "emitente"


def tabela_vigente(con, data, cnpj_nf=None, cnpjs_dest=(), cnpj_cte=None, permitir_inverso=True):
    """Escolhe a tabela de frete vigente na data.

    Fluxo da tabela (em quem os "CNPJs da empresa" são procurados):
      - emitente:     no emitente da NF / remetente do CT-e (frete de saída);
      - destinatario: no destinatário ou recebedor do CT-e (frete de entrada, cálculo "inverso");
      - ambos:        em qualquer um dos dois; se a empresa for o remetente, calcula como saída.
    Lista de CNPJs da empresa em branco = qualquer CNPJ (na "ambos", calcula como saída).
    Lista de CNPJ do CT-e (transportadora, comparada pela raiz) em branco = qualquer uma; cnpj_cte=None não filtra.
    Entre as que servem, vence a mais específica (CNPJ da empresa informado > CNPJ do CT-e informado), depois a
    de cálculo como saída e depois a de início de vigência mais recente. Devolve (linha, inverso) ou (None, False)."""
    vigentes = con.execute(
        "SELECT * FROM frete_tabela WHERE vig_inicio <= ? AND (vig_fim IS NULL OR vig_fim = '' OR vig_fim >= ?)",
        (data, data),
    )
    opcoes = tabelas_aplicaveis(vigentes, data, cnpj_nf, cnpjs_dest, cnpj_cte, permitir_inverso)
    return opcoes[0] if opcoes else (None, False)


def tabelas_aplicaveis(tabelas, data, cnpj_nf=None, cnpjs_dest=(), cnpj_cte=None,
                       permitir_inverso=True, transportadora_identificada=False):
    """Ordena os contratos aplicáveis pela mesma prioridade usada na auditoria."""
    nf = re.sub(r"\D", "", cnpj_nf or "")
    dests = [re.sub(r"\D", "", d or "") for d in cnpjs_dest if d]
    cte = re.sub(r"\D", "", cnpj_cte)[:8] if cnpj_cte is not None else None  # transportadora: pela raiz
    melhores = []
    for t in tabelas:
        if not t["vig_inicio"] or t["vig_inicio"] > data or (t["vig_fim"] and t["vig_fim"] < data):
            continue
        fluxo = fluxo_da_tabela(t)
        lista_emp = json.loads(t["cnpjs_nf"] or "[]")
        lista_cte = [re.sub(r"\D", "", c)[:8] for c in json.loads(t["cnpjs_cte"] or "[]")]
        pontos = 0
        if lista_emp:
            como_saida = fluxo in ("emitente", "ambos") and bool(nf) and nf in lista_emp
            como_entrada = fluxo in ("destinatario", "ambos") and any(d in lista_emp for d in dests)
            if como_saida:
                inverso = False
            elif como_entrada and permitir_inverso:
                inverso = True
            else:
                continue
            pontos += 2
        else:
            inverso = fluxo == "destinatario"
            if inverso and not permitir_inverso:
                continue
        if lista_cte and cte is not None:
            if cte not in lista_cte:
                continue
            pontos += 1
        elif lista_cte and transportadora_identificada:
            pontos += 1
        elif lista_cte:
            pontos -= 0.5  # transportadora desconhecida: prefere tabela sem restrição de transportadora
        melhores.append(((pontos, not inverso, t["vig_inicio"], t["id"]), t, inverso))
    melhores.sort(key=lambda x: x[0], reverse=True)
    return [(tabela, inverso) for _, tabela, inverso in melhores]
