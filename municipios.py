"""
Consulta de municípios para as listas de cidades do frete.

  - Nome/UF ou código IBGE: API de localidades do IBGE (municípios de cada UF),
    guardada no banco na primeira consulta de cada UF.
  - CEP: ViaCEP (devolve cidade, UF e código IBGE).

Cada linha do texto vira {"cmun", "nome", "uf"} ou uma pendência com sugestões.
"""
import difflib
import gzip
import json
import zlib
import re
import unicodedata
import urllib.error
import urllib.request
from datetime import datetime

URL_IBGE_UF = "https://servicodados.ibge.gov.br/api/v1/localidades/estados/{uf}/municipios"
URL_VIACEP = "https://viacep.com.br/ws/{cep}/json/"

# os 2 primeiros dígitos do código IBGE do município indicam a UF
UF_POR_CODIGO = {
    "11": "RO", "12": "AC", "13": "AM", "14": "RR", "15": "PA", "16": "AP", "17": "TO",
    "21": "MA", "22": "PI", "23": "CE", "24": "RN", "25": "PB", "26": "PE", "27": "AL", "28": "SE", "29": "BA",
    "31": "MG", "32": "ES", "33": "RJ", "35": "SP", "41": "PR", "42": "SC", "43": "RS",
    "50": "MS", "51": "MT", "52": "GO", "53": "DF",
}
UFS = sorted(UF_POR_CODIGO.values())


class SemAcesso(Exception):
    """Não foi possível falar com o IBGE/ViaCEP (sem internet, proxy, site fora do ar)."""


def normalizar(s):
    s = unicodedata.normalize("NFKD", s or "").encode("ascii", "ignore").decode()
    return re.sub(r"[^A-Z0-9]", "", s.upper())


def _descompactar(dados, codificacao):
    """O IBGE devolve a resposta compactada (gzip) mesmo sem pedir; outros servidores podem usar deflate."""
    codificacao = (codificacao or "").lower()
    if "gzip" in codificacao or dados[:2] == b"\x1f\x8b":
        return gzip.decompress(dados)
    if "deflate" in codificacao:
        try:
            return zlib.decompress(dados)
        except zlib.error:
            return zlib.decompress(dados, -zlib.MAX_WBITS)  # deflate "cru", sem cabeçalho
    return dados


def _get_json(url):
    site = url.split("/")[2]
    req = urllib.request.Request(url, headers={
        "User-Agent": "EtiquetasNFe/1.0", "Accept": "application/json", "Accept-Encoding": "gzip, deflate"})
    try:
        with urllib.request.urlopen(req, timeout=20) as resp:
            dados = resp.read()
            codificacao = resp.headers.get("Content-Encoding", "")
            charset = resp.headers.get_content_charset() or "utf-8"
    except (urllib.error.URLError, TimeoutError, OSError) as e:
        raise SemAcesso(f"Não foi possível consultar {site}: {getattr(e, 'reason', e)}")
    try:
        texto = _descompactar(dados, codificacao).decode(charset, errors="replace")
        return json.loads(texto)
    except (OSError, zlib.error, LookupError, ValueError) as e:
        # a conexão funcionou, mas a resposta não é o JSON esperado (ex.: página de bloqueio do proxy)
        inicio = dados[:80].decode("latin-1", errors="replace").replace("\n", " ")
        raise SemAcesso(f"{site} respondeu, mas em formato inesperado ({e}). Início da resposta: {inicio!r}")


def criar_tabela(con):
    con.executescript("""
        CREATE TABLE IF NOT EXISTS ibge_municipio (
            cmun       TEXT PRIMARY KEY,   -- código IBGE (7 dígitos)
            nome       TEXT,
            uf         TEXT,
            nome_norm  TEXT,               -- nome sem acento/maiúsculas, para comparar
            baixado_em TEXT
        );
        CREATE INDEX IF NOT EXISTS ix_ibge_uf ON ibge_municipio (uf, nome_norm);
    """)


def carregar_uf(con, uf):
    """Baixa os municípios da UF uma vez e guarda no banco."""
    uf = uf.upper()
    if uf not in UFS:
        raise ValueError(f"UF inválida: {uf}")
    if con.execute("SELECT 1 FROM ibge_municipio WHERE uf = ? LIMIT 1", (uf,)).fetchone():
        return
    dados = _get_json(URL_IBGE_UF.format(uf=uf))
    agora = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    linhas = [(str(m["id"]), m["nome"], uf, normalizar(m["nome"]), agora) for m in dados if m.get("id") and m.get("nome")]
    if not linhas:
        raise SemAcesso(f"O IBGE não devolveu municípios para {uf}.")
    con.executemany("INSERT OR REPLACE INTO ibge_municipio (cmun, nome, uf, nome_norm, baixado_em) VALUES (?, ?, ?, ?, ?)",
                    linhas)


def cidades_da_uf(con, uf):
    """Todos os municípios da UF, em ordem alfabética (baixa do IBGE na primeira vez)."""
    criar_tabela(con)
    carregar_uf(con, uf)
    return [_cidade(l) for l in con.execute(
        "SELECT cmun, nome, uf FROM ibge_municipio WHERE uf = ? ORDER BY nome_norm", (uf.upper(),))]


def _cidade(linha):
    return {"cmun": linha["cmun"], "nome": linha["nome"], "uf": linha["uf"]}


def _sugestoes(con, nome_norm, ufs, n=5):
    """Nomes parecidos (erro de digitação, nome antigo/abreviado) nas UFs informadas."""
    marcas = ",".join("?" * len(ufs))
    todos = [dict(l) for l in con.execute(
        f"SELECT cmun, nome, uf, nome_norm FROM ibge_municipio WHERE uf IN ({marcas})", ufs)]
    por_norm = {}
    for m in todos:
        por_norm.setdefault(m["nome_norm"], []).append(m)
    achados = difflib.get_close_matches(nome_norm, list(por_norm), n=n, cutoff=0.7)
    # também quem começa com o texto digitado (ex.: "Embu" -> "Embu das Artes")
    if len(nome_norm) >= 4:
        achados += [k for k in por_norm if k.startswith(nome_norm) and k not in achados][:n]
    saida = []
    for k in achados:
        saida += [_cidade(m) for m in por_norm[k]]
    return saida[:n]


def _separar(linha):
    """Lê uma linha: código IBGE, CEP, nome e UF (em qualquer ordem, separados por ; / tab ou vírgula)."""
    partes = [p.strip() for p in re.split(r"[;\t/,]", linha) if p.strip()]
    item = {"cmun": "", "cep": "", "nome": "", "uf": ""}
    for p in partes:
        so_num = re.sub(r"[.\-\s]", "", p)
        if re.fullmatch(r"\d{7}", so_num):
            item["cmun"] = so_num
        elif re.fullmatch(r"\d{8}", so_num):
            item["cep"] = so_num
        elif re.fullmatch(r"[A-Za-z]{2}", p) and (item["nome"] or len(partes) > 1):
            item["uf"] = p.upper()
        elif not item["nome"]:
            item["nome"] = p
    return item


def resolver(con, texto):
    """Devolve {"cidades": [...], "pendentes": [{"linha", "motivo", "sugestoes": [...]}]} na ordem do texto."""
    criar_tabela(con)
    cidades, pendentes, vistos = [], [], set()

    def ok(c):
        if c["cmun"] not in vistos:
            vistos.add(c["cmun"])
            cidades.append(c)

    for original in (texto or "").splitlines():
        linha = original.strip()
        if not linha:
            continue
        it = _separar(linha)
        try:
            if it["cmun"]:
                uf = UF_POR_CODIGO.get(it["cmun"][:2])
                if not uf:
                    pendentes.append({"linha": linha, "motivo": "código IBGE inválido", "sugestoes": []})
                    continue
                carregar_uf(con, uf)
                m = con.execute("SELECT * FROM ibge_municipio WHERE cmun = ?", (it["cmun"],)).fetchone()
                if m:
                    ok(_cidade(m))
                else:
                    pendentes.append({"linha": linha, "motivo": f"código {it['cmun']} não existe no IBGE", "sugestoes": []})
            elif it["cep"]:
                r = _get_json(URL_VIACEP.format(cep=it["cep"]))
                if r.get("erro") or not r.get("ibge"):
                    pendentes.append({"linha": linha, "motivo": f"CEP {it['cep']} não encontrado no ViaCEP", "sugestoes": []})
                else:
                    ok({"cmun": str(r["ibge"]), "nome": r.get("localidade", ""), "uf": (r.get("uf") or "").upper()})
            elif it["nome"]:
                ufs = [it["uf"]] if it["uf"] else UFS
                if it["uf"] and it["uf"] not in UFS:
                    pendentes.append({"linha": linha, "motivo": f"UF inválida: {it['uf']}", "sugestoes": []})
                    continue
                for uf in ufs:
                    carregar_uf(con, uf)
                norm = normalizar(it["nome"])
                marcas = ",".join("?" * len(ufs))
                achados = [dict(l) for l in con.execute(
                    f"SELECT cmun, nome, uf FROM ibge_municipio WHERE nome_norm = ? AND uf IN ({marcas})", [norm, *ufs])]
                if len(achados) == 1:
                    ok(_cidade(achados[0]))
                elif len(achados) > 1:
                    pendentes.append({"linha": linha, "motivo": "existe em mais de uma UF: escolha",
                                      "sugestoes": [_cidade(a) for a in achados]})
                else:
                    pendentes.append({"linha": linha, "motivo": "cidade não encontrada" + (f" em {it['uf']}" if it["uf"] else ""),
                                      "sugestoes": _sugestoes(con, norm, ufs)})
            else:
                pendentes.append({"linha": linha, "motivo": "linha sem cidade, código ou CEP", "sugestoes": []})
        except SemAcesso as e:
            pendentes.append({"linha": linha, "motivo": str(e), "sugestoes": []})
    return {"cidades": cidades, "pendentes": pendentes}
