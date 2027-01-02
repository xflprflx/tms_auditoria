"""Importação de entregas e comparação de tabelas de frete por transportadora."""

import csv
import io
import json
import math
import re
import xml.etree.ElementTree as ET
import zipfile
from collections import defaultdict
from datetime import date, datetime
from pathlib import Path

import auditoria
import frete

MAX_ENTREGAS = 1000
MAX_COLUNAS = 200
MAX_LINHAS_ARQUIVO = 10000
MAX_CONTEUDO_EXPANDIDO = 64 * 1024 * 1024
UFS = set("AC AL AP AM BA CE DF ES GO MA MT MS MG PA PB PR PE PI RJ RN RS RO RR SC SP SE TO".split())

ROTULOS = {
    "referencia": "Referência da entrega",
    "data": "Data do frete",
    "uf_ini": "UF de origem",
    "cidade_ini": "Cidade de origem",
    "cmun_ini": "Código IBGE de origem",
    "uf_fim": "UF de destino",
    "cidade_fim": "Cidade de destino",
    "cmun_fim": "Código IBGE de destino",
    "rem_doc": "CNPJ/CPF do remetente",
    "dest_doc": "CNPJ/CPF do destinatário",
    "peso": "Peso bruto (kg)",
    "valor": "Valor da carga (R$)",
    "volume": "Volume (m³)",
}
OBRIGATORIOS = {"data", "uf_ini", "uf_fim", "peso", "valor"}
ALIASES = {
    "referencia": ("entrega", "pedido", "nota", "nf", "nNF", "nCT"),
    "data": ("emissao", "dhEmi", "dEmi", "data_entrega"),
    "uf_ini": ("uf_origem", "UFIni", "origem_uf"),
    "uf_fim": ("uf_destino", "UFFim", "destino_uf"),
    "cidade_ini": ("cidade_origem", "xMunIni", "municipio_origem"),
    "cidade_fim": ("cidade_destino", "xMunFim", "municipio_destino"),
    "cmun_ini": ("ibge_origem", "cMunIni", "codigo_municipio_origem"),
    "cmun_fim": ("ibge_destino", "cMunFim", "codigo_municipio_destino"),
    "rem_doc": ("cnpj_remetente", "cnpj_emitente", "cpf_remetente"),
    "dest_doc": ("cnpj_destinatario", "cpf_destinatario"),
    "peso": ("peso_kg", "pesoB", "peso bruto"),
    "valor": ("valor_nf", "vNF", "vCarga", "valor mercadoria"),
    "volume": ("m3", "cubagem", "volume_m3"),
}


def campos():
    return [{"id": chave, "rotulo": rotulo, "obrigatorio": chave in OBRIGATORIOS}
            for chave, rotulo in ROTULOS.items()]


def _texto(valor):
    if isinstance(valor, (datetime, date)):
        return valor.isoformat()
    if isinstance(valor, float) and valor.is_integer():
        return str(int(valor))
    return "" if valor is None else str(valor).strip()


def _tabela(linhas):
    cabecalho, registros, maior = None, [], 0
    for numero, linha in enumerate(linhas, 1):
        if numero > MAX_LINHAS_ARQUIVO:
            raise ValueError(f"O cabeçalho e os dados devem estar nas primeiras {MAX_LINHAS_ARQUIVO} linhas.")
        celulas = [_texto(c) for c in linha]
        if not any(celulas):
            continue
        if len(celulas) > MAX_COLUNAS:
            raise ValueError(f"O arquivo tem mais de {MAX_COLUNAS} colunas.")
        if any(len(c) > 2048 for c in celulas):
            raise ValueError(f"Linha {numero}: há uma célula com mais de 2.048 caracteres.")
        maior = max(maior, len(celulas))
        if cabecalho is None:
            cabecalho = celulas
        else:
            if len(registros) >= MAX_ENTREGAS:
                raise ValueError(f"Importe até {MAX_ENTREGAS} entregas por vez.")
            registros.append({"linha": numero, "valores": celulas})
    if not registros:
        raise ValueError("O arquivo precisa conter um cabeçalho e ao menos uma entrega.")
    colunas = [cabecalho[i] if i < len(cabecalho) and cabecalho[i] else f"Coluna {i + 1}"
               for i in range(maior)]
    return colunas, registros


def _ler_csv(conteudo):
    try:
        texto = conteudo.decode("utf-8-sig")
    except UnicodeDecodeError:
        texto = conteudo.decode("cp1252", errors="replace")
    try:
        dialeto = csv.Sniffer().sniff(texto[:8192], delimiters=",;\t")
    except csv.Error:
        dialeto = "excel-tab" if "\t" in texto.partition("\n")[0] else "excel"
        if ";" in texto.partition("\n")[0]:
            return _tabela(csv.reader(io.StringIO(texto), delimiter=";"))
    return _tabela(csv.reader(io.StringIO(texto), dialeto))


def _ler_xlsx(conteudo, aba):
    try:
        from openpyxl import load_workbook
    except ImportError as exc:
        raise ValueError("Instale openpyxl para importar arquivos XLSX.") from exc
    with zipfile.ZipFile(io.BytesIO(conteudo)) as zip_xlsx:
        if sum(item.file_size for item in zip_xlsx.infolist()) > MAX_CONTEUDO_EXPANDIDO:
            raise ValueError("A planilha é grande demais após a descompactação.")
    pasta = load_workbook(io.BytesIO(conteudo), read_only=True, data_only=True, keep_links=False)
    try:
        abas = pasta.sheetnames
        if not abas or (aba and aba not in abas):
            raise ValueError("Aba da planilha não encontrada.")
        aba = aba or abas[0]
        folha = pasta[aba]
        if folha.max_column and folha.max_column > MAX_COLUNAS:
            raise ValueError(f"A aba tem mais de {MAX_COLUNAS} colunas.")
        # Uma aba inicial vazia ainda pode ter outras abas com dados.
        try:
            colunas, registros = _tabela(folha.iter_rows(values_only=True))
        except ValueError as exc:
            if len(abas) > 1:
                return {"abas": abas, "aba": aba, "colunas": [], "registros": [], "aviso": str(exc)}
            raise
        return {"abas": abas, "aba": aba, "colunas": colunas, "registros": registros}
    finally:
        pasta.close()


def _nfe(inf):
    emit, dest = inf.find("emit"), inf.find("dest")
    entrega = inf.find("entrega")

    def ender(campo):
        local = entrega.findtext(campo) if entrega is not None else None
        return local or inf.findtext(f"dest/enderDest/{campo}")

    def doc(no):
        return (no.findtext("CNPJ") or no.findtext("CPF")) if no is not None else ""

    pesos = [frete.numero(p.text) for p in inf.findall("transp/vol/pesoB") if p.text]
    return {
        "referencia": inf.findtext("ide/nNF") or inf.get("Id"),
        "data": inf.findtext("ide/dhEmi") or inf.findtext("ide/dEmi"),
        "uf_ini": inf.findtext("emit/enderEmit/UF"),
        "cidade_ini": inf.findtext("emit/enderEmit/xMun"),
        "cmun_ini": inf.findtext("emit/enderEmit/cMun"),
        "uf_fim": ender("UF"),
        "cidade_fim": ender("xMun"),
        "cmun_fim": ender("cMun"),
        "rem_doc": doc(emit),
        "dest_doc": doc(dest),
        "peso": sum(pesos) if pesos else "",
        "valor": inf.findtext("total/ICMSTot/vNF"),
    }


def _cte(inf):
    dados = auditoria.ler_cte(ET.tostring(inf))
    peso = auditoria.info_peso(dados)
    return {
        **{k: dados.get(k) for k in ("uf_ini", "cidade_ini", "cmun_ini", "uf_fim", "cidade_fim",
                                    "cmun_fim", "rem_doc", "dest_doc")},
        "referencia": dados["numero"] or dados["chave"],
        "data": dados["emissao"],
        "peso": peso["real"],
        "valor": dados["vcarga"],
        "volume": peso["m3"],
    }


def _xml_generico(no):
    campos_xml = {}

    def colher(el, caminho):
        for nome, valor in el.attrib.items():
            campos_xml[f"{caminho}@{nome}"] = valor
        if not len(el) and el.text and el.text.strip():
            if caminho in campos_xml:
                raise ValueError(f"Campo XML repetido na mesma entrega: {caminho}.")
            campos_xml[caminho] = el.text
        for filho in el:
            colher(filho, f"{caminho}/{filho.tag}" if caminho else filho.tag)

    colher(no, "")
    return campos_xml


def _registros_xml(conteudo):
    raiz = ET.fromstring(conteudo)
    for el in raiz.iter():
        el.tag = el.tag.rsplit("}", 1)[-1]
    documentos = [el for el in raiz.iter() if el.tag in ("infNFe", "infCte")]
    if not documentos:
        documentos = [el for el in raiz.iter() if el.tag.lower() == "entrega"]
    if not documentos:
        raise ValueError("Use XML de NF-e, CT-e ou um XML com elementos <entrega>.")
    if len(documentos) > MAX_ENTREGAS:
        raise ValueError(f"Importe até {MAX_ENTREGAS} entregas por vez.")
    conversores = {"infNFe": _nfe, "infCte": _cte}
    return [conversores.get(el.tag, _xml_generico)(el) for el in documentos]


def _tabela_xml(dados):
    colunas = list(dict.fromkeys(k for linha in dados for k in linha))
    return _tabela([colunas, *([linha.get(c) for c in colunas] for linha in dados)])


def _ler_zip(conteudo):
    dados = []
    with zipfile.ZipFile(io.BytesIO(conteudo)) as arquivo:
        xmls = [
            item for item in arquivo.infolist()
            if not item.is_dir() and item.filename.lower().endswith(".xml")
            and "__MACOSX" not in item.filename.replace("\\", "/").split("/")
        ]
        if not xmls:
            raise ValueError("Nenhum XML encontrado no ZIP.")
        if len(xmls) > MAX_ENTREGAS:
            raise ValueError(f"Use até {MAX_ENTREGAS} arquivos XML por ZIP.")
        if sum(item.file_size for item in xmls) > MAX_CONTEUDO_EXPANDIDO:
            raise ValueError("Os XMLs do ZIP excedem 64 MB após a descompactação.")
        for item in xmls:
            try:
                dados.extend(_registros_xml(arquivo.read(item)))
            except (ET.ParseError, ValueError, zipfile.BadZipFile, RuntimeError, NotImplementedError) as exc:
                raise ValueError(f"Não foi possível ler o XML '{item.filename}' no ZIP: {exc}") from exc
            if len(dados) > MAX_ENTREGAS:
                raise ValueError(f"Importe até {MAX_ENTREGAS} entregas por vez.")
    return _tabela_xml(dados)


def importar(nome, conteudo, aba=""):
    extensao = Path(nome).suffix.lower()
    try:
        if extensao == ".xlsx":
            resultado = _ler_xlsx(conteudo, aba)
        elif extensao in (".csv", ".xml", ".zip"):
            leitores = {
                ".csv": _ler_csv,
                ".xml": lambda arquivo: _tabela_xml(_registros_xml(arquivo)),
                ".zip": _ler_zip,
            }
            colunas, registros = leitores[extensao](conteudo)
            resultado = {"colunas": colunas, "registros": registros}
        else:
            raise ValueError("Selecione XLSX, CSV, XML ou um ZIP com XMLs.")
    except (ET.ParseError, zipfile.BadZipFile, csv.Error, OSError, KeyError) as exc:
        raise ValueError("Não foi possível ler o arquivo. Confira o formato e o conteúdo.") from exc
    nomes = [frete.normalizar(c.rsplit("/", 1)[-1]) for c in resultado["colunas"]]
    sugestoes = {}
    for chave, rotulo in ROTULOS.items():
        for candidato in (chave, rotulo, *ALIASES.get(chave, ())):
            normalizado = frete.normalizar(candidato)
            if nomes.count(normalizado) == 1:
                sugestoes[chave] = nomes.index(normalizado)
                break
    return {**resultado, "campos": campos(), "sugestoes": sugestoes}


def _documento(valor, rotulo):
    limpo = re.sub(r"\D", "", valor)
    if valor and len(limpo) not in (11, 14):
        raise ValueError(f"{rotulo}: informe 11 ou 14 dígitos.")
    return limpo


def _numero(valor, rotulo, opcional=False):
    try:
        numero = frete.numero(valor)
    except ValueError as exc:
        raise ValueError(f"{rotulo}: informe um número válido.") from exc
    if numero is None and opcional:
        return None
    if numero is None or not math.isfinite(numero) or numero < 0 or numero > 1_000_000_000:
        raise ValueError(f"{rotulo}: informe um valor de 0 a 1.000.000.000.")
    return numero


def _data(valor):
    try:
        return date.fromisoformat(valor.split("T", 1)[0].split(" ", 1)[0]).isoformat()
    except ValueError:
        try:
            return datetime.strptime(valor, "%d/%m/%Y").date().isoformat()
        except ValueError as exc:
            raise ValueError("Data do frete: use AAAA-MM-DD ou DD/MM/AAAA.") from exc


def _normalizar(dados):
    entrega = {k: _texto(dados.get(k)) for k in ROTULOS}
    entrega["data"] = _data(entrega["data"])
    for lado in ("ini", "fim"):
        uf = entrega[f"uf_{lado}"].upper()
        if uf not in UFS:
            raise ValueError(f"{ROTULOS[f'uf_{lado}']}: informe uma UF válida.")
        entrega[f"uf_{lado}"] = uf
        cmun = entrega[f"cmun_{lado}"]
        if cmun and not re.fullmatch(r"[0-9]{7}", cmun):
            raise ValueError(f"{ROTULOS[f'cmun_{lado}']}: informe sete dígitos.")
    for chave in ("rem_doc", "dest_doc"):
        entrega[chave] = _documento(entrega[chave], ROTULOS[chave])
    for chave in ("peso", "valor", "volume"):
        entrega[chave] = _numero(entrega[chave], ROTULOS[chave], opcional=chave == "volume")
    return entrega


def _registros(dados):
    if "entregas" in dados:
        entregas = dados["entregas"]
        if not isinstance(entregas, list) or any(not isinstance(el, dict) for el in entregas):
            raise ValueError("Envie uma lista de entregas.")
        return list(enumerate(entregas, 1))
    mapa, registros, padroes = dados.get("mapa"), dados.get("registros"), dados.get("padroes", {})
    if (not isinstance(mapa, dict) or not isinstance(padroes, dict)
            or not isinstance(registros, list) or len(registros) > MAX_ENTREGAS):
        raise ValueError("O arquivo ou o mapeamento é inválido.")
    if any(type(i) is not int or not 0 <= i < MAX_COLUNAS for i in mapa.values()):
        raise ValueError("Escolha uma coluna válida para cada campo.")
    faltam = [rotulo for k, rotulo in ROTULOS.items()
              if k in OBRIGATORIOS and k not in mapa and not _texto(padroes.get(k))]
    if faltam:
        raise ValueError("Mapeie os campos obrigatórios: " + ", ".join(faltam))
    saida = []
    for r in registros:
        if not isinstance(r, dict) or not isinstance(r.get("valores"), list):
            raise ValueError("Há um registro inválido no arquivo.")
        linha = r["valores"]
        valores = {k: padroes.get(k, "") for k in ROTULOS}
        for k, i in mapa.items():
            if k in valores and i < len(linha) and _texto(linha[i]):
                valores[k] = linha[i]
        saida.append((r.get("linha"), valores))
    return saida


def _cotacoes(tabelas_por_nome, entrega):
    saida = []
    for tabelas in tabelas_por_nome.values():
        opcoes = frete.tabelas_aplicaveis(
            tabelas, entrega["data"], entrega["rem_doc"], [entrega["dest_doc"]],
            transportadora_identificada=True,
        )
        for tabela, inverso in opcoes:
            ponta, outra = ("ini", "fim") if inverso else ("fim", "ini")
            if tabela["origem_uf"] and tabela["origem_uf"].upper() != entrega[f"uf_{outra}"]:
                continue
            regras = tabela["regras_cotacao"]
            fator = (regras.get("cubagem") or {}).get("fator")
            peso_taxado = max(entrega["peso"], (entrega["volume"] or 0) * (fator or 0))
            ctx = {**entrega, "uf": entrega[f"uf_{ponta}"], "cidade": entrega[f"cidade_{ponta}"],
                   "cmun": entrega[f"cmun_{ponta}"], "peso": peso_taxado,
                   "cpf": len(entrega["rem_doc"] if inverso else entrega["dest_doc"]) == 11}
            resultado = frete.calcular(regras, ctx)
            if resultado["status"] != "ok" or not any(i["ativa"] for i in resultado["itens"]):
                continue
            saida.append({
                "transportadora": tabela["transportadora"],
                "tabela": tabela["nome"],
                "tabela_id": tabela["id"],
                "peso_taxado": round(peso_taxado, 3),
                "fluxo": "entrada" if inverso else "saida",
                **resultado,
            })
            break
    return sorted(saida, key=lambda r: (r["total"], r["transportadora"].casefold()))


def calcular(con, dados):
    registros = _registros(dados)
    if not 1 <= len(registros) <= MAX_ENTREGAS:
        raise ValueError(f"Envie de 1 a {MAX_ENTREGAS} entregas.")
    tabelas = defaultdict(list)
    for linha in con.execute("SELECT * FROM frete_tabela WHERE TRIM(COALESCE(transportadora, '')) <> ''"):
        tabela = dict(linha)
        tabela["regras_cotacao"] = json.loads(tabela["regras"] or "{}")
        tabela["transportadora"] = " ".join(tabela["transportadora"].split())
        tabelas[tabela["transportadora"].casefold()].append(tabela)
    resultados = []
    for numero, valores in registros:
        origem = {"linha": numero, "referencia": _texto(valores.get("referencia")) or str(numero)}
        try:
            entrega = _normalizar(valores)
        except ValueError as exc:
            resultados.append({**origem, "erro": str(exc)})
            continue
        resultados.append({**origem, "entrega": entrega, "cotacoes": _cotacoes(tabelas, entrega)})
    return {"entregas": resultados, "transportadoras_cadastradas": len(tabelas)}
