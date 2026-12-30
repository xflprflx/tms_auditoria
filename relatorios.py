"""
Relatórios de frete (a partir do frete já calculado e gravado em cada CT-e do romaneio).

  montar_romaneio(rom)            -> dados do relatório de um romaneio
  montar_geral(romaneios, grupos) -> dados do relatório de um período
  pdf_romaneio / xlsx_romaneio / pdf_geral / xlsx_geral -> bytes do arquivo

Nada é recalculado aqui: os valores são os do último cálculo de cada romaneio
(o botão "Recalcular frete" do romaneio atualiza).
"""
import io
import json
import os

from romaneio_docs import FONTES, DependenciaFaltando, _data_br

STATUS = {
    "ok": "calculado",
    "sem_tabela": "sem tabela de frete vigente",
    "sem_destino": "destino fora da tabela",
    "sem_dados": "sem peso/valor do XML",
    "erro": "erro no cálculo",
    "": "não calculado (salve o romaneio)",
    None: "não calculado (salve o romaneio)",
}


# --------------------------------------------------------------------------
# Formatação
# --------------------------------------------------------------------------
def brl(v):
    if v is None:
        return "—"
    s = f"{v:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
    return f"R$ {s}"


def num(v, casas=0):
    if v is None:
        return "—"
    return f"{v:,.{casas}f}".replace(",", "X").replace(".", ",").replace("X", ".")


def pct(parte, total):
    return f"{num(100 * parte / total, 2)}%" if total else "—"


# --------------------------------------------------------------------------
# Dados
# --------------------------------------------------------------------------
def _composicao(grupo):
    """{nome da taxa: valor} das taxas cobradas no CT-e."""
    try:
        itens = json.loads(grupo.get("frete_detalhe") or "[]")
    except ValueError:
        itens = []
    return {i["nome"]: i["valor"] for i in itens if i.get("ativa") and i.get("valor")}


def _linha_cte(g, rom=None):
    ok = g.get("frete_status") == "ok"
    peso, valor = g.get("peso"), g.get("valor_nf")
    total = g.get("frete_total") if ok else None
    return {
        "romaneio": (rom or {}).get("id"), "data": (rom or {}).get("data"), "filial": (rom or {}).get("filial"),
        "numero": g.get("numero"), "cte": g.get("cte") or "", "dest_nome": g.get("dest_nome") or "(sem dados do XML)",
        "dest_doc": g.get("dest_doc") or "", "cidade": g.get("cidade") or "", "uf": g.get("uf") or "",
        "notas": g.get("qtd_notas") or 0, "nfs": g.get("notas") or "", "volumes": g.get("volumes") or 0,
        "peso": peso, "valor_nf": valor, "ok": ok, "status": STATUS.get(g.get("frete_status"), g.get("frete_status")),
        "msg": g.get("frete_msg") or "", "tabela": g.get("frete_tabela") or "", "destino": g.get("frete_destino") or "",
        "frete_sem_icms": g.get("frete_sem_icms") if ok else None, "icms_aliquota": g.get("icms_aliquota") if ok else None,
        "icms": g.get("icms_valor") if ok else None, "total": total,
        "composicao": _composicao(g) if ok else {},
    }


def _totais(linhas):
    ok = [l for l in linhas if l["ok"]]
    t = {
        "ctes": len(linhas), "ctes_ok": len(ok), "ctes_pendentes": len(linhas) - len(ok),
        "notas": sum(l["notas"] for l in linhas), "volumes": sum(l["volumes"] for l in linhas),
        # peso e valor só dos CT-e calculados, para os indicadores (frete/kg, % NF) fazerem sentido
        "peso": round(sum(l["peso"] or 0 for l in ok), 3), "valor_nf": round(sum(l["valor_nf"] or 0 for l in ok), 2),
        "frete_sem_icms": round(sum(l["frete_sem_icms"] or 0 for l in ok), 2),
        "icms": round(sum(l["icms"] or 0 for l in ok), 2), "total": round(sum(l["total"] or 0 for l in ok), 2),
    }
    t["pct_nf"] = 100 * t["total"] / t["valor_nf"] if t["valor_nf"] else None
    t["por_kg"] = t["total"] / t["peso"] if t["peso"] else None
    t["media_cte"] = t["total"] / t["ctes_ok"] if t["ctes_ok"] else None
    return t


def _composicao_total(linhas):
    """Soma de cada taxa, na ordem em que aparecem."""
    comp = {}
    for l in linhas:
        for nome, v in l["composicao"].items():
            comp[nome] = round(comp.get(nome, 0) + v, 2)
    return comp


def _agrupar(linhas, chave):
    grupos = {}
    for l in linhas:
        grupos.setdefault(chave(l), []).append(l)
    return grupos


def montar_romaneio(rom):
    linhas = [_linha_cte(g, rom) for g in rom.get("grupos") or []]
    tabelas = sorted({l["tabela"] for l in linhas if l["tabela"]})
    return {"rom": rom, "linhas": linhas, "totais": _totais(linhas), "composicao": _composicao_total(linhas),
            "taxas": list(_composicao_total(linhas).keys()), "tabelas": tabelas}


def montar_geral(romaneios, grupos_por_romaneio, inicio, fim, filial):
    linhas, por_rom = [], []
    for rom in romaneios:
        ls = [_linha_cte(g, rom) for g in grupos_por_romaneio.get(rom["id"], [])]
        linhas += ls
        t = _totais(ls)
        por_rom.append({"id": rom["id"], "data": rom["data"], "filial": rom["filial"], **t})
    destinos = []
    for (uf, destino), ls in sorted(_agrupar([l for l in linhas if l["ok"]], lambda l: (l["uf"], l["destino"])).items()):
        destinos.append({"uf": uf, "destino": destino, **_totais(ls)})
    tabelas = []
    for nome, ls in sorted(_agrupar([l for l in linhas if l["ok"]], lambda l: l["tabela"]).items()):
        tabelas.append({"tabela": nome, **_totais(ls)})
    pendentes = [l for l in linhas if not l["ok"]]
    motivos = {}
    for l in pendentes:
        motivos[l["status"]] = motivos.get(l["status"], 0) + 1
    comp = _composicao_total(linhas)
    return {"inicio": inicio, "fim": fim, "filial": filial or "", "totais": {**_totais(linhas), "romaneios": len(romaneios)},
            "por_romaneio": por_rom, "por_destino": sorted(destinos, key=lambda d: -d["total"]), "por_tabela": tabelas,
            "composicao": comp, "taxas": list(comp.keys()), "pendentes": motivos, "linhas": linhas}


# --------------------------------------------------------------------------
# PDF (A4 paisagem)
# --------------------------------------------------------------------------
class _PDF:
    def __init__(self, titulo, subtitulo, rodape):
        try:
            from fpdf import FPDF
        except ImportError:
            raise DependenciaFaltando("Biblioteca fpdf2 não instalada. Abra o programa pelo Iniciar.bat para instalar.")
        eu = self

        class P(FPDF):
            def footer(self):
                self.set_y(-9)
                eu.fonte(7.5)
                self.set_text_color(120)
                self.cell(0, 4, eu.txt(f"{rodape} · Página {self.page_no()} de {{nb}}"), align="C")
                self.set_text_color(0)

        self.pdf = P(orientation="L", unit="mm", format="A4")
        self.pdf.set_auto_page_break(False)
        self.pdf.set_margins(10, 10, 10)
        self.unicode = False
        for normal, negrito in FONTES:
            if os.path.exists(normal) and os.path.exists(negrito):
                self.pdf.add_font("Base", "", normal)
                self.pdf.add_font("Base", "B", negrito)
                self.unicode = True
                break
        self.pdf.alias_nb_pages()
        self.largura = 277
        self.limite = 196
        self.pdf.add_page()
        self.fonte(15, True)
        self.pdf.cell(0, 8, self.txt(titulo), new_x="LMARGIN", new_y="NEXT")
        self.fonte(9.5)
        self.pdf.set_text_color(90)
        self.pdf.multi_cell(0, 5, self.txt(subtitulo), new_x="LMARGIN", new_y="NEXT")
        self.pdf.set_text_color(0)
        self.pdf.ln(3)

    def fonte(self, tam, negrito=False):
        self.pdf.set_font("Base" if self.unicode else "Helvetica", "B" if negrito else "", tam)

    def txt(self, s):
        s = "" if s is None else str(s)
        if not self.unicode:
            s = s.replace("–", "-").replace("—", "-").replace("·", "-").replace("…", "...")
            s = s.encode("latin-1", "replace").decode("latin-1")
        return s

    def caber(self, s, w):
        s = self.txt(s)
        if self.pdf.get_string_width(s) <= w - 2:
            return s
        while s and self.pdf.get_string_width(s + "...") > w - 2:
            s = s[:-1]
        return s + "..."

    def espaco(self, altura):
        if self.pdf.get_y() + altura > self.limite:
            self.pdf.add_page()

    def secao(self, texto):
        self.espaco(20)
        self.pdf.ln(2)
        self.fonte(11, True)
        self.pdf.cell(0, 7, self.txt(texto), new_x="LMARGIN", new_y="NEXT")

    def indicadores(self, pares):
        """Caixas lado a lado: [(rótulo, valor), ...]."""
        self.espaco(16)
        w = self.largura / len(pares)
        y = self.pdf.get_y()
        for i, (rotulo, valor) in enumerate(pares):
            x = 10 + i * w
            self.pdf.set_draw_color(205)
            self.pdf.rect(x + 0.5, y, w - 1, 14)
            self.pdf.set_draw_color(0)
            self.fonte(7.5)
            self.pdf.set_text_color(100)
            self.pdf.set_xy(x + 2, y + 1.5)
            self.pdf.cell(w - 4, 4, self.caber(rotulo, w - 4))
            self.pdf.set_text_color(0)
            # o valor diminui de tamanho até caber na caixa
            tam = 11
            while tam > 7:
                self.fonte(tam, True)
                if self.pdf.get_string_width(self.txt(valor)) <= w - 6:
                    break
                tam -= 0.5
            self.pdf.set_xy(x + 2, y + 6.5)
            self.pdf.cell(w - 4, 6, self.caber(valor, w - 4))
        self.pdf.set_y(y + 17)

    def tabela(self, colunas, linhas, total=None, alt=6.2, esticar=True):
        """colunas = [(título, largura, alinhamento)]; linhas = listas de textos. Quebra página repetindo o cabeçalho.
        esticar=True ocupa a largura toda da página; False usa as larguras informadas (mm)."""
        escala = self.largura / sum(c[1] for c in colunas) if esticar else 1
        cols = [(t, w * escala, a) for t, w, a in colunas]

        def cabecalho():
            self.fonte(7.5, True)
            self.pdf.set_fill_color(225, 228, 233)
            for t, w, a in cols:
                self.pdf.cell(w, 7, self.caber(t, w), border=1, align="C", fill=True)
            self.pdf.ln()

        self.espaco(7 + alt * 2)
        cabecalho()
        for n, linha in enumerate(linhas):
            if self.pdf.get_y() + alt > self.limite:
                self.pdf.add_page()
                cabecalho()
            self.fonte(8)
            self.pdf.set_fill_color(246, 247, 249)
            for (t, w, a), v in zip(cols, linha):
                self.pdf.cell(w, alt, self.caber(v, w), border=1, align=a, fill=n % 2 == 1)
            self.pdf.ln()
        if total:
            if self.pdf.get_y() + alt > self.limite:
                self.pdf.add_page()
                cabecalho()
            self.fonte(7.5, True)
            self.pdf.set_fill_color(232, 238, 248)
            for (t, w, a), v in zip(cols, total):
                self.pdf.cell(w, alt, self.caber(v, w), border=1, align=a, fill=True)
            self.pdf.ln()
        self.pdf.ln(2)

    def nota(self, texto):
        self.espaco(8)
        self.fonte(8)
        self.pdf.set_text_color(110)
        self.pdf.multi_cell(0, 4.2, self.txt(texto), new_x="LMARGIN", new_y="NEXT")
        self.pdf.set_text_color(0)

    def bytes(self):
        return bytes(self.pdf.output())


def _tabela_composicao(doc, comp, total_sem_icms):
    linhas = [[nome, brl(v), pct(v, total_sem_icms)] for nome, v in comp.items()]
    doc.tabela([("Taxa", 80, "L"), ("Valor", 35, "R"), ("% do frete sem ICMS", 35, "R")], linhas,
               ["Total", brl(sum(comp.values())), "100%" if comp else "—"], esticar=False)


def pdf_romaneio(d):
    rom, t = d["rom"], d["totais"]
    doc = _PDF(f"Relatório de frete · Romaneio nº {rom['id']}",
               f"Filial {rom['filial']} · Data {_data_br(rom['data'])} · "
               f"Tabela(s): {', '.join(d['tabelas']) or '—'}",
               f"Relatório de frete · Romaneio nº {rom['id']}")
    doc.indicadores([(f"CT-e ({t['ctes_pendentes']} s/ cálculo)" if t["ctes_pendentes"] else "CT-e", t["ctes"]),
                     ("Notas · volumes", f"{t['notas']} · {t['volumes']}"), ("Peso", f"{num(t['peso'], 1)} kg"),
                     ("Valor das NFs", brl(t["valor_nf"])), ("Frete sem ICMS", brl(t["frete_sem_icms"])),
                     ("ICMS", brl(t["icms"])), ("Frete total", brl(t["total"])),
                     ("Frete / NF", f"{num(t['pct_nf'], 2)}%" if t["pct_nf"] is not None else "—")])
    doc.secao("Frete por CT-e")
    cols = [("CT-e", 10, "C"), ("Nº CT-e", 20, "C"), ("Destinatário", 62, "L"), ("Cidade/UF", 38, "L"),
            ("Destino", 16, "C"), ("Notas", 12, "C"), ("Peso kg", 18, "R"), ("Valor NFs", 26, "R"),
            ("Frete s/ ICMS", 25, "R"), ("ICMS", 21, "R"), ("Frete total", 25, "R"), ("% NF", 17, "R")]
    linhas = []
    for l in d["linhas"]:
        linhas.append([l["numero"], l["cte"], l["dest_nome"], f"{l['cidade']}/{l['uf']}".strip("/"),
                       l["destino"] or "—", l["notas"], num(l["peso"], 3) if l["peso"] is not None else "—",
                       brl(l["valor_nf"]), brl(l["frete_sem_icms"]) if l["ok"] else "—",
                       brl(l["icms"]) if l["ok"] else "—", brl(l["total"]) if l["ok"] else l["status"],
                       pct(l["total"], l["valor_nf"]) if l["ok"] else "—"])
    doc.tabela(cols, linhas, ["", "", "Total (CT-e calculados)", "", "", t["notas"], num(t["peso"], 3),
                              brl(t["valor_nf"]), brl(t["frete_sem_icms"]), brl(t["icms"]), brl(t["total"]),
                              f"{num(t['pct_nf'], 2)}%" if t["pct_nf"] is not None else "—"])
    pend = [l for l in d["linhas"] if not l["ok"]]
    if pend:
        doc.nota("CT-e sem cálculo: " + "; ".join(f"{l['numero']} – {l['dest_nome']}: {l['msg'] or l['status']}"
                                                   for l in pend))
    doc.secao("Composição do frete")
    _tabela_composicao(doc, d["composicao"], t["frete_sem_icms"])
    doc.nota("Valores do último cálculo do romaneio. Se a tabela de frete mudou, use \"Recalcular frete\" no romaneio antes de emitir.")
    return doc.bytes()


def pdf_geral(d):
    t = d["totais"]
    periodo = f"{_data_br(d['inicio'])} a {_data_br(d['fim'])}"
    doc = _PDF(f"Relatório de frete · {periodo}",
               f"Filial: {d['filial'] or 'todas'} · Romaneios pela data do romaneio · "
               f"{t['romaneios']} romaneio(s), {t['ctes']} CT-e",
               f"Relatório de frete · {periodo}")
    doc.indicadores([("Romaneios", t["romaneios"]),
                     (f"CT-e ({t['ctes_pendentes']} s/ cálculo)" if t["ctes_pendentes"] else "CT-e", t["ctes"]),
                     ("Peso", f"{num(t['peso'], 1)} kg"), ("Valor das NFs", brl(t["valor_nf"])),
                     ("Frete total", brl(t["total"])), ("ICMS", brl(t["icms"])),
                     ("Frete / NF", f"{num(t['pct_nf'], 2)}%" if t["pct_nf"] is not None else "—"),
                     ("Frete / kg", brl(t["por_kg"]) if t["por_kg"] else "—"),
                     ("Média por CT-e", brl(t["media_cte"]) if t["media_cte"] else "—")])
    doc.secao("Por romaneio")
    cols = [("Nº", 12, "C"), ("Data", 20, "C"), ("Filial", 20, "L"), ("CT-e", 12, "C"), ("Sem cálculo", 22, "C"),
            ("Notas", 14, "C"), ("Peso kg", 22, "R"), ("Valor NFs", 30, "R"), ("Frete s/ ICMS", 28, "R"),
            ("ICMS", 24, "R"), ("Frete total", 28, "R"), ("% NF", 16, "R"), ("R$/kg", 18, "R")]
    linhas = [[r["id"], _data_br(r["data"]), r["filial"], r["ctes"], r["ctes_pendentes"] or "", r["notas"],
               num(r["peso"], 1), brl(r["valor_nf"]), brl(r["frete_sem_icms"]), brl(r["icms"]), brl(r["total"]),
               f"{num(r['pct_nf'], 2)}%" if r["pct_nf"] is not None else "—",
               num(r["por_kg"], 2) if r["por_kg"] else "—"] for r in d["por_romaneio"]]
    doc.tabela(cols, linhas, ["", "", "Total", t["ctes"], t["ctes_pendentes"] or "", t["notas"], num(t["peso"], 1),
                              brl(t["valor_nf"]), brl(t["frete_sem_icms"]), brl(t["icms"]), brl(t["total"]),
                              f"{num(t['pct_nf'], 2)}%" if t["pct_nf"] is not None else "—",
                              num(t["por_kg"], 2) if t["por_kg"] else "—"])
    doc.secao("Por destino (CT-e calculados)")
    cols = [("UF", 12, "C"), ("Destino na tabela", 40, "L"), ("CT-e", 14, "C"), ("Notas", 14, "C"),
            ("Peso kg", 24, "R"), ("Valor NFs", 32, "R"), ("Frete total", 30, "R"), ("% do frete", 20, "R"),
            ("% NF", 18, "R"), ("R$/kg", 18, "R"), ("Média por CT-e", 28, "R")]
    linhas = [[x["uf"], x["destino"], x["ctes"], x["notas"], num(x["peso"], 1), brl(x["valor_nf"]), brl(x["total"]),
               pct(x["total"], t["total"]), f"{num(x['pct_nf'], 2)}%" if x["pct_nf"] is not None else "—",
               num(x["por_kg"], 2) if x["por_kg"] else "—", brl(x["media_cte"])] for x in d["por_destino"]]
    doc.tabela(cols, linhas)
    if len(d["por_tabela"]) > 1:
        doc.secao("Por tabela de frete")
        doc.tabela([("Tabela", 95, "L"), ("CT-e", 15, "C"), ("Valor NFs", 32, "R"), ("Frete total", 32, "R"),
                    ("% NF", 18, "R")], esticar=False, linhas=
                   [[x["tabela"], x["ctes"], brl(x["valor_nf"]), brl(x["total"]),
                     f"{num(x['pct_nf'], 2)}%" if x["pct_nf"] is not None else "—"] for x in d["por_tabela"]])
    doc.secao("Composição do frete")
    _tabela_composicao(doc, d["composicao"], t["frete_sem_icms"])
    if d["pendentes"]:
        doc.nota("CT-e sem cálculo (fora dos totais de frete): " +
                 "; ".join(f"{q} {m}" for m, q in d["pendentes"].items()) + ".")
    doc.nota("Peso, valor das NFs e indicadores consideram só os CT-e com frete calculado. "
             "Valores do último cálculo de cada romaneio.")
    return doc.bytes()


# --------------------------------------------------------------------------
# Excel
# --------------------------------------------------------------------------
def _xl():
    try:
        from openpyxl import Workbook
        from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
        from openpyxl.utils import get_column_letter
    except ImportError:
        raise DependenciaFaltando("Biblioteca openpyxl não instalada. Abra o programa pelo Iniciar.bat para instalar.")
    fino = Side(style="thin", color="BFC5CE")
    return {"Workbook": Workbook, "Alignment": Alignment, "Font": Font, "PatternFill": PatternFill,
            "letra": get_column_letter, "borda": Border(left=fino, right=fino, top=fino, bottom=fino)}


MOEDA = '"R$" #,##0.00'
FORMATOS = {"R$": MOEDA, "kg": "#,##0.000", "%": "0.00", "n": "0", "id": "0", "data": "DD/MM/YYYY", "t": "@",
            "R$/kg": "#,##0.00"}  # "id" = identificador (não soma no total)


def _planilha(xl, ws, titulo, subtitulo, colunas, linhas, total=True, linha_ini=None):
    """colunas = [(título, formato, largura)]. Escreve título, cabeçalho, linhas e uma linha de total com SOMA
    nas colunas de dinheiro/peso/quantidade. Devolve a próxima linha livre."""
    F, A, P = xl["Font"], xl["Alignment"], xl["PatternFill"]
    r = linha_ini or 1
    if titulo:
        ws.cell(row=r, column=1, value=titulo).font = F(bold=True, size=14)
        r += 1
    if subtitulo:
        ws.cell(row=r, column=1, value=subtitulo).font = F(color="666666")
        r += 1
    if titulo or subtitulo:
        r += 1
    cab = r
    for i, (t, fmt, w) in enumerate(colunas, start=1):
        c = ws.cell(row=r, column=i, value=t)
        c.font = F(bold=True)
        c.fill = P("solid", fgColor="E1E4E9")
        c.alignment = A(horizontal="center", vertical="center", wrap_text=True)
        c.border = xl["borda"]
        if w and ws.column_dimensions[xl["letra"](i)].width < w:
            ws.column_dimensions[xl["letra"](i)].width = w
    for linha in linhas:
        r += 1
        for i, ((t, fmt, w), v) in enumerate(zip(colunas, linha), start=1):
            if fmt == "data" and isinstance(v, str) and len(v) >= 10:
                from datetime import date
                v = date(int(v[:4]), int(v[5:7]), int(v[8:10]))
            c = ws.cell(row=r, column=i, value=v)
            c.number_format = FORMATOS.get(fmt, "General")
            c.border = xl["borda"]
    if total and linhas:
        r += 1
        ws.cell(row=r, column=1, value="Total").font = F(bold=True)
        for i, (t, fmt, w) in enumerate(colunas, start=1):
            if fmt in ("R$", "kg", "n") and i > 1:
                L = xl["letra"](i)
                c = ws.cell(row=r, column=i, value=f"=SUM({L}{cab + 1}:{L}{r - 1})")
                c.number_format = FORMATOS[fmt]
                c.font = F(bold=True)
            ws.cell(row=r, column=i).fill = P("solid", fgColor="E8EEF8")
            ws.cell(row=r, column=i).border = xl["borda"]
    if linhas:
        ws.auto_filter.ref = f"A{cab}:{xl['letra'](len(colunas))}{cab + len(linhas)}"
    ws.freeze_panes = ws.cell(row=cab + 1, column=1)
    return r + 2


def _colunas_cte(taxas, com_romaneio=False):
    cols = ([("Romaneio", "id", 10), ("Data", "data", 11), ("Filial", "t", 10)] if com_romaneio else [])
    cols += [("CT-e", "id", 6), ("Nº CT-e", "t", 11), ("Destinatário", "t", 32), ("CNPJ/CPF", "t", 17),
             ("Cidade", "t", 18), ("UF", "t", 5), ("Notas", "n", 7), ("NFs", "t", 22), ("Volumes", "n", 9),
             ("Peso kg", "kg", 11), ("Valor NFs", "R$", 14)]
    cols += [(t, "R$", 13) for t in taxas]
    cols += [("Frete s/ ICMS", "R$", 14), ("ICMS %", "%", 8), ("ICMS", "R$", 12), ("Frete total", "R$", 14),
             ("% NF", "%", 8), ("Tabela", "t", 30), ("Destino", "t", 9), ("Situação", "t", 30)]
    return cols


def _linhas_cte(linhas, taxas, com_romaneio=False):
    saida = []
    for l in linhas:
        base = ([l["romaneio"], l["data"], l["filial"]] if com_romaneio else [])
        base += [l["numero"], l["cte"], l["dest_nome"], l["dest_doc"], l["cidade"], l["uf"], l["notas"], l["nfs"],
                 l["volumes"], l["peso"], l["valor_nf"]]
        base += [l["composicao"].get(t) for t in taxas]
        base += [l["frete_sem_icms"], l["icms_aliquota"], l["icms"], l["total"],
                 round(100 * l["total"] / l["valor_nf"], 2) if l["ok"] and l["valor_nf"] else None,
                 l["tabela"], l["destino"], "calculado" if l["ok"] else (l["msg"] or l["status"])]
        saida.append(base)
    return saida


def _aba_composicao(xl, wb, comp, total_sem_icms, titulo="Composição"):
    ws = wb.create_sheet(titulo)
    linhas = [[nome, v, round(100 * v / total_sem_icms, 2) if total_sem_icms else None] for nome, v in comp.items()]
    _planilha(xl, ws, "Composição do frete", "Soma de cada taxa nos CT-e calculados",
              [("Taxa", "t", 34), ("Valor", "R$", 16), ("% do frete s/ ICMS", "%", 18)], linhas)


def _salvar(wb):
    saida = io.BytesIO()
    wb.save(saida)
    return saida.getvalue()


def xlsx_romaneio(d):
    xl = _xl()
    rom, t = d["rom"], d["totais"]
    wb = xl["Workbook"]()
    ws = wb.active
    ws.title = "Frete por CT-e"
    _planilha(xl, ws, f"Relatório de frete · Romaneio nº {rom['id']}",
              f"Filial {rom['filial']} · Data {_data_br(rom['data'])} · Tabela(s): {', '.join(d['tabelas']) or '—'}",
              _colunas_cte(d["taxas"]), _linhas_cte(d["linhas"], d["taxas"]))
    _aba_composicao(xl, wb, d["composicao"], t["frete_sem_icms"])
    return _salvar(wb)


def xlsx_geral(d):
    xl = _xl()
    t = d["totais"]
    periodo = f"{_data_br(d['inicio'])} a {_data_br(d['fim'])}"
    sub = f"Filial: {d['filial'] or 'todas'} · pela data do romaneio"
    wb = xl["Workbook"]()
    ws = wb.active
    ws.title = "Resumo"
    F = xl["Font"]
    ws["A1"] = f"Relatório de frete · {periodo}"
    ws["A1"].font = F(bold=True, size=14)
    ws["A2"] = sub
    ws["A2"].font = F(color="666666")
    ind = [("Romaneios", t["romaneios"], "n"), ("CT-e", t["ctes"], "n"), ("CT-e sem cálculo", t["ctes_pendentes"], "n"),
           ("Notas", t["notas"], "n"), ("Peso (kg, CT-e calculados)", t["peso"], "kg"),
           ("Valor das NFs (CT-e calculados)", t["valor_nf"], "R$"), ("Frete sem ICMS", t["frete_sem_icms"], "R$"),
           ("ICMS", t["icms"], "R$"), ("Frete total", t["total"], "R$"),
           ("Frete / valor das NFs (%)", round(t["pct_nf"], 2) if t["pct_nf"] is not None else None, "%"),
           ("Frete por kg", round(t["por_kg"], 2) if t["por_kg"] else None, "R$"),
           ("Média por CT-e", round(t["media_cte"], 2) if t["media_cte"] else None, "R$")]
    for i, (rot, v, fmt) in enumerate(ind, start=4):
        ws.cell(row=i, column=1, value=rot).font = F(bold=True)
        c = ws.cell(row=i, column=2, value=v)
        c.number_format = FORMATOS[fmt]
    ws.column_dimensions["A"].width = 34
    ws.column_dimensions["B"].width = 18
    if d["pendentes"]:
        r = 4 + len(ind) + 1
        ws.cell(row=r, column=1, value="CT-e sem cálculo, por motivo").font = F(bold=True)
        for j, (m, q) in enumerate(d["pendentes"].items(), start=1):
            ws.cell(row=r + j, column=1, value=m)
            ws.cell(row=r + j, column=2, value=q)

    wr = wb.create_sheet("Por romaneio")
    _planilha(xl, wr, "Frete por romaneio", f"{periodo} · {sub}",
              [("Romaneio", "id", 10), ("Data", "data", 11), ("Filial", "t", 12), ("CT-e", "n", 7),
               ("Sem cálculo", "n", 11), ("Notas", "n", 8), ("Peso kg", "kg", 12), ("Valor NFs", "R$", 15),
               ("Frete s/ ICMS", "R$", 15), ("ICMS", "R$", 13), ("Frete total", "R$", 15), ("% NF", "%", 8),
               ("R$/kg", "R$/kg", 9)],
              [[r["id"], r["data"], r["filial"], r["ctes"], r["ctes_pendentes"], r["notas"], r["peso"], r["valor_nf"],
                r["frete_sem_icms"], r["icms"], r["total"], round(r["pct_nf"], 2) if r["pct_nf"] is not None else None,
                round(r["por_kg"], 2) if r["por_kg"] else None] for r in d["por_romaneio"]])

    wd = wb.create_sheet("Por destino")
    _planilha(xl, wd, "Frete por destino", "CT-e com frete calculado",
              [("UF", "t", 6), ("Destino na tabela", "t", 18), ("CT-e", "n", 7), ("Notas", "n", 8),
               ("Peso kg", "kg", 12), ("Valor NFs", "R$", 15), ("Frete total", "R$", 15), ("% NF", "%", 8),
               ("R$/kg", "R$/kg", 9), ("Média por CT-e", "R$", 15)],
              [[x["uf"], x["destino"], x["ctes"], x["notas"], x["peso"], x["valor_nf"], x["total"],
                round(x["pct_nf"], 2) if x["pct_nf"] is not None else None,
                round(x["por_kg"], 2) if x["por_kg"] else None, round(x["media_cte"], 2) if x["media_cte"] else None]
               for x in d["por_destino"]])

    if d["por_tabela"]:
        wt = wb.create_sheet("Por tabela")
        _planilha(xl, wt, "Frete por tabela", "CT-e com frete calculado",
                  [("Tabela", "t", 40), ("CT-e", "n", 7), ("Valor NFs", "R$", 15), ("Frete total", "R$", 15),
                   ("% NF", "%", 8)],
                  [[x["tabela"], x["ctes"], x["valor_nf"], x["total"],
                    round(x["pct_nf"], 2) if x["pct_nf"] is not None else None] for x in d["por_tabela"]])

    _aba_composicao(xl, wb, d["composicao"], t["frete_sem_icms"])

    wc = wb.create_sheet("CT-e")
    _planilha(xl, wc, "Todos os CT-e do período", sub, _colunas_cte(d["taxas"], True),
              _linhas_cte(d["linhas"], d["taxas"], True))
    return _salvar(wb)
