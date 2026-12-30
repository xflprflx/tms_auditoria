"""
Geração do romaneio em PDF e Excel (sob demanda, nada é guardado em disco).

Dados esperados:
  rom = {"id", "filial", "data": "AAAA-MM-DD", "transportadora": "nome",
         "itens": [{"nf", "delivery", "volumes", "obs"}, ...]}
  logos = {"empresa": bytes|None, "transportadora": bytes|None, "parceiros": [bytes, ...]}

Bibliotecas: fpdf2 (PDF), openpyxl (Excel) e Pillow (imagens).
"""
import io
import os
from pathlib import Path

COLUNAS = ["#", "CT-e", "NOTA FISCAL", "DELIVERY", "QTDE VOL.", "OBS"]


def _montar_grupos(rom):
    """Agrupa os itens pelo número do grupo de CT-e (grupo_num), na ordem do romaneio.
    Item sem grupo (romaneio antigo) vira um CT-e próprio. Informações do destinatário
    vêm de rom["grupos"] quando existirem."""
    info = {g["numero"]: g for g in rom.get("grupos") or []}
    grupos, por_num = [], {}
    proximo = max([0] + [int(i.get("grupo_num") or 0) for i in rom["itens"]]) + 1
    for item in rom["itens"]:
        num = item.get("grupo_num")
        if not num:
            num, proximo = proximo, proximo + 1
        if num not in por_num:
            base = info.get(num, {})
            por_num[num] = {
                "numero": num, "itens": [], "indice": len(grupos),
                "dest_nome": base.get("dest_nome") or item.get("dest_nome") or "",
                "endereco": base.get("endereco") or item.get("endereco") or "",
                "cidade": base.get("cidade") or item.get("cidade") or "",
                "uf": base.get("uf") or item.get("uf") or "",
                "cte": base.get("cte") or "",
            }
            grupos.append(por_num[num])
        por_num[num]["itens"].append(item)
    for g in grupos:
        g["volumes"] = sum(int(i.get("volumes") or 0) for i in g["itens"])
    return grupos


class DependenciaFaltando(Exception):
    pass


def _data_br(iso):
    return f"{iso[8:10]}/{iso[5:7]}/{iso[0:4]}" if iso and len(iso) >= 10 else ""


def _total(rom):
    return sum(int(i.get("volumes") or 0) for i in rom["itens"])


def _tamanho_img(dados):
    from PIL import Image
    with Image.open(io.BytesIO(dados)) as im:
        return im.size


def _encaixar(dados, larg, alt):
    """Tamanho que cabe na caixa larg x alt mantendo a proporção."""
    w, h = _tamanho_img(dados)
    escala = min(larg / w, alt / h)
    return w * escala, h * escala


# --------------------------------------------------------------------------
# PDF
# --------------------------------------------------------------------------
FONTES = [
    (r"C:\Windows\Fonts\arial.ttf", r"C:\Windows\Fonts\arialbd.ttf"),
    ("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf", "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"),
    ("/Library/Fonts/Arial.ttf", "/Library/Fonts/Arial Bold.ttf"),
]


def gerar_pdf(rom, logos):
    try:
        from fpdf import FPDF
    except ImportError:
        raise DependenciaFaltando("Biblioteca fpdf2 não instalada. Abra o programa pelo Iniciar.bat para instalar.")

    class PDF(FPDF):
        def footer(self):
            self.set_y(-10)
            self.fonte(8)
            self.set_text_color(110)
            self.cell(0, 5, self.txt(f"Romaneio nº {rom['id']} · Filial {rom['filial']} · Página {self.page_no()} de {{nb}}"),
                      align="C")
            self.set_text_color(0)

    pdf = PDF(orientation="P", unit="mm", format="A4")
    pdf.set_auto_page_break(False)
    pdf.set_margins(10, 10, 10)

    # fonte com acentos e símbolos (Arial do Windows); sem ela, Helvetica + texto em latin-1
    unicode_ok = False
    for normal, negrito in FONTES:
        if os.path.exists(normal) and os.path.exists(negrito):
            pdf.add_font("Base", "", normal)
            pdf.add_font("Base", "B", negrito)
            unicode_ok = True
            break

    def fonte(tam, negrito=False):
        pdf.set_font("Base" if unicode_ok else "Helvetica", "B" if negrito else "", tam)

    def txt(s):
        s = "" if s is None else str(s)
        if not unicode_ok:
            s = s.replace("–", "-").replace("—", "-").replace("…", "...")
            s = s.encode("latin-1", "replace").decode("latin-1")
        return s

    pdf.fonte, pdf.txt = fonte, txt

    def caber(s, largura):
        s = txt(s)
        if pdf.get_string_width(s) <= largura - 2:
            return s
        while s and pdf.get_string_width(s + "...") > largura - 2:
            s = s[:-1]
        return s + "..."

    def imagem(dados, x, y, w, h):
        if not dados:
            return
        iw, ih = _encaixar(dados, w, h)
        pdf.image(io.BytesIO(dados), x=x + (w - iw) / 2, y=y + (h - ih) / 2, w=iw, h=ih)

    larguras = [7, 12, 23, 26, 18, 36]      # #, CT-e, NF, delivery, volumes, obs: 122 mm
    x_tab, x_bloco, w_bloco = 10, 136, 64
    alt_linha, alt_cab = 6.5, 7
    limite = 280

    def cabecalho_tabela(y):
        pdf.set_xy(x_tab, y)
        fonte(8, True)
        pdf.set_fill_color(225, 228, 233)
        for w, c in zip(larguras, COLUNAS):
            pdf.cell(w, alt_cab, txt(c), border=1, align="C", fill=True)
        return y + alt_cab

    pdf.alias_nb_pages()
    pdf.add_page()

    # topo: logo da empresa, identificação e data
    imagem(logos.get("empresa"), 10, 8, 60, 22)
    fonte(9)
    pdf.set_text_color(90)
    pdf.set_xy(x_bloco, 12)
    pdf.cell(w_bloco, 5, txt(f"Romaneio nº {rom['id']}"), align="R")
    pdf.set_xy(x_bloco, 17)
    pdf.cell(w_bloco, 5, txt(f"Filial {rom['filial']}"), align="R")
    pdf.set_text_color(0)

    fonte(12, True)
    pdf.set_xy(x_tab, 33)
    pdf.cell(sum(larguras), 6, txt(f"DATA: {_data_br(rom['data'])}"), align="C")

    # bloco da transportadora (à direita, primeira página)
    y0 = 41
    secoes = [("titulo", 12), ("nome", 12), ("logo", 46), ("parceiros", 22)]
    campos = ["NOME:", "RG:", "PLACA:", f"DATA: {_data_br(rom['data'])}", f"VOLUMES: {_total(rom)}"]
    y = y0
    for tipo, h in secoes:
        pdf.rect(x_bloco, y, w_bloco, h)
        if tipo == "titulo":
            fonte(15)
            pdf.set_xy(x_bloco, y)
            pdf.cell(w_bloco, h, txt("Transportadora"), align="C")
        elif tipo == "nome":
            fonte(15)
            pdf.set_xy(x_bloco, y)
            pdf.cell(w_bloco, h, caber(rom.get("transportadora") or "", w_bloco), align="C")
        elif tipo == "logo":
            imagem(logos.get("transportadora"), x_bloco + 6, y + 5, w_bloco - 12, h - 10)
        elif tipo == "parceiros":
            parceiros = [p for p in logos.get("parceiros", []) if p]
            if parceiros:
                fatia = (w_bloco - 4) / len(parceiros)
                for i, p in enumerate(parceiros):
                    imagem(p, x_bloco + 2 + i * fatia + 2, y + 4, fatia - 4, h - 8)
        y += h
    fonte(10.5)
    for campo in campos:
        pdf.rect(x_bloco, y, w_bloco, 8)
        pdf.set_xy(x_bloco + 2, y)
        pdf.cell(w_bloco - 4, 8, caber(campo, w_bloco - 4))
        y += 8

    def nova_pagina():
        pdf.add_page()
        fonte(9)
        pdf.set_text_color(90)
        pdf.set_xy(x_tab, 10)
        pdf.cell(0, 5, txt(f"Romaneio nº {rom['id']} · Filial {rom['filial']} · DATA: {_data_br(rom['data'])} (continuação)"))
        pdf.set_text_color(0)

    # tabela de notas, agrupada por CT-e: a coluna CT-e ocupa as linhas do grupo inteiro,
    # e os grupos alternam entre fundo branco e cinza-claro
    grupos = _montar_grupos(rom)
    x_cte = x_tab + larguras[0]
    fundo = [(255, 255, 255), (238, 241, 245)]
    y = cabecalho_tabela(y0)
    segmento = None  # [grupo, y inicial] do trecho do grupo na página atual

    def fechar_segmento(y_fim):
        if not segmento:
            return
        g, y_ini = segmento
        pdf.set_fill_color(*fundo[g["indice"] % 2])
        pdf.rect(x_cte, y_ini, larguras[1], y_fim - y_ini, style="DF")
        altura = y_fim - y_ini
        fonte(11, True)
        pdf.set_xy(x_cte, y_ini + altura / 2 - (4.5 if altura >= 12 else 2.5))
        pdf.cell(larguras[1], 5, str(g["numero"]), align="C")
        if altura >= 12:
            fonte(6.5)
            pdf.set_xy(x_cte, y_ini + altura / 2 + 0.5)
            pdf.cell(larguras[1], 4, txt(f"{g['volumes']} vol"), align="C")

    n = 0
    for g in grupos:
        segmento = None
        for item in g["itens"]:
            n += 1
            fonte(9)
            obs = txt(item.get("obs") or "")
            # a observação quebra em linhas; a linha da tabela cresce para caber
            linhas_obs = pdf.multi_cell(larguras[5] - 2, 4.2, obs, dry_run=True, output="LINES") if obs else [""]
            alt = max(alt_linha, len(linhas_obs) * 4.2 + 2.3)
            if y + alt > limite:
                fechar_segmento(y)
                nova_pagina()
                y = cabecalho_tabela(17)
                segmento = None
            if segmento is None:
                segmento = [g, y]
            fonte(9)
            pdf.set_fill_color(*fundo[g["indice"] % 2])
            pdf.set_xy(x_tab, y)
            pdf.cell(larguras[0], alt, str(n), border=1, align="C", fill=True)
            pdf.set_x(x_cte + larguras[1])
            for w, v in zip(larguras[2:5], [item.get("nf"), item.get("delivery"), item.get("volumes") or ""]):
                pdf.cell(w, alt, caber(v, w), border=1, align="C", fill=True)
            x_obs = x_tab + sum(larguras[:5])
            pdf.rect(x_obs, y, larguras[5], alt, style="DF")
            if obs:
                pdf.set_xy(x_obs + 1, y + (alt - len(linhas_obs) * 4.2) / 2)
                pdf.multi_cell(larguras[5] - 2, 4.2, obs, align="L")
            y += alt
        fechar_segmento(y)
        # linha mais grossa separando um CT-e do próximo
        pdf.set_line_width(0.5)
        pdf.line(x_tab, y, x_tab + sum(larguras), y)
        pdf.set_line_width(0.2)

    # total
    if y + alt_linha > limite:
        nova_pagina()
        y = 17
    pdf.set_xy(x_tab, y)
    fonte(9, True)
    pdf.cell(sum(larguras[:4]), alt_linha, txt(f"TOTAL · {len(rom['itens'])} nota(s) · {len(grupos)} CT-e"),
             border=1, align="R")
    pdf.cell(larguras[4], alt_linha, str(_total(rom)), border=1, align="C")
    pdf.cell(larguras[5], alt_linha, "", border=1)
    y += alt_linha + 8

    # resumo por CT-e: um CT-e por linha, com destinatário e endereço de entrega
    if grupos:
        larg_res = [12, 64, 13, 13, 20]
        cab_res = ["CT-e", "DESTINATÁRIO · ENTREGA", "NOTAS", "VOL.", "Nº CT-e"]
        alt_res = 10

        def cabecalho_resumo(y):
            fonte(10, True)
            pdf.set_xy(x_tab, y)
            pdf.cell(sum(larg_res), 6, txt("RESUMO POR CT-e"))
            y += 7
            pdf.set_xy(x_tab, y)
            fonte(7.5, True)
            pdf.set_fill_color(225, 228, 233)
            for w, c in zip(larg_res, cab_res):
                pdf.cell(w, alt_cab, txt(c), border=1, align="C", fill=True)
            return y + alt_cab

        if y + 13 + alt_cab + alt_res > limite:
            nova_pagina()
            y = 17
        y = cabecalho_resumo(y)
        for g in grupos:
            if y + alt_res > limite:
                nova_pagina()
                y = cabecalho_resumo(17)
            pdf.set_xy(x_tab, y)
            fonte(10, True)
            pdf.cell(larg_res[0], alt_res, str(g["numero"]), border=1, align="C")
            x_dest = x_tab + larg_res[0]
            pdf.rect(x_dest, y, larg_res[1], alt_res)
            fonte(8, True)
            pdf.set_xy(x_dest + 1, y + 1)
            pdf.cell(larg_res[1] - 2, 4, caber(g["dest_nome"] or "(sem dados do XML)", larg_res[1] - 2))
            fonte(7)
            local = " – ".join(p for p in [g["endereco"], "/".join(p for p in [g["cidade"], g["uf"]] if p)] if p)
            pdf.set_xy(x_dest + 1, y + 5)
            pdf.cell(larg_res[1] - 2, 4, caber(local, larg_res[1] - 2))
            fonte(9)
            pdf.set_xy(x_dest + larg_res[1], y)
            pdf.cell(larg_res[2], alt_res, str(len(g["itens"])), border=1, align="C")
            pdf.cell(larg_res[3], alt_res, str(g["volumes"]), border=1, align="C")
            pdf.cell(larg_res[4], alt_res, caber(g.get("cte") or "", larg_res[4]), border=1, align="C")
            y += alt_res

    return bytes(pdf.output())


# --------------------------------------------------------------------------
# Excel
# --------------------------------------------------------------------------
def gerar_xlsx(rom, logos):
    try:
        from openpyxl import Workbook
        from openpyxl.drawing.image import Image as XLImage
        from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, OneCellAnchor
        from openpyxl.drawing.xdr import XDRPositiveSize2D
        from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
        from openpyxl.utils.units import pixels_to_EMU
    except ImportError:
        raise DependenciaFaltando("Biblioteca openpyxl não instalada. Abra o programa pelo Iniciar.bat para instalar.")

    wb = Workbook()
    ws = wb.active
    ws.title = "Romaneio"

    # A #, B CT-e, C NF, D delivery, E volumes, F obs | G espaço | H-J bloco da transportadora
    larguras = {"A": 5, "B": 8, "C": 14, "D": 15, "E": 10, "F": 30, "G": 2, "H": 13, "I": 13, "J": 13}
    for col, w in larguras.items():
        ws.column_dimensions[col].width = w
    px_col = {c: int(w * 7 + 5) for c, w in larguras.items()}  # aproximação usada pelo Excel
    ALT_LINHA = 18  # pt, altura das linhas da tabela e do bloco (a partir da linha 6)

    def px_linha(r):
        alt = ws.row_dimensions[r].height
        return (alt if alt else 15) * 4 / 3

    fino = Side(style="thin", color="000000")
    grosso = Side(style="medium", color="000000")
    borda = Border(left=fino, right=fino, top=fino, bottom=fino)
    centro = Alignment(horizontal="center", vertical="center")
    fundos = [None, PatternFill("solid", fgColor="EEF1F5")]

    def mesclar(intervalo, valor=None, fonte=None, alinh=centro, planilha=None):
        planilha = planilha or ws
        planilha.merge_cells(intervalo)
        primeira = planilha[intervalo.split(":")[0]]
        if valor is not None:
            primeira.value = valor
        if fonte:
            primeira.font = fonte
        primeira.alignment = alinh
        for linha in planilha[intervalo]:
            for c in linha:
                c.border = borda

    def imagem(dados, col, linha, larg_px, alt_px, dx=0):
        """Insere a imagem centralizada numa caixa que começa na célula col+linha (+dx pixels)."""
        if not dados:
            return
        iw, ih = _encaixar(dados, larg_px - 12, alt_px - 12)
        img = XLImage(io.BytesIO(dados))
        img.width, img.height = iw, ih
        off_x, off_y = dx + (larg_px - iw) / 2, (alt_px - ih) / 2
        col_idx = ord(col) - ord("A")
        # o deslocamento precisa ficar dentro da primeira célula: avança colunas/linhas inteiras antes
        while off_x > px_col[chr(ord("A") + col_idx)]:
            off_x -= px_col[chr(ord("A") + col_idx)]
            col_idx += 1
        lin_idx = linha - 1
        while off_y > px_linha(lin_idx + 1):
            off_y -= px_linha(lin_idx + 1)
            lin_idx += 1
        marcador = AnchorMarker(col=col_idx, colOff=pixels_to_EMU(off_x), row=lin_idx, rowOff=pixels_to_EMU(off_y))
        img.anchor = OneCellAnchor(_from=marcador, ext=XDRPositiveSize2D(pixels_to_EMU(iw), pixels_to_EMU(ih)))
        ws.add_image(img)

    total = _total(rom)
    data = _data_br(rom["data"])
    grupos = _montar_grupos(rom)

    # topo
    imagem(logos.get("empresa"), "A", 1, px_col["A"] + px_col["B"] + px_col["C"] + px_col["D"], 4 * px_linha(1))
    ws["H2"] = f"Romaneio nº {rom['id']}"
    ws["H3"] = f"Filial {rom['filial']}"
    for ref in ("H2", "H3"):
        ws.merge_cells(f"{ref}:J{ref[1:]}")
        ws[ref].alignment = Alignment(horizontal="right")
        ws[ref].font = Font(color="595959", size=10)
    ws.merge_cells("A5:F5")
    ws["A5"] = f"DATA: {data}"
    ws["A5"].font = Font(bold=True, size=12)
    ws["A5"].alignment = centro

    # tabela agrupada por CT-e
    cab = 6
    for i, titulo in enumerate(COLUNAS, start=1):
        c = ws.cell(row=cab, column=i, value=titulo)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="E1E4E9")
        c.alignment = centro
        c.border = borda
    linha, n = cab, 0
    for g in grupos:
        inicio = linha + 1
        fundo = fundos[g["indice"] % 2]
        for item in g["itens"]:
            linha += 1
            n += 1
            nf = str(item.get("nf") or "")
            valores = [n, None, int(nf) if nf.isdigit() else nf, str(item.get("delivery") or ""),
                       int(item.get("volumes") or 0) or None, item.get("obs") or ""]
            for i, v in enumerate(valores, start=1):
                c = ws.cell(row=linha, column=i, value=v)
                c.border = borda
                c.alignment = Alignment(horizontal="left" if i == 6 else "center", vertical="center", wrap_text=(i == 6))
                if fundo:
                    c.fill = fundo
            ws.cell(row=linha, column=4).number_format = "@"  # delivery como texto
            # observação longa quebra em linhas: aumenta a altura para caber
            linhas_obs = max(1, -(-len(valores[5]) // 32))
            ws.row_dimensions[linha].height = ALT_LINHA if linhas_obs == 1 else 15 * linhas_obs + 3
        # coluna CT-e mesclada no grupo inteiro
        ws.merge_cells(start_row=inicio, start_column=2, end_row=linha, end_column=2)
        c = ws.cell(row=inicio, column=2, value=g["numero"])
        c.font = Font(bold=True, size=13)
        c.alignment = centro
        for r in range(inicio, linha + 1):
            cel = ws.cell(row=r, column=2)
            cel.border = borda
            if fundo:
                cel.fill = fundo
        # borda mais grossa embaixo do último item do grupo
        for col in range(1, 7):
            cel = ws.cell(row=linha, column=col)
            cel.border = Border(left=fino, right=fino, top=fino, bottom=grosso)
    linha += 1
    ws.merge_cells(f"A{linha}:D{linha}")
    ws.cell(row=linha, column=1, value=f"TOTAL · {len(rom['itens'])} nota(s) · {len(grupos)} CT-e")
    ws.cell(row=linha, column=5, value=total)
    for i in range(1, 7):
        c = ws.cell(row=linha, column=i)
        c.border = borda
        c.font = Font(bold=True)
        c.alignment = Alignment(horizontal="right" if i <= 4 else "center", vertical="center")
    ultima_tabela = linha
    for r in range(cab, max(ultima_tabela, 27) + 1):
        if not ws.row_dimensions[r].height:
            ws.row_dimensions[r].height = ALT_LINHA

    # bloco da transportadora
    largura_bloco = px_col["H"] + px_col["I"] + px_col["J"]
    mesclar("H6:J7", "Transportadora", Font(size=16))
    mesclar("H8:J9", rom.get("transportadora") or "", Font(size=16))
    mesclar("H10:J19")
    imagem(logos.get("transportadora"), "H", 10, largura_bloco, sum(px_linha(r) for r in range(10, 20)))
    mesclar("H20:J22")
    parceiros = [p for p in logos.get("parceiros", []) if p]
    alt_parceiros = sum(px_linha(r) for r in range(20, 23))
    for i, p in enumerate(parceiros):
        # cada logo ocupa uma fatia igual do bloco
        fatia = largura_bloco / len(parceiros)
        imagem(p, "H", 20, fatia, alt_parceiros, dx=i * fatia)
    esquerda = Alignment(horizontal="left", vertical="center", indent=1)
    for i, campo in enumerate(["NOME:", "RG:", "PLACA:", f"DATA: {data}", f"VOLUMES: {total}"]):
        mesclar(f"H{23 + i}:J{23 + i}", campo, Font(size=12), esquerda)

    # impressão: A4 retrato, cabe na largura, repete o cabeçalho da tabela
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.orientation = "portrait"
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.page_margins.left = ws.page_margins.right = 0.4
    ws.page_margins.top = ws.page_margins.bottom = 0.5
    ws.print_title_rows = f"{cab}:{cab}"
    ws.print_area = f"A1:J{max(ultima_tabela, 27)}"
    ws.sheet_view.showGridLines = False

    # segunda aba: um CT-e por linha
    wr = wb.create_sheet("Resumo CT-e")
    titulos = ["CT-e", "Destinatário", "CNPJ/CPF", "Endereço de entrega", "Cidade", "UF",
               "Data", "Notas", "Volumes", "NFs", "Nº CT-e",
               "Peso (kg)", "Valor NFs", "Frete s/ ICMS", "ICMS %", "ICMS", "Frete total", "Tabela · destino / aviso"]
    for col, w in zip("ABCDEFGHIJKLMNOPQR", [7, 34, 18, 40, 20, 5, 11, 7, 9, 30, 12, 10, 13, 13, 7, 11, 13, 40]):
        wr.column_dimensions[col].width = w
    for i, t in enumerate(titulos, start=1):
        c = wr.cell(row=1, column=i, value=t)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="E1E4E9")
        c.border = borda
        c.alignment = centro
    info = {g["numero"]: g for g in rom.get("grupos") or []}
    for r, g in enumerate(grupos, start=2):
        extra = info.get(g["numero"], {})
        ok = extra.get("frete_status") == "ok"
        valores = [g["numero"], g["dest_nome"], extra.get("dest_doc", ""), g["endereco"], g["cidade"], g["uf"],
                   _data_br(rom["data"]), len(g["itens"]), g["volumes"],
                   ", ".join(str(i.get("nf") or "") for i in g["itens"]), g["cte"],
                   extra.get("peso"), extra.get("valor_nf"),
                   extra.get("frete_sem_icms") if ok else None, extra.get("icms_aliquota") if ok else None,
                   extra.get("icms_valor") if ok else None, extra.get("frete_total") if ok else None,
                   (f"{extra.get('frete_tabela') or ''} · {extra.get('frete_destino') or ''}" if ok
                    else (extra.get("frete_msg") or "frete não calculado"))]
        for i, v in enumerate(valores, start=1):
            c = wr.cell(row=r, column=i, value=v)
            c.border = borda
            c.alignment = Alignment(horizontal="center" if i in (1, 6, 7, 8, 9, 11, 15) else
                                    "right" if i in (12, 13, 14, 16, 17) else "left",
                                    vertical="center", wrap_text=(i in (10, 18)))
            if i in (13, 14, 16, 17):
                c.number_format = '"R$" #,##0.00'
            elif i == 12:
                c.number_format = "#,##0.000"
        wr.cell(row=r, column=3).number_format = "@"
    wr.freeze_panes = "A2"
    if grupos:
        wr.auto_filter.ref = f"A1:R{len(grupos) + 1}"
        # total de frete
        tot = len(grupos) + 2
        wr.cell(row=tot, column=16, value="Total").font = Font(bold=True)
        c = wr.cell(row=tot, column=17, value=f"=SUM(Q2:Q{tot - 1})")
        c.font = Font(bold=True)
        c.number_format = '"R$" #,##0.00'
    wr.page_setup.orientation = "landscape"
    wr.sheet_properties.pageSetUpPr.fitToPage = True
    wr.page_setup.fitToWidth = 1
    wr.page_setup.fitToHeight = 0

    saida = io.BytesIO()
    wb.save(saida)
    return saida.getvalue()


# --------------------------------------------------------------------------
# Planilha de deliveries (upload)
# --------------------------------------------------------------------------
def ler_planilha(dados, nome):
    """Lê .xlsx/.xlsm ou .csv e devolve (cabecalhos, linhas). O cabeçalho é a
    primeira linha com pelo menos duas células preenchidas."""
    ext = Path(nome or "").suffix.lower()
    if ext in (".xlsx", ".xlsm"):
        try:
            from openpyxl import load_workbook
        except ImportError:
            raise DependenciaFaltando("Biblioteca openpyxl não instalada. Abra o programa pelo Iniciar.bat para instalar.")
        wb = load_workbook(io.BytesIO(dados), read_only=True, data_only=True)
        ws = wb.active
        linhas = [list(l) for l in ws.iter_rows(values_only=True)]
        wb.close()
    elif ext in (".csv", ".txt"):
        import csv
        try:
            texto = dados.decode("utf-8-sig")
        except UnicodeDecodeError:
            texto = dados.decode("cp1252", errors="replace")
        amostra = texto[:5000]
        delim = max(";,\t", key=amostra.count)
        linhas = [l for l in csv.reader(io.StringIO(texto), delimiter=delim)]
    elif ext == ".xls":
        raise ValueError("Formato .xls antigo não é suportado. Abra no Excel e salve como .xlsx.")
    else:
        raise ValueError("Envie uma planilha .xlsx ou .csv.")

    def vazio(v):
        return v is None or str(v).strip() == ""

    inicio = next((i for i, l in enumerate(linhas) if sum(not vazio(v) for v in l) >= 2), None)
    if inicio is None:
        raise ValueError("Não encontrei dados na planilha (é preciso um cabeçalho com ao menos duas colunas).")
    cab = linhas[inicio]
    cabecalhos = [str(v).strip() if not vazio(v) else f"Coluna {i + 1}" for i, v in enumerate(cab)]
    corpo = [l for l in linhas[inicio + 1:] if any(not vazio(v) for v in l)]
    return cabecalhos, corpo
