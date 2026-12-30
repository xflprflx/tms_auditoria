"""Formatação de PDF e planilhas Excel da auditoria de CT-e."""
import io
import os


FONTES = [
    (r"C:\Windows\Fonts\arial.ttf", r"C:\Windows\Fonts\arialbd.ttf"),
    ("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf", "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"),
    ("/Library/Fonts/Arial.ttf", "/Library/Fonts/Arial Bold.ttf"),
]


class DependenciaFaltando(Exception):
    pass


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


# PDF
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


def _salvar(wb):
    saida = io.BytesIO()
    wb.save(saida)
    return saida.getvalue()
