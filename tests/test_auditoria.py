import http.client
import io
import json
import tempfile
import threading
import unittest
import zipfile
from pathlib import Path
from unittest.mock import patch

from openpyxl import load_workbook

import app


def cte_xml(numero):
    return f"""<cteProc xmlns="http://www.portalfiscal.inf.br/cte">
  <CTe><infCte Id="CTe{numero:044d}">
    <ide><nCT>{numero}</nCT><serie>1</serie><dhEmi>2026-06-15T09:00:00-03:00</dhEmi>
      <tpCTe>0</tpCTe><cMunIni>4106902</cMunIni><xMunIni>Curitiba</xMunIni><UFIni>PR</UFIni>
      <cMunFim>3550308</cMunFim><xMunFim>São Paulo</xMunFim><UFFim>SP</UFFim></ide>
    <emit><CNPJ>11111111000100</CNPJ><xNome>Transportadora Fictícia</xNome></emit>
    <rem><CNPJ>22222222000100</CNPJ><xNome>Remetente Fictício</xNome></rem>
    <dest><CNPJ>33333333000100</CNPJ><xNome>Destino Fictício</xNome>
      <enderDest><xLgr>Rua de Teste</xLgr><nro>10</nro><cMun>3550308</cMun><CEP>01001000</CEP></enderDest></dest>
    <vPrest><vTPrest>120.00</vTPrest>
      <Comp><xNome>Frete peso</xNome><vComp>90.00</vComp></Comp>
      <Comp><xNome>Outros serviços</xNome><vComp>30.00</vComp></Comp></vPrest>
    <infCTeNorm><infCarga><vCarga>500.00</vCarga>
      <infQ><cUnid>01</cUnid><tpMed>Peso bruto</tpMed><qCarga>10.00</qCarga></infQ>
      <infQ><cUnid>01</cUnid><tpMed>Peso base</tpMed><qCarga>30.00</qCarga></infQ>
      <infQ><cUnid>00</cUnid><tpMed>Volume</tpMed><qCarga>0.10</qCarga></infQ>
    </infCarga><infDoc><infNFe><chave>{numero + 1000:044d}</chave></infNFe></infDoc></infCTeNorm>
  </infCte></CTe><protCTe><infProt><cStat>100</cStat></infProt></protCTe>
</cteProc>""".encode()


def lote_zip():
    arquivo = io.BytesIO()
    with zipfile.ZipFile(arquivo, "w", zipfile.ZIP_DEFLATED) as zipado:
        zipado.writestr("fatura/cte-101.xml", cte_xml(101))
        zipado.writestr("fatura/cte-102.xml", cte_xml(102))
        zipado.writestr("fatura/nfe.xml", "<nfeProc/>")
    return arquivo.getvalue()


class AuditoriaTest(unittest.TestCase):
    def setUp(self):
        pasta = tempfile.TemporaryDirectory()
        self.addCleanup(pasta.cleanup)
        self.db = Path(pasta.name) / "etiquetas.db"
        banco_temporario = patch.object(app, "ARQ_BANCO", self.db)
        banco_temporario.start()
        self.addCleanup(banco_temporario.stop)

    def requisicao(self, rota, dados=None, status=200):
        con = http.client.HTTPConnection(*self.servidor.server_address, timeout=5)
        try:
            if dados is None:
                con.request("GET", rota)
            else:
                corpo = dados if isinstance(dados, bytes) else json.dumps(dados).encode()
                con.request("POST", rota, corpo, {"X-Requested-With": "etiquetas"})
            resposta = con.getresponse()
            corpo = resposta.read()
            self.assertEqual(resposta.status, status, corpo[:200])
            if resposta.headers.get_content_type() == "application/json":
                return json.loads(corpo)
            return corpo
        finally:
            con.close()

    def test_auditoria_do_upload_ate_as_exportacoes(self):
        app.iniciar_banco()
        self.servidor = app.ThreadingHTTPServer(("127.0.0.1", 0), app.Handler)
        self.addCleanup(self.servidor.server_close)
        thread = threading.Thread(target=self.servidor.serve_forever)
        thread.start()
        self.addCleanup(thread.join)
        self.addCleanup(self.servidor.shutdown)

        self.assertIn(b"Auditoria de frete de CT-e", self.requisicao("/"))
        for rota in ("/api/notas", "/api/dashboard", "/api/romaneios", "/api/relatorio/frete/geral"):
            self.requisicao(rota, status=404)
        tabela = {
            "nome": "Contrato de exemplo",
            "vig_inicio": "2026-01-01",
            "vig_fim": "2026-12-31",
            "origem_uf": "PR",
            "cnpjs_nf": ["22222222000100"],
            "cnpjs_cte": ["11111111"],
            "regras": {
                "icms": {"modo": "nao"},
                "cubagem": {"fator": 300},
                "destinos": [{"id": "sp", "nome": "SP", "tipo": "uf", "uf": "SP"}],
                "taxas": [
                    {"id": "peso", "nome": "Frete peso", "tipo": "kg", "padrao": {"valor": 3}},
                    {"id": "pedagio", "nome": "Pedágio", "tipo": "fixo", "padrao": {"valor": 7}},
                    {"id": "gris", "nome": "GRIS", "tipo": "fixo", "padrao": {"valor": 3}},
                ],
            },
        }
        tid = self.requisicao("/api/frete/tabela/salvar", tabela)["id"]
        self.requisicao("/api/frete/tabela/salvar", {
            **tabela, "nome": "Contrato futuro", "vig_inicio": "2027-01-01", "vig_fim": "",
        })
        aid = self.requisicao("/api/auditoria/nova", {"nome": "Fatura fictícia", "tolerancia": "0,10"})["id"]
        upload = f"/api/auditoria/upload?id={aid}&nome="
        self.assertEqual(self.requisicao(upload + "cte-101.xml", cte_xml(101))["novos"], 1)
        self.assertEqual(self.requisicao(upload + "fatura.zip", lote_zip()),
                         {"novos": 1, "repetidos": 1, "ignorados": 1, "erros": []})

        dados = self.requisicao("/api/auditoria/processar", {"id": aid})
        for cte in dados["ctes"]:
            self.assertEqual((cte["cobrado"], cte["esperado"], cte["diferenca"], cte["status"]),
                             (120, 100, 20, "a_mais"))
            self.assertEqual(cte["resultado"]["tabela_id"], tid)
            self.assertEqual(cte["resultado"]["peso_info"]["taxado"], 30)
            self.assertEqual(cte["resultado"]["peso_info"]["situacao"], "cubado")
        resumo = dados["auditoria"]["resumo"]
        self.assertEqual(resumo["grupos"][0]["esperado_agrupado"], 190)
        self.assertEqual((resumo["dif_tarifa"], resumo["perda_agrupamento"], resumo["diferenca"]), (40, 10, 50))

        dados = self.requisicao("/api/auditoria/equivalencia", {
            "id": aid, "tabela_id": tid, "componente": "Outros serviços", "taxas": ["pedagio", "gris"],
        })
        manual = next(p for p in dados["ctes"][0]["resultado"]["pareamento"] if p.get("manual"))
        self.assertEqual((manual["valor_calc"], manual["valor_cobrado"], manual["diferenca"]), (10, 30, 20))

        dados = self.requisicao("/api/auditoria/processar", {"id": aid, "tolerancia": "20,00"})
        self.assertEqual(dados["auditoria"]["resumo"]["contagem"], {"ok": 2})
        self.assertEqual(self.requisicao("/api/auditorias")["auditorias"][0]["qtde"], 2)
        self.assertEqual(self.requisicao(f"/api/auditoria?id={aid}"), dados)

        exportar = f"/api/auditoria/exportar?id={aid}&formato="
        with io.BytesIO(self.requisicao(exportar + "xlsx")) as arquivo:
            planilha = load_workbook(arquivo, read_only=True)
            try:
                self.assertEqual(planilha.sheetnames, ["Resumo", "CT-e", "Memória", "Agrupamento"])
                resumo_excel = dict(planilha["Resumo"].values)
                self.assertEqual(resumo_excel["Diferença total"], 50)
            finally:
                planilha.close()
        with io.BytesIO(self.requisicao(exportar + "xlsx&memoria=0")) as arquivo:
            planilha = load_workbook(arquivo, read_only=True)
            try:
                self.assertNotIn("Memória", planilha.sheetnames)
            finally:
                planilha.close()
        self.assertTrue(self.requisicao(exportar + "pdf").startswith(b"%PDF-"))
        self.assertTrue(self.requisicao(exportar + "pdf&memoria=0").startswith(b"%PDF-"))

    def test_inicializacao_preserva_banco_existente(self):
        with app.banco() as con:
            con.executescript("""
                CREATE TABLE frete_tabela (
                    id INTEGER PRIMARY KEY, nome TEXT, transportadora TEXT, emit_cnpj TEXT,
                    origem_uf TEXT, vig_inicio TEXT, vig_fim TEXT, regras TEXT, atualizado_em TEXT
                );
                INSERT INTO frete_tabela VALUES (
                    9, 'Contrato antigo', '', '22222222000100', 'PR', '2025-01-01', '', '{}', '2025-01-01'
                );
                CREATE TABLE log (id INTEGER PRIMARY KEY, data_hora TEXT);
                INSERT INTO log VALUES (3, '2000-01-01');
            """)
            app.auditoria.criar_tabelas(con)
            con.execute("INSERT INTO auditoria (id, nome, tolerancia) VALUES (7, 'Fatura antiga', 0.10)")
            con.execute("INSERT INTO auditoria_cte (auditoria_id, dados) VALUES (7, ?)",
                        (json.dumps(app.auditoria.ler_cte(cte_xml(101))),))
            app.auditoria.salvar_equivalencia(con, 9, "Outros serviços", ["pedagio", "gris"])
            antes = {t: con.execute(f"SELECT * FROM {t}").fetchall()
                     for t in ("log", "auditoria", "auditoria_cte", "auditoria_equivalencia")}

        app.iniciar_banco()
        app.iniciar_banco()
        tabela = app.obter_tabela_frete({"id": 9})["tabela"]
        self.assertEqual(tabela["cnpjs_nf"], ["22222222000100"])
        self.assertEqual(tabela["fluxo"], "emitente")
        self.assertEqual(app.obter_auditoria({"id": 7})["ctes"][0]["dados"]["numero"], "101")
        with app.banco() as con:
            for t, linhas in antes.items():
                self.assertEqual(con.execute(f"SELECT * FROM {t}").fetchall(), linhas)
            self.assertIsNone(con.execute("SELECT name FROM sqlite_master WHERE name = 'romaneio'").fetchone())
            self.assertEqual(con.execute("PRAGMA integrity_check").fetchone()[0], "ok")
