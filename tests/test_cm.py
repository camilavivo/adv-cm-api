import io
import base64
import os
import tempfile
import unittest
from pathlib import Path
from docx import Document
from docx.table import _Cell
from fastapi.testclient import TestClient

ROOT = Path(__file__).resolve().parents[1]
TMP = tempfile.TemporaryDirectory()
os.environ["CM_API_KEY"] = "synthetic-test-key"
os.environ["CM_TEMPLATE_PATH"] = str(ROOT / "templates" / "Anexo 01 POP-NO-GQ-165_Rev13.docx")
os.environ["CM_DOWNLOAD_DIR"] = TMP.name
import app
from cm_filler import _right_cell, LABELS

PAYLOAD = {
    "aprovado_pelo_usuario": True, "numero_cm":"CM TESTE-001/2026",
    "data":"2026-12-09", "solicitante":"Solicitante ficticio", "departamento":"Produção",
    "titulo_mudanca":"Revisao de documento administrativo",
    "caracter_mudanca":"Definitiva", "situacao_atual":"Documento ficticio vigente.",
    "alteracao_proposta":"Revisar documento administrativo sem impacto produtivo.",
    "justificativa_mudanca":"Melhorar clareza sem alterar processo.",
    "descricoes_itens":["Documento ficticio A","Documento ficticio B"],
    "numeros_correspondentes":["TESTE-A","TESTE-B"],
    "abrangencia":"Local ADV Farma; documento administrativo.",
    "abrangencia_opcoes":["Local: ADV Farma","Geral"],
    "mudanca_refere_se":["Documento"], "impactos":["Documentação"],
    "classificacao":"MENOR", "justificativa_classificacao":"Sem impacto no status validado.",
    "departamentos_pertinentes":["Produção"],
    "treinamento_necessario":True,"justificativa_treinamento":"Orientar sobre a revisao.",
    "treinamento_executado":None, "plano_implementacao":["Revisar documento; responsavel proposto: Produção."],
    "voe_criterios":"Conferir 100% dos documentos atualizados.",
    "voe_periodo":"30 dias apos implementacao",
    "voe_responsavel":"Produção e GQ",
    "voe_resultados_esperados":"Documentos atualizados sem desvios."
}
HEADERS = {"x-api-key":"synthetic-test-key"}
C = TestClient(app.app)

class Regression(unittest.TestCase):
    def test_health(self):
        r=C.get("/health")
        self.assertTrue(r.json()["template_found"])
        self.assertTrue(r.json()["api_key_configured"])
    def test_approval_and_auth(self):
        for route in ("/fill","/fill_b64","/fill_url"):
            self.assertEqual(C.post(route,json=PAYLOAD).status_code,401)
            self.assertEqual(C.post(route,json={**PAYLOAD,"aprovado_pelo_usuario":False},headers=HEADERS).status_code,409)
            bad={k:v for k,v in PAYLOAD.items() if k!="aprovado_pelo_usuario"}
            self.assertEqual(C.post(route,json=bad,headers=HEADERS).status_code,422)
        old=app.API_KEY
        try:
            app.API_KEY=""
            self.assertEqual(C.post("/fill_url",json=PAYLOAD,headers=HEADERS).status_code,503)
        finally:
            app.API_KEY=old
    def test_validation(self):
        for patch in ({"numero_cm":""},{"classificacao":"X"},{"numeros_correspondentes":["A"]},{"caracter_mudanca":"Temporária"},{"treinamento_executado":True},{"observacoes_finais":"Fechado"},{"classificacao":"MAIOR"}):
            self.assertEqual(C.post("/fill_url",json={**PAYLOAD,**patch},headers=HEADERS).status_code,422,patch)
    def assert_document(self, data, payload):
        src=Document(app.TEMPLATE_PATH)
        doc=Document(io.BytesIO(data))
        self.assertEqual(len(src.tables),len(doc.tables))
        self.assertEqual(len(src.sections),len(doc.sections))
        for a,b in zip(src.tables,doc.tables):
            self.assertEqual(len(a.rows),len(b.rows))
            for ar,br in zip(a.rows,b.rows):
                ac=[_Cell(t,a) for t in ar._tr.tc_lst]; bc=[_Cell(t,b) for t in br._tr.tc_lst]
                self.assertEqual(len(ac),len(bc))
                if len(ac)>=2:
                    self.assertEqual(ac[0].text,bc[0].text)
                if len(ac)==4:
                    self.assertEqual([x.text for x in ac[2:]],[x.text for x in bc[2:]])
        for key in ("ABRANGENCIA","REFERE","IMPACTO","CLASSIF","ANEXOS","TREIN"):
            before=_right_cell(src,LABELS[key]).text
            after=_right_cell(doc,LABELS[key]).text
            self.assertEqual(before.count("☐"),after.count("☐")+after.count("☒"))
        self.assertIn("☒",_right_cell(doc,LABELS["CLASSIF"]).text)
        self.assertEqual(_right_cell(doc,LABELS["NUM_CORR"]).text,"\n".join(payload["numeros_correspondentes"]))
        self.assertIn(payload["voe_resultados_esperados"],_right_cell(doc,LABELS["VOE"]).text)
        for label in ("RESULTADOS DA VoE","OBSERVAÇÕES FINAIS","GERENCIA DA GQ","RESPONSÁVEL TÉCNICO","TODAS AS AÇÕES DE IMPLEMENTAÇÃO FORAM CONCLUÍDAS E DOCUMENTADAS?","VERIFICAÇÃO DA EFICÁCIA CONCLUÍDA?"):
            self.assertEqual(_right_cell(src,label)._tc.xml,_right_cell(doc,label)._tc.xml)
        hdr="\n".join(c.text for s in doc.sections for t in s.header.tables for r in t.rows for c in r.cells)
        self.assertIn(payload["numero_cm"],hdr)
    def test_documents_and_download(self):
        cases=[PAYLOAD,{**PAYLOAD,"classificacao":"MAIOR","anexos_aplicaveis":["Análise de Risco"],"caracter_mudanca":"Temporária","retorno_mudanca_temp":"Apos testes; retornar a revisao original."},{**PAYLOAD,"classificacao":"CRÍTICA","anexos_aplicaveis":["Análise de Risco","MIR","PATE"],"mudanca_refere_se":["Produto"],"impactos":["Validação","BPF"]}]
        for i, p in enumerate(cases, 1):
            r=C.post("/fill_url",json=p,headers=HEADERS)
            self.assertEqual(r.status_code,200,r.text)
            link=r.json()
            self.assertEqual(link["fileUrl"],link["download_url"])
            f=C.get(link["fileUrl"])
            self.assertEqual(f.status_code,200)
            self.assert_document(f.content,p)
            evidence = os.getenv("CM_TEST_ARTIFACT_DIR")
            if evidence:
                Path(evidence).mkdir(parents=True, exist_ok=True)
                (Path(evidence) / f"CM_TESTE_{i:02d}.docx").write_bytes(f.content)
            token=link["fileUrl"].rsplit("/",1)[-1]
            path,_=app.DOWNLOAD_TOKENS[token]
            app.DOWNLOAD_TOKENS[token]=(path,0)
            self.assertEqual(C.get(link["fileUrl"]).status_code,404)
            self.assertFalse(path.exists())
        self.assertEqual(C.get("/downloads/not-a-token").status_code,404)
    def test_binary_and_base64(self):
        r=C.post("/fill",json=PAYLOAD,headers=HEADERS)
        self.assertEqual(r.status_code,200)
        self.assert_document(r.content,PAYLOAD)
        r=C.post("/fill_b64",json=PAYLOAD,headers=HEADERS)
        self.assertEqual(r.status_code,200)
        self.assert_document(base64.b64decode(r.json()["filedata"]),PAYLOAD)
    def test_paginacao(self):
        from docx.oxml.ns import qn
        p={**PAYLOAD,"plano_implementacao":PAYLOAD["plano_implementacao"]*30}
        r=C.post("/fill",json=p,headers=HEADERS)
        self.assertEqual(r.status_code,200)
        self.assert_document(r.content,p)
        doc=Document(io.BytesIO(r.content))
        self.assertFalse(doc.element.body.xpath('./w:p//w:br[@w:type="page"]'))
        self.assertEqual(doc.settings.element.find(qn("w:updateFields")).get(qn("w:val")),"true")
        headings=[p for p in doc.paragraphs if p.text.strip().startswith("SEÇÃO ")]
        self.assertEqual(len(headings),7)
        self.assertTrue(all(p.paragraph_format.keep_with_next for p in headings))
        table=next(t for t in doc.tables if t.cell(0,0).text.strip()=="DEPARTAMENTO")
        self.assertIsNotNone(table.rows[0]._tr.trPr.find(qn("w:tblHeader")))
        plan=next(t for t in doc.tables if t.cell(0,0).text.strip()=="PLANO DE IMPLEMENTAÇÃO")
        self.assertIsNone(plan.rows[0]._tr.trPr.find(qn("w:cantSplit")))
        self.assertIn("30. ",_right_cell(doc,LABELS["PLANO"]).text)
        self.assertTrue(all(row._tr.trPr.find(qn("w:cantSplit")) is not None for row in table.rows))

    def test_mcp(self):
        def rpc(method,params={}):
            return C.post("/mcp",json={"jsonrpc":"2.0","id":1,"method":method,"params":params},headers=HEADERS).json()
        self.assertEqual(rpc("initialize",{"protocolVersion":"2025-06-18"})["result"]["protocolVersion"],"2025-06-18")
        self.assertEqual(rpc("tools/list")["result"]["tools"][0]["name"],"preencher_cm")
        self.assertTrue(rpc("tools/call",{"name":"preencher_cm","arguments":{**PAYLOAD,"aprovado_pelo_usuario":False}})["result"]["isError"])
        self.assertFalse(rpc("tools/call",{"name":"preencher_cm","arguments":PAYLOAD})["result"]["isError"])

if __name__ == "__main__":
    unittest.main(verbosity=2)
