import unittest
from pathlib import Path
from engine import upload_type,manifest,pending_pdf,scoped_review,architecture_status
from test_architecture import pdf
from test_pmm_check import workbook
class TestUpload(unittest.TestCase):
    def test_mixed_file_routing(self):
        files=[("S.PDF",upload_type("S.PDF"),pdf(2)),("A.pdf",upload_type("A.pdf","Architectural"),pdf(3)),("calcs.pdf",upload_type("calcs.pdf","Supporting"),pdf()),("columns.xlsx",upload_type("columns.xlsx"),workbook()),("model.IFC",upload_type("model.IFC"),b"ISO-10303-21;\nEND-ISO-10303-21;")]
        docs=manifest(files)
        self.assertEqual([d["type"] for d in docs],["Structural","Architectural","Supporting","PMM","Structural"])
        self.assertEqual([d["pages"] for d in docs],[2,3,1,1,1])
        self.assertEqual(len(pending_pdf(docs,[])),3)
        self.assertEqual(len(pending_pdf(docs,[],True)),3)
        state={"manifest":docs,"scans":[],"reviewed_categories":[]}
        self.assertEqual(architecture_status(state),"pending")
        self.assertEqual(len(scoped_review(state)[2]),5)
        self.assertEqual(len(scoped_review(state,True)[2]),5)
    def test_unknown_extension_and_pdf_role(self):
        for n,r in [("bad.json","Structural"),("a.pdf","Unknown")]:
            with self.assertRaises(ValueError):upload_type(n,r)
        self.assertEqual(upload_type("PMM.XLS"),"PMM")
    def test_single_uploader(self):
        import ast
        tree=ast.parse(Path(__file__).with_name("app.py").read_text())
        calls=[n for n in ast.walk(tree) if isinstance(n,ast.Call) and isinstance(n.func,ast.Attribute) and n.func.attr=="file_uploader"]
        self.assertEqual(len(calls),1)
        kw={k.arg:ast.literal_eval(k.value) for k in calls[0].keywords if k.arg in {"type","accept_multiple_files"}}
        self.assertTrue(kw["accept_multiple_files"])
        self.assertEqual(set(kw["type"]),{"pdf","ifc","xlsx","xls","e2k"})
if __name__=="__main__":unittest.main()
