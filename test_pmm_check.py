import unittest,io
from openpyxl import Workbook
from pmm_check import inspect_pmm,governing_rows,band,parse_ratio
from engine import manifest,extract_pmm,pmm_rows,compact_scans
def workbook():
    w=Workbook();s=w.active;s.title="Column G+W"
    s.append(["Story","ColLine","PMMCombo","PMMRatio","ErrMsg"])
    s.append(["1","C1","A",.7,"No Message"])
    s.append(["1","C1","B",.85,"No Message"])
    s.append(["2","C1","A",1.02,"No Message"])
    s.append(["2","C2","B",None,"Design failed"])
    s.append(["2","C3","A","70%","No Message"])
    s.append(["2","C4","A",.5,"Warning"])
    other=w.create_sheet("Checklist");other.append(["Rule","Status"]);other.append(["Ignore","Yes"])
    s=w.create_sheet("Column G+E");s.append(["Story","ColLine","PMMRatio"]);s.append(["1","C1",.95])
    f=io.BytesIO();w.save(f);return f.getvalue()
class TestPMM(unittest.TestCase):
    def test_parse(self):
        x=inspect_pmm(workbook(),"test.xlsx")
        self.assertEqual(x["matched_sheets"],["Column G+W","Column G+E"])
        self.assertEqual(len(x["rows"]),7)
        g=governing_rows(x["rows"]);self.assertEqual(len(g),5)
        self.assertTrue(any(r["ratio"]==.95 for r in g))
        self.assertTrue(any(r["screen"]=="unknown" for r in g))
        self.assertTrue(any(r["design_message"]=="error: Warning" for r in g))
        self.assertEqual(next(r for r in g if r["ratio"]==1.02)["cell"],"D4")
    def test_boundaries(self):
        self.assertEqual([band(x) for x in [.7,.70001,1,1.00001,None]],["within_target","above_target","above_target","above_1","unknown"])
        self.assertEqual(parse_ratio("70%"),.7)
        self.assertIsNone(parse_ratio("ERROR"));self.assertIsNone(parse_ratio(-.1))
    def test_manifest_and_evidence(self):
        data=workbook();m=manifest([("pmm.xlsx","PMM",data)])
        s=extract_pmm(m[0],data,"English");state={"scans":[s]}
        self.assertEqual(m[0]["format"],"xlsx")
        self.assertEqual(len(pmm_rows(state)),7)
        self.assertNotIn("pmm_rows",compact_scans([s])[0]["scan"])
        with self.assertRaises(ValueError):manifest([("rules.json","PMM",b"{}")])
if __name__=="__main__":unittest.main()
