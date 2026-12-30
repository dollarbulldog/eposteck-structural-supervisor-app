import io,unittest
from openpyxl import Workbook
from pile_check import parse_pile_workbook,check_piles,pile_conclusion
class TestPile(unittest.TestCase):
    def make_data(self):
        w=Workbook();s=w.active;s.title="PileLayout 35 "
        s.append(["Story","Point","Load","FX","FY","FZ",None,None,"Story","Point","Load","FZ",None])
        s.append(["BASE",1,"WS01",0,0,260,"=F2/250",None,"BASE",1,"WS01",260,"=L2/250"])
        s.append(["BASE",2,"WS01",0,0,250,"=F3/250"])
        s.append(["BASE",3,"WS01",0,0,50,"=F4/250"])
        s.append(["BASE",1,"WS02",0,0,-10,"=F5/250"])
        s.append(["BASE",1,"ULS",0,0,900,"=F6/250"])
        b=io.BytesIO();w.save(b);return b.getvalue()
    def model(self):
        return {"column_geometry":{"point_mapping_version":1,"rows":[{"screen":"foundation_candidate","bottom_point":str(p),"lower_storey":"BASE","B_m":size,"D_m":size,"member":str(p),"section":f"DV{int(size*100)}"} for p,size in [(1,.35),(2,.5),(4,.35)]]},"combinations":{}}
    def test_formula_dedup_and_mapping(self):
        rows=parse_pile_workbook(self.make_data(),"pile.xlsx")["rows"]
        self.assertEqual(len(rows),5)
        self.assertEqual(rows[0]["allowable_native"],250)
        self.assertEqual(len(rows[0]["sources"]),2)
        r=check_piles(rows,self.model())
        self.assertEqual(r["covered"],1);self.assertEqual(r["expected"],3)
        self.assertEqual(r["over_limit_piles"],1);self.assertEqual(r["over_limit_checks"],1)
        self.assertEqual(r["uplift_checks"],1);self.assertEqual(r["excluded"]["pile_type_mismatch"],1)
        self.assertEqual(r["excluded"]["unmatched_joint"],1)
        self.assertAlmostEqual(r["worst"]["ratio"],1.04)
        self.assertFalse(r["confirmed"])
    def test_uls_not_compared_and_unexported_case(self):
        rows=parse_pile_workbook(self.make_data(),"pile.xlsx")["rows"]
        r=check_piles(rows,self.model(),["ULS","SLS"])
        self.assertEqual(r["combos"],["SLS"]);self.assertEqual(r["covered"],0)
        self.assertIn("Cannot assess",pile_conclusion(r))
        self.assertTrue(any("strength" in x for x in r["combo_warnings"]))
    def test_explicit_allowable_conflicting(self):
        w=Workbook();s=w.active;s.title="Pile results";s.append(["Story","Point","Load","FZ","SAFE LOAD"])
        s.append(["BASE",1,"WS01",100,250]);s.append(["BASE",1,"WS01",105,200])
        b=io.BytesIO();w.save(b)
        rows=parse_pile_workbook(b.getvalue(),"x.xlsx")["rows"]
        r=check_piles(rows,self.model())
        self.assertEqual(r["unknown_checks"],1);self.assertIsNone(r["worst"])
    def test_missing_capacity_filled_only_with_source(self):
        w=Workbook();s=w.active;s.append(["Story","Point","Load","FZ"]);s.append(["BASE",1,"WS01",100])
        b=io.BytesIO();w.save(b);rows=parse_pile_workbook(b.getvalue(),"x.xlsx")["rows"]
        self.assertEqual(check_piles(rows,self.model())["unknown_checks"],1)
        r=check_piles(rows,self.model(),unit="kN",confirmed=True,overrides={"DV35":{"allowable":125,"source":"Geotechnical report p. 7"}})
        self.assertAlmostEqual(r["worst"]["ratio"],0.8)
    def test_workbook_only_is_not_model_match(self):
        rows=parse_pile_workbook(self.make_data(),"pile.xlsx")["rows"]
        r=check_piles(rows)
        self.assertFalse(r["has_model"])
        self.assertIn("Workbook-only",pile_conclusion(r))
if __name__=="__main__":unittest.main()
