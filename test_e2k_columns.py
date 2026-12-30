import unittest
from e2k_check import inspect_e2k
from e2k_columns import column_conclusion
from engine import extract_e2k,manifest
from analysis_runner import scan_tasks,DEFAULTS
DATA=b'''PROGRAM "ETABS" VERSION "9.7.1"
UNITS "KN" "M"
STORY "ROOF" HEIGHT 3.6
STORY "L1" HEIGHT 3.6
STORY "BASE" ELEV 0
POINT "1" 0 0
POINT "2" 4 0
FRAMESECTION "C" SHAPE "Rectangular" D 0.4 B 0.2
FRAMESECTION "B" SHAPE "Rectangular" D 0.5 B 0.25
LINE "C1" COLUMN "1" "1" 1
LINE "C2" COLUMN "2" "2" 2
LINE "B1" BEAM "1" "2" 0
LINEASSIGN "C1" "ROOF" SECTION "C"
LINEASSIGN "C1" "L1" SECTION "C"
LINEASSIGN "C2" "ROOF" SECTION "C"
LINEASSIGN "B1" "ROOF" SECTION "B" CARDINALPT 8 ANG 0
POINTASSIGN "2" "BASE" RESTRAINT "UX UY UZ"
'''
class TestColumns(unittest.TestCase):
    def test_geometry(self):
        g=inspect_e2k(DATA)["column_geometry"]
        self.assertEqual(g["known_heights"],3)
        r=next(r for r in g["rows"] if r["member"]=="C1" and r["storey"]=="ROOF")
        self.assertEqual(r["joint_length_m"],3.6)
        self.assertEqual(r["joint_ratio"],60)
        self.assertEqual(r["estimated_clear_height_m"],3.1)
        self.assertAlmostEqual(r["estimated_clear_ratio"],51.67)
        r=next(r for r in g["rows"] if r["member"]=="C2")
        self.assertEqual(r["joint_length_m"],7.2)
        self.assertEqual(r["screen"],"above_34")
        self.assertIn("3/3",column_conclusion(g))
    def test_unknown_section(self):
        g=inspect_e2k(DATA.replace(b'SHAPE "Rectangular" D 0.4 B 0.2',b'SHAPE "General"'))["column_geometry"]
        self.assertEqual(g["known_heights"],3)
        self.assertEqual(g["counts"]["unknown"],3)
    def test_cached_migration(self):
        d=manifest([("x.e2k","ETABS",DATA)])[0]
        s=extract_e2k(d,DATA,"English")
        del s["scan"]["e2k"]["column_geometry"]
        self.assertEqual(scan_tasks({"manifest":[d],"scans":[s]},DEFAULTS),[("scan",0,0)])
    def test_foundation_candidate(self):
        g=inspect_e2k(DATA.replace(b'"L1"',b'"CAP1"').replace(b'LINEASSIGN "C1" "CAP1" SECTION "C"',b'LINEASSIGN "C1" "CAP1" SECTION "C"\nPOINTASSIGN "1" "BASE" SPUZ 30000'))["column_geometry"]
        self.assertEqual(g["counts"]["foundation_candidate"],1)
        r=next(r for r in g["rows"] if r["screen"]=="foundation_candidate")
        self.assertIsNone(r["estimated_clear_height_m"])
if __name__=="__main__":unittest.main()
