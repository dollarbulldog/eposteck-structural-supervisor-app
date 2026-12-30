import unittest,time,threading
from unittest.mock import patch
from engine import manifest,extract_e2k,is_pdf,upload_type
from e2k_check import inspect_e2k
from analysis_runner import Run,DEFAULTS,scan_tasks,checklist_batches
from checklist_check import material_screen
E2K=b'''$ PROGRAM INFORMATION
PROGRAM "ETABS" VERSION "9.7.1"
UNITS "KN" "M"
MATERIAL "C28" DESIGNTYPE "CONCRETE" FC 28000 FY 395000
FRAMESECTION "C1" MATERIAL "C28" SHAPE "Rectangular" D 0.3 B 0.3
LINE "C1" COLUMN "1" "1" 1
LINEASSIGN "C1" "STORY1" SECTION "C1"
POINTASSIGN "1" "BASE" RESTRAINT "UX UY RX RY RZ"
POINTASSIGN "1" "BASE" SPUZ 30000
LOADCASE "DEAD" TYPE "DEAD" SELFWEIGHT 1
AREALOAD "F1" "STORY1" TYPE "UNIFF" DIR "GRAV" LC "LIVE" FVAL 2
'''
def state_for(files):
    return {"manifest":manifest(files),"scans":[],"errors":{},"category_errors":{},"findings":[],"reviewed_categories":[],"answers":{},"checklist_findings":[],"language":"English"}
class TestAnalysis(unittest.TestCase):
    def test_e2k(self):
        r=inspect_e2k(E2K);self.assertEqual(r["materials"][0]["FC_MPa"],28)
        self.assertEqual(r["supports"][0]["spring_components_native"],{"SPUZ":30000})
        self.assertEqual(r["supports"][0]["unlisted_dof"],"")
        self.assertEqual(r["assigned_materials"][0]["object_type"],"COLUMN")
        self.assertEqual(upload_type("MODEL.E2K"),"ETABS")
        self.assertFalse(is_pdf(manifest([("m.e2k","ETABS",E2K)])[0]))
        s=extract_e2k(manifest([("m.e2k","ETABS",E2K)])[0],E2K,"English")
        f=material_screen({"rule":"Use fc' > 30 Mpa for column and Shear wall"},[s])
        self.assertEqual(f["status"],"concern")
    def test_pause_resume_cancel(self):
        files=[("a.e2k","ETABS",E2K),("b.e2k","ETABS",E2K)]
        state=state_for(files);o={**DEFAULTS,"ai":False,"checklist":False}
        j=Run(state,o,files,"test",None,[],[])
        release=threading.Event()
        def slow(*args):release.wait(2);return extract_e2k(*args)
        with patch("analysis_runner.extract_e2k",side_effect=slow):
            j.advance(state);j.pause();release.set()
            j.future.result(timeout=3);j.advance(state)
            self.assertEqual(len(state["scans"]),1);self.assertEqual(j.status,"paused");self.assertIsNone(j.future)
            j.resume();j.advance(state);j.cancel()
            try:j.future.result(timeout=3)
            except Exception:pass
            j.advance(state)
            self.assertEqual(len(state["scans"]),1);self.assertEqual(j.status,"cancelled")
    def test_exclusion(self):
        files=[("a.e2k","ETABS",E2K)]
        s=state_for(files)
        self.assertEqual(scan_tasks(s,{**DEFAULTS,"e2k":False,"pile":False}),[])
if __name__=="__main__":unittest.main()
