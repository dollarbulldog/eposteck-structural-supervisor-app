import unittest,math
import numpy as np
from ifc_check import *
from engine import manifest,is_ifc,ifc_rows

def box(x0,x1,y0,y1,z0,z1):
    v=np.array([[x0,y0,z0],[x1,y0,z0],[x1,y1,z0],[x0,y1,z0],[x0,y0,z1],[x1,y0,z1],[x1,y1,z1],[x0,y1,z1]],float)
    f=np.array([[0,1,2],[0,2,3],[4,5,6],[4,6,7],[0,1,5],[0,5,4],[1,2,6],[1,6,5],[2,3,7],[2,7,6],[3,0,4],[3,4,7]])
    return v,f
def support(name,*bounds):
    v,f=box(*bounds)
    return {"id":name,"verts":v,"faces":f,"lo":v.min(axis=0),"hi":v.max(axis=0)}
class TestGeometry(unittest.TestCase):
    def test_rotated_column(self):
        v,_=box(-.15,.15,-.25,.25,0,3)
        a=math.pi/5;v[:,:2]=v[:,:2]@np.array([[math.cos(a),-math.sin(a)],[math.sin(a),math.cos(a)]])
        r=rect_geometry(v)
        self.assertAlmostEqual(r["B"],.3,6);self.assertAlmostEqual(r["D"],.5,6)
    def test_clear_faces(self):
        v,_=box(-.15,.15,-.25,.25,0,3.6)
        r=compute_column("id","C1","L1",v,[support("lower",-1,1,-1,1,-.2,.2),support("upper",-1,1,-1,1,3.25,3.6)])
        self.assertAlmostEqual(r["clear_height_m"],3.05);self.assertAlmostEqual(r["ratio"],33.889,3);self.assertEqual(r["screen"],"review_range")
    def test_missing_support(self):
        v,_=box(-.15,.15,-.25,.25,0,4)
        r=compute_column("id","C1","L1",v,[support("low",-1,1,-1,1,-.2,0)])
        self.assertIsNone(r["clear_height_m"]);self.assertEqual(r["screen"],"unknown");self.assertGreater(r["body_ratio"],34)
    def test_intermediate_floor(self):
        v,_=box(-.2,.2,-.2,.2,0,7.2)
        r=compute_column("id","C1","L1",v,[support("lower",-1,1,-1,1,-.2,.2),support("intermediate",-1,1,-1,1,3.2,3.6),support("upper",-1,1,-1,1,7,7.3)])
        self.assertAlmostEqual(r["clear_height_m"],3.4);self.assertEqual(len(r["clear_segments_m"]),2)
    def test_sloped_column(self):
        v,_=box(-.15,.15,-.25,.25,0,3);v[4:,0]+=.2
        self.assertIsNone(rect_geometry(v))
    def test_bands(self):
        self.assertEqual(screening(3.2,1/3)[1],"within_lower_limit")
        self.assertEqual(screening(3.3,1/3)[1],"review_range")
        self.assertEqual(screening(3.5,1/3)[1],"above_range")
    def test_ifc_manifest(self):
        m=manifest([("test.ifc","Structural",b"ISO-10303-21;\nEND-ISO-10303-21;")])
        self.assertTrue(is_ifc(m[0]));self.assertEqual(m[0]["pages"],1)
    def test_no_false_bounding_box_support(self):
        v,_=box(-.15,.15,-.25,.25,0,3.6)
        r=compute_column("id","C1","L1",v,[support("lower",-.01,.01,-1,1,-.2,.2),support("upper",-1,1,-1,1,3.25,3.6)])
        self.assertIsNone(r["clear_height_m"])
if __name__=="__main__":unittest.main()
