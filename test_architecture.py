import unittest,fitz
import engine
def pdf(n=1):
    d=fitz.open()
    for _ in range(n):d.new_page()
    b=d.tobytes();d.close();return b
class TestArchitecture(unittest.TestCase):
    def test_scope_and_page_detection(self):
        m=engine.manifest([("struct.pdf","Structural",pdf(3)),("arch.pdf","Architectural",pdf(2))])
        state={"manifest":m,"scans":[{"page_id":"D01:P1"}],"reviewed_categories":[]}
        self.assertEqual(len(engine.pending_pdf(m,state["scans"])),2)
        self.assertEqual(len(engine.pending_pdf(m,state["scans"],True)),2)
        self.assertEqual(len(engine.scoped_review(state)[2]),3)
        self.assertEqual(len(engine.scoped_review(state,True)[2]),5)
        self.assertEqual(engine.architecture_status(state),"pending")
        state["manifest"]=m[:1]
        self.assertEqual(engine.architecture_status(state),"not_requested")
    def test_arch_invalidation_preserves_structural_findings(self):
        original=engine.RULES[:]
        rules=[{"id":"R001","category":"Column","rule":"Column","kind":"manual","sources":[]},{"id":"R002","category":engine.ARCH_CATEGORY,"rule":"Compare","kind":"manual","sources":[]}]
        try:
            engine.configure_rules(rules)
            s={"findings":[{"rule_id":"R001"},{"rule_id":"R002"}],"reviewed_categories":["Column",engine.ARCH_CATEGORY],"answers":{"R001":{},"R002":{}},"category_errors":{}}
            engine.invalidate_review(s,True)
            self.assertEqual(s["findings"],[{"rule_id":"R001"}]);self.assertEqual(s["reviewed_categories"],["Column"])
        finally:
            if original:engine.configure_rules(original)
            else:engine.RULES.clear();engine.RULE_MAP.clear();engine.CATEGORIES.clear()
if __name__=="__main__":unittest.main()
