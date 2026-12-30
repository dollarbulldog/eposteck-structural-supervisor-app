"""Per-session cooperative asynchronous analysis; no Streamlit calls in workers."""
from copy import deepcopy
from concurrent.futures import Future
from threading import Thread
from contextvars import copy_context
from collections import deque
from engine import *
DEFAULTS={"pdf":True,"ifc":True,"pmm":True,"e2k":True,"pile":True,"architecture":False,"checklist":True,"ai":True}
def selected(doc,o):
    if is_e2k(doc):return o["e2k"] or o.get("pile",False)
    if is_ifc(doc):return o["ifc"]
    if is_excel(doc):return o.get("pile",False) or (doc["type"]!="Checklist" and o["pmm"]) or (doc["type"] in {"Checklist","PMM + checklist"} and o["checklist"])
    if doc["type"]=="Architectural":return o["architecture"]
    return o["pdf"] or (o["architecture"] and doc["type"]=="Structural")
def core_selected(d,o):
    if not selected(d,o) or d["type"] in {"Architectural","Checklist"}:return False
    if is_pdf(d):return o["pdf"]
    if is_excel(d):return o["pmm"] or o.get("pile",False)
    return True
def evidence_for(state,o,arch=False):
    docs=[d for d in state["manifest"] if (is_pdf(d) and d["type"] in {"Structural","Architectural"})] if arch else [d for d in state["manifest"] if core_selected(d,o)]
    ids=doc_ids(docs)
    scans=[s for s in state["scans"] if s["page_id"] in ids]
    if not o.get("pile"):
        scans=[{**s,"scan":{k:v for k,v in s["scan"].items() if k not in {"pile_rows","pile_warnings","pile_sheets"}}} for s in scans]
    return docs,scans,ids
def launch(fn,*args):
    f=Future()
    def work():
        if f.set_running_or_notify_cancel():
            try:f.set_result(fn(*args))
            except Exception as e:f.set_exception(e)
    context=copy_context()
    Thread(target=lambda:context.run(work),daemon=True).start()
    return f
def run_ai(fn,key,timeout,*args):
    from api_usage_monitor import OpenAI
    with OpenAI(api_key=key,timeout=timeout,max_retries=1) as client:
        return fn(client,*args)
def scan_tasks(state,o):
    done={s["page_id"] for s in state["scans"] if ("e2k" not in s["scan"] or s["scan"]["e2k"].get("column_geometry",{}).get("point_mapping_version")==1) and (not o.get("pile") or "pmm_rows" not in s["scan"] or "pile_rows" in s["scan"])}
    return [("scan",i,p) for i,d in enumerate(state["manifest"]) if selected(d,o) for p in range(d["pages"]) if f'{d["id"]}:P{p+1}' not in done]
def checklist_batches(state,o,size=15):
    if not o["checklist"]:return []
    attached={d["id"] for d in state["manifest"] if selected(d,o) and d["type"] in {"Checklist","PMM + checklist"}}
    done={r["id"] for r in state.get("checklist_findings",[])}
    rows=[{**r,"id":r["document"]+"|"+r["sheet"]+"|"+str(r["row"])+"|"+r.get("kind","checklist")} for r in checklist_rows(state) if r["document"].split(":")[0] in attached]
    rows=[r for r in rows if r["id"] not in done]
    return [rows[i:i+size] for i in range(0,len(rows),size)]
class Run:
    def __init__(self,state,options,files,model,key,rules,guidance):
        self.options=dict(options);self.files=files;self.model=model;self.key=key;self.rules=deepcopy(rules);self.guidance=deepcopy(guidance)
        self.queue=deque(scan_tasks(state,options));self.future=None;self.task=None;self.status="running";self.phase="extract";self.completed=0;self.total=len(self.queue);self.failures=0
    def pause(self):
        if self.status=="running":self.status="paused"
    def resume(self):
        if self.status=="paused":self.status="running"
    def cancel(self):
        self.queue.clear();self.status="cancelled"
        if self.future:self.future.cancel()
    def pending(self):return self.status in {"running","paused"} or (self.future is not None and not self.future.done())
    def label(self,state):
        if not self.task:return self.phase
        if self.task[0]=="scan":return state["manifest"][self.task[1]]["name"]+" · "+str(self.task[2]+1)
        if self.task[0]=="review":return self.task[1]
        return "Uploaded checklist"
    def advance(self,state):
        """Main thread applies results, schedules at most one worker; returns changed flag."""
        changed=False
        if self.future:
            if not self.future.done():return False
            task=self.task;f=self.future;self.future=None;self.task=None
            if self.status=="cancelled":return False
            try:
                result=f.result()
                if task[0]=="scan":
                    state["scans"]=[s for s in state["scans"] if s["page_id"]!=result["page_id"]];state["scans"].append(result);state["errors"].pop(result["page_id"],None)
                elif task[0]=="review":
                    state["findings"].extend(result);state["reviewed_categories"].append(task[1]);state["category_errors"].pop(task[1],None)
                else:
                    state.setdefault("checklist_findings",[]).extend(result)
                    state["category_errors"].pop("Uploaded checklist",None)
            except Exception as e:
                self.failures+=1
                if task[0]=="scan":
                    d=state["manifest"][task[1]];state["errors"][f'{d["id"]}:P{task[2]+1}']=type(e).__name__
                else:state["category_errors"][task[1] if task[0]=="review" else "Uploaded checklist"]=type(e).__name__
            self.completed+=1;changed=True
        if self.status!="running":return changed
        if not self.queue and self.phase=="extract":
            self.phase="review"
            docs,scans,ids=evidence_for(state,self.options)
            done={s["page_id"] for s in scans}
            complete=bool(ids) and done==ids
            if self.options["ai"] and complete and self.key:
                categories=list(dict.fromkeys(r["category"] for r in self.rules if r["category"]!=ARCH_CATEGORY))
                self.queue.extend(("review",c,False) for c in categories if c not in state["reviewed_categories"])
            if self.options["architecture"] and self.key and any(r["category"]==ARCH_CATEGORY for r in self.rules):
                ad,asc,aid=evidence_for(state,self.options,True)
                if {s["page_id"] for s in asc}==aid and {d["type"] for d in ad}>={"Structural","Architectural"} and ARCH_CATEGORY not in state["reviewed_categories"]:
                    self.queue.append(("review",ARCH_CATEGORY,True))
            if complete and self.options["checklist"]:
                from checklist_check import material_screen
                for batch in checklist_batches(state,self.options):
                    for row in batch:
                        finding=material_screen(row,scans)
                        if finding:state.setdefault("checklist_findings",[]).append(finding)
                if self.key:self.queue.extend(("checklist",b) for b in checklist_batches(state,self.options))
            if self.options["architecture"] and (not any(d["type"]=="Structural" for d in evidence_for(state,self.options,True)[0]) or not any(r["category"]==ARCH_CATEGORY for r in self.rules)):
                state["category_errors"][ARCH_CATEGORY]="Missing structural PDF or checklist category";self.failures+=1
            if self.options["checklist"] and checklist_batches(state,self.options) and not complete:
                state["category_errors"]["Uploaded checklist"]="Current project evidence incomplete";self.failures+=1
            self.total=self.completed+len(self.queue);changed=True
        if not self.queue:
            self.status="finished_with_errors" if self.failures else "finished";return True
        self.task=self.queue.popleft()
        if self.task[0]=="scan":
            _,i,p=self.task;d=deepcopy(state["manifest"][i]);data=self.files[i][2]
            if is_ifc(d):self.future=launch(extract_ifc,d,data,state["language"])
            elif is_excel(d):self.future=launch(extract_pmm,d,data,state["language"])
            elif is_e2k(d):self.future=launch(extract_e2k,d,data,state["language"])
            else:
                self.future=launch(run_ai,extract_page,self.key,180,self.model,d,p,data,state["language"],True)
        elif self.task[0]=="review":
            _,category,arch=self.task;docs,scans,_=evidence_for(state,self.options,arch)
            self.future=launch(run_ai,review_category,self.key,300,self.model,category,deepcopy(scans),docs,state["language"],self.guidance,self.rules)
        else:
            _,rows=self.task;docs,scans,_=evidence_for(state,self.options)
            self.future=launch(run_ai,compare_checklist,self.key,300,self.model,rows,deepcopy(scans),docs,state["language"])
        return changed
