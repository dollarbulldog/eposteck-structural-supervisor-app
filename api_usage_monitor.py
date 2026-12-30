"""Posteck standard API telemetry: session-scoped, no prompts, files or credentials."""
from contextvars import ContextVar
from datetime import datetime, timezone
from functools import wraps
from threading import Lock

_ACTIVE=ContextVar("eposteck_api_ledger",default=None)
_PURPOSE=ContextVar("eposteck_api_purpose",default="analysis")
_DEPTH=ContextVar("eposteck_api_depth",default=0)

def _value(obj,name,default=None):
    return obj.get(name,default) if isinstance(obj,dict) else getattr(obj,name,default)

def _count(obj,name):
    v=_value(obj,name)
    return v if isinstance(v,int) and not isinstance(v,bool) and v>=0 else None

class Ledger:
    def __init__(self):
        self.lock=Lock()
        self.recent=[]
        self.totals={k:{"responses":0,"completed":0,"errors":0,"incomplete":0,"unknown_usage":0,"input":0,"output":0,"cached":0,"reasoning":0} for k in ("analysis","connection test")}
        self.models={}
    def record(self,purpose,model,response=None,error=None):
        u=_value(response,"usage")
        inp=_count(u,"input_tokens")
        out=_count(u,"output_tokens")
        if inp is None:inp=_count(u,"prompt_tokens")
        if out is None:out=_count(u,"completion_tokens")
        cache=_count(_value(u,"input_tokens_details"),"cached_tokens")
        if cache is None:cache=_count(_value(u,"prompt_tokens_details"),"cached_tokens")
        reasoning=_count(_value(u,"output_tokens_details"),"reasoning_tokens")
        if reasoning is None:reasoning=_count(_value(u,"completion_tokens_details"),"reasoning_tokens")
        status="error" if error is not None else (_value(response,"status") or "completed")
        actual=_value(response,"model") if response is not None else None
        rid=_value(response,"id") if response is not None else None
        row={"UTC":datetime.now(timezone.utc).isoformat(timespec="seconds"),"Purpose":purpose,"Model":actual or model or "unknown","Status":str(status),"Input":inp,"Output":out,"Cached input":cache,"Reasoning output":reasoning,"Response ID":rid,"Error":type(error).__name__ if error is not None else None,"HTTP status":getattr(error,"status_code",None)}
        with self.lock:
            t=self.totals[purpose]
            if error is not None:t["errors"]+=1
            else:
                t["responses"]+=1
                t["completed" if status=="completed" else "incomplete"]+=1
                if actual:self.models[str(actual)]=self.models.get(str(actual),0)+1
            if inp is None or out is None:t["unknown_usage"]+=1
            for key,v in (("input",inp),("output",out),("cached",cache),("reasoning",reasoning)):
                if v is not None:t[key]+=v
            self.recent.append(row)
            self.recent=self.recent[-100:]
    def snapshot(self):
        with self.lock:return {k:dict(v) for k,v in self.totals.items()},[dict(r) for r in self.recent],dict(self.models)

def _wrap(method,ledger):
    @wraps(method)
    def invoke(*args,**kwargs):
        if _DEPTH.get():return method(*args,**kwargs)
        if kwargs.get("stream"):return method(*args,**kwargs)
        depth=_DEPTH.set(1)
        purpose=_PURPOSE.get()
        try:
            response=method(*args,**kwargs)
        except Exception as error:
            ledger.record(purpose,kwargs.get("model"),error=error)
            raise
        else:
            ledger.record(purpose,kwargs.get("model"),response=response)
            return response
        finally:_DEPTH.reset(depth)
    return invoke

def instrument(client,ledger=None):
    """Wrap only non-streaming generation methods on this client's own resources.
    Existing SDK retries/auth/configuration and response objects are unchanged.
    """
    if ledger is None:ledger=_ACTIVE.get()
    if ledger is None:return client
    resources=[(client.responses,("create","parse"))]
    # Current applications use Responses; support non-streaming chat clients too.
    if hasattr(client,"chat"):resources.append((client.chat.completions,("create","parse")))
    for resource,names in resources:
        for name in names:
            method=getattr(resource,name,None)
            if callable(method):setattr(resource,name,_wrap(method,ledger))
    return client

def OpenAI(*args,**kwargs):
    from openai import OpenAI as SDK
    return instrument(SDK(*args,**kwargs))

def connection_test(key,model,ledger):
    """Explicit, minimal billable generation (no project data)."""
    if not key or not model:raise ValueError("Configure API key and model")
    active=_ACTIVE.set(ledger);purpose=_PURPOSE.set("connection test")
    try:
        with OpenAI(api_key=key,timeout=30,max_retries=0) as client:
            return client.responses.create(model=model,input="Reply only OK.",max_output_tokens=128,store=False)
    finally:
        _PURPOSE.reset(purpose);_ACTIVE.reset(active)

def show_monitor(key,model,thai=False):
    """Call after app authorization. Fragment reflects session totals even after
    a background task finishes; never performs an automatic GPT request."""
    import streamlit as st
    def t(en,th):return th if thai else en
    try: identity=str(st.user.get("sub") or st.user.get("email") or "local")
    except Exception: identity="local"
    state_key="_eposteck_api_monitor_v1"
    slot=st.session_state.get(state_key)
    if not slot or slot["identity"]!=identity:
        slot={"identity":identity,"ledger":Ledger()};st.session_state[state_key]=slot
    ledger=slot["ledger"]
    _ACTIVE.set(ledger)
    @st.fragment(run_every=3.0)
    def panel():
        with st.expander(t("OpenAI API monitor","ตรวจสอบการใช้งาน OpenAI API"),expanded=False):
            st.caption(t("Session only · no automatic requests · cached/local calculations use no new tokens","เฉพาะเซสชันนี้ · ไม่ส่งคำขออัตโนมัติ · ผลแคช/การคำนวณในเครื่องไม่ใช้โทเคนเพิ่ม"))
            st.caption(t("Test model: ","โมเดลที่ทดสอบ: ")+str(model or "—"))
            if st.button(t("Test GPT connection (small API charge)","ทดสอบ GPT (มีค่า API เล็กน้อย)"),key="_eposteck_api_test",disabled=not bool(key and model)):
                try:
                    with st.spinner(t("Testing GPT…","กำลังทดสอบ GPT…")):response=connection_test(key,model,ledger)
                    status=_value(response,"status")
                    if status=="completed":st.success(t("GPT response received.","ได้รับคำตอบจาก GPT"))
                    else:st.warning(t("API responded; generation did not complete.","API ตอบกลับ แต่การสร้างคำตอบไม่สมบูรณ์"))
                except Exception as exc:
                    st.error(t("Connection test failed: ","ทดสอบไม่สำเร็จ: ")+type(exc).__name__+(f" (HTTP {exc.status_code})" if getattr(exc,"status_code",None) else ""))
            totals,rows,models=ledger.snapshot();a=totals["analysis"];test=totals["connection test"]
            if a["responses"]==0 and a["errors"]==0:st.info(t("No new GPT analysis response this session. Local and saved results may still be available.","ยังไม่มีคำตอบ GPT สำหรับการวิเคราะห์ใหม่ในเซสชันนี้ อาจมีผลคำนวณหรือผลที่บันทึกไว้"))
            elif a["completed"]:st.success(t("GPT analysis confirmed by API response.","ยืนยันการวิเคราะห์ GPT จากคำตอบ API"))
            else:st.warning(t("GPT analysis attempted; no completed response.","มีการเรียก GPT แต่ยังไม่มีคำตอบที่สมบูรณ์"))
            st.metric(t("Completed analysis responses","คำตอบ GPT วิเคราะห์ที่สมบูรณ์"),a["completed"])
            c,d=st.columns(2);c.metric(t("Input tokens","โทเคนเข้า"),f"{a['input']:,}");d.metric(t("Output tokens","โทเคนออก"),f"{a['output']:,}")
            st.caption(t("Analysis tokens (reported): ","โทเคนวิเคราะห์ที่รายงาน: ")+f"{a['input']+a['output']:,}")
            st.caption(t("Connection tests (separate): ","การทดสอบแยก: ")+f"{test['responses']} · {test['input']+test['output']:,} "+t("tokens","โทเคน"))
            if a["errors"] or a["incomplete"] or test["errors"] or test["incomplete"]:
                st.warning(t("Failed or incomplete calls: ","คำขอผิดพลาด/ไม่สมบูรณ์: ")+str(a["errors"]+a["incomplete"]+test["errors"]+test["incomplete"]))
            if a["unknown_usage"] or test["unknown_usage"]:st.caption(t("Some requests have unknown usage; totals may be a lower bound.","บางคำขอไม่ทราบจำนวนโทเคน ยอดรวมอาจต่ำกว่าจริง"))
            if models:st.caption(t("Actual returned model(s): ","โมเดลที่ตอบจริง: ")+", ".join(models))
            if rows:
                st.dataframe(list(reversed(rows[-20:])),hide_index=True)
            st.caption(t("Tokens are API-reported, not an invoice. Check OpenAI Usage for project billing.","จำนวนโทเคนจาก API ไม่ใช่ใบแจ้งหนี้ ตรวจค่าใช้จ่ายโครงการใน OpenAI Usage"))
    with st.sidebar:panel()
    return ledger
