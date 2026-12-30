import io, json, os, datetime
from pathlib import Path
import streamlit as st
import pandas as pd
from docx import Document
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment
from api_usage_monitor import OpenAI
from engine import *
from cloud_store import CloudStore
from e2k_columns import column_conclusion
from pile_ui import render_pile_setup,render_pile_result
from pile_check import pile_conclusion
from supervisor_summary import conclusions
from analysis_runner import DEFAULTS, Run, selected, scan_tasks, evidence_for

st.set_page_config(page_title="Structural Check Supervisor",page_icon="🏗️",layout="wide")
lang=st.sidebar.radio("Language / ภาษา",["Thai","English"],format_func=lambda x:"ไทย" if x=="Thai" else "English")
def t(en,th): return th if lang=="Thai" else en
def secret(key,default=None):
    try: return st.secrets.get(key,default)
    except Exception: return default
st.title("STRUCTURAL CHECK SUPERVISOR™")
st.caption("In cooperation with ALPS CONSULTANTS")
allowed=secret("ALLOWED_EMAILS",[])
if not isinstance(allowed,list) or not allowed:
    st.error(t("Administrator must configure authorized Google emails.","ผู้ดูแลต้องตั้งค่าอีเมล Google ที่ได้รับอนุญาต"));st.stop()
auth=secret("auth",{})
if not all(auth.get(x) for x in ("redirect_uri","cookie_secret","client_id","client_secret","server_metadata_url")):
    st.error(t("Administrator must configure Google sign-in secrets.","ผู้ดูแลต้องตั้งค่า Google sign-in secrets"));st.stop()
if not st.user.is_logged_in:
    st.write(t("Sign in to start your structural drawing review.","เข้าสู่ระบบเพื่อเริ่มตรวจแบบโครงสร้าง"))
    st.markdown("<style>"+Path(__file__).with_name("google_login.css").read_text()+"</style>",unsafe_allow_html=True)
    with st.container(key="google_login"):
        if st.button(t("Sign in with Google","เข้าสู่ระบบด้วย Google"),key="google_sign_in"): st.login()
    st.stop()
email=str(st.user.get("email","")).strip().lower()
if not st.user.get("email_verified",False) or email not in {str(a).strip().lower() for a in allowed}:
    st.error(t("This account is not authorized.","บัญชีนี้ไม่ได้รับอนุญาต"))
    if st.button(t("Sign out","ออกจากระบบ")): st.logout()
    st.stop()
st.sidebar.caption(email)
if st.sidebar.button(t("Sign out","ออกจากระบบ")): st.logout()
model=secret("OPENAI_MODEL","gpt-6.2-sol")
st.sidebar.caption(f"Model: {model}")
from api_usage_monitor import show_monitor
show_monitor(secret("OPENAI_API_KEY"),model,lang=="Thai")
st.info(t("AI-assisted QA only. Findings require an engineer's verification; this is not design approval.","ระบบช่วยตรวจแบบด้วย AI เท่านั้น วิศวกรต้องตรวจสอบผล ไม่ใช่การอนุมัติแบบ"))
def init():
    return {"version":"1.0","project":"","manifest":[],"scans":[],"errors":{},"category_errors":{},"findings":[],"reviewed_categories":[],"answers":{},"ifc_answers":{},"pmm_answers":{},"checklist_findings":[],"analysis_options":dict(DEFAULTS),"language":lang,"owner":email}
if "review" not in st.session_state: st.session_state.review=init()
state=st.session_state.review
state.setdefault("ifc_answers",{})
state.setdefault("pmm_answers",{})
state.setdefault("checklist_findings",[])
state["analysis_options"]={**DEFAULTS,**state.get("analysis_options",{})}
job=st.session_state.get("analysis_job")
busy=bool(job and job.pending())
if state["owner"]!=email:
    st.session_state.clear();st.rerun()
cloud=None
cloud_cfg=secret("cloud",{})
if all(cloud_cfg.get(x) for x in ("bucket","endpoint_url","access_key_id","secret_access_key")):
    try: cloud=CloudStore(cloud_cfg,email)
    except Exception: st.sidebar.error(t("Cloud configuration failed.","การตั้งค่าคลาวด์ไม่สำเร็จ"))
# The public Git repository contains no private checklist; load it only after login.
if not cloud:
    st.error(t("Administrator must configure private cloud storage before use.","ผู้ดูแลต้องตั้งค่าพื้นที่คลาวด์ส่วนตัวก่อนใช้งาน"));st.stop()
rules_ready=False
try:
    private_rules=cloud.get_rules()
    configure_rules(private_rules);rules_ready=True
except cloud.client.exceptions.NoSuchKey:
    st.warning(t("Private checklist unavailable. PDF extraction, IFC and Excel checks remain available; the administrator must initialize the checklist for AI rule review.","ยังไม่มีรายการตรวจสอบส่วนตัว สามารถอ่าน PDF ตรวจ IFC และ Excel ได้ ผู้ดูแลต้องเตรียมรายการสำหรับ AI"))
except Exception:
    st.warning(t("Cannot read private checklist. AI rule review is unavailable; numerical screening remains available.","ไม่สามารถอ่านรายการตรวจสอบส่วนตัว ยังตรวจค่าตัวเลขได้ แต่ตรวจด้วยกฎ AI ไม่ได้"))
st.sidebar.caption(f"Rules v1.0 ({len(RULES)})" if rules_ready else t("Checklist unavailable","รายการตรวจสอบไม่พร้อม"))
try:
    guidance,_=cloud.get_guidance()
except Exception:
    guidance=[]
    st.sidebar.warning(t("Saved engineering guidance could not be loaded.","ไม่สามารถอ่านคำแนะนำวิศวกรที่บันทึกไว้"))
def persist():
    if cloud and state.get("cloud_id"):
        try:
            saved=cloud.save(state);state.update(saved);st.session_state.pop("cloud_save_error",None)
        except Exception:
            st.session_state["cloud_save_error"]=True
if "cloud_save_error" in st.session_state:
    st.sidebar.error(t("Cloud save failed or changed in another browser. Reopen the saved project to resolve before continuing.","บันทึกคลาวด์ไม่สำเร็จหรือมีการแก้ไขจากเบราว์เซอร์อื่น โปรดเปิดโครงการที่บันทึกไว้อีกครั้ง"))
if state.get("cloud_id") and cloud:
    st.sidebar.caption(t("Cloud project · autosave","โครงการบนคลาวด์ · บันทึกอัตโนมัติ"))
    if st.sidebar.button(t("Retry cloud save","ลองบันทึกคลาวด์อีกครั้ง")):
        persist();st.rerun()


st.markdown("""<style>
[data-testid="stTabs"] [role="tablist"] {gap:8px;padding:6px 2px;flex-wrap:nowrap;}
[data-testid="stTabs"] [role="tab"] {border:1px solid rgba(128,128,128,.35);border-radius:10px;padding:10px 13px;min-height:44px;white-space:nowrap;}
[data-testid="stTabs"] [role="tab"][aria-selected="true"] {background:#16477c;color:white;border-color:#16477c;}
[data-testid="stTabs"] [data-baseweb="tab-highlight"] {display:none;}
</style>""",unsafe_allow_html=True)
tabs=st.tabs([t("🏗️ Structural","🏗️ โครงสร้าง"),t("📐 Architecture","📐 สถาปัตย์"),t("💬 Questions","💬 คำถาม"),t("📋 Report","📋 รายงาน")])
files=[]
def show_column_geometry(r, key):
    g=r.get("column_geometry")
    st.write(column_conclusion(g,lang))
    if not g:return
    st.caption(t("Joint L/(0.3b) = conservative geometric slenderness index; estimated clear L/(0.3b) uses the stated face assumptions. Neither is effective slenderness kLu/r or proof of capacity. b = least section dimension.", "L/(0.3b) จากความยาวระหว่างจุดต่อเป็นดัชนีความชะลูดเบื้องต้น; ช่วงโล่งมาจากสมมติฐานผิวรองรับ ไม่ใช่ kLu/r หรือผลกำลังรับน้ำหนัก; b คือมิติหน้าตัดน้อยที่สุด"))
    records=g["rows"]
    cols=["member","storey","lower_storey","section","B_m","D_m","joint_length_m","estimated_clear_height_m","joint_ratio","estimated_clear_ratio","screen","clear_basis","support_status"]
    headers=dict(zip(cols,[t("Column","เสา"),t("Upper storey","ชั้นบน"),t("Lower storey","ชั้นล่าง"),t("Section","หน้าตัด"),"B (m)","D (m)",t("Joint L (m)","ช่วงจุดต่อ (ม.)"),t("Est. clear L (m)","ช่วงโล่งประมาณ (ม.)"),"Joint L/(0.3b)","Est. clear L/(0.3b)",t("Screen","ผลคัดกรอง"),t("Clear-height basis","ที่มาช่วงโล่ง"),t("Connectivity note","หมายเหตุการเชื่อมต่อ")]))
    display_labels={"above_34":t("Review >34","ทบทวน >34"),"review_32_34":t("Review 32–34","ทบทวน 32–34"),"at_or_below_32":t("≤32","≤32"),"unknown":t("Unknown","ไม่ทราบ"),"foundation_candidate":t("Possible foundation/pile","อาจเป็นฐานราก/เสาเข็ม")}
    def table(rows):
        if rows:
            df=pd.DataFrame(rows).reindex(columns=cols);df["screen"]=df["screen"].map(display_labels)
            st.dataframe(df.rename(columns=headers),hide_index=True,width="stretch")
    b=[x for x in records if x["screen"]!="foundation_candidate"]
    c1,c2,c3=st.columns(3)
    c1.metric(t("Heights found","เสาที่อ่านความสูงได้"),f"{sum(x['joint_height_m'] is not None for x in b)}/{len(b)}")
    c2.metric(t("Joint index >34","ดัชนีช่วงจุดต่อ >34"),sum(x["screen"]=="above_34" for x in b))
    c3.metric(t("Clear estimate >34","ดัชนีช่วงโล่ง >34"),sum(x.get("estimated_clear_ratio") is not None and x["estimated_clear_ratio"]>34 for x in b))
    flags=[x for x in b if x["screen"]!="at_or_below_32"]
    if flags:
        compact=["member","storey","section","joint_length_m","estimated_clear_height_m","joint_ratio","estimated_clear_ratio"]
        st.dataframe(pd.DataFrame(flags).reindex(columns=compact).rename(columns=headers),hide_index=True,width="stretch")

    with st.expander(t("All column candidates and story levels","เสาทั้งหมดและระดับชั้น")):
        table([x for x in records if x["screen"]!="foundation_candidate"])
        st.dataframe(pd.DataFrame(g["stories"]),hide_index=True)
    if any(x["screen"]=="foundation_candidate" for x in records):
        with st.expander(t("Possible foundation/pile members — confirm classification","ชิ้นส่วนที่อาจเป็นเสาเข็ม/ฐานราก — ยืนยันประเภท")):
            table([x for x in records if x["screen"]=="foundation_candidate"])
with tabs[0]:
    st.subheader(t("Project files","ไฟล์โครงการ"))
    if cloud:
        st.subheader(t("My saved projects","โครงการที่บันทึกไว้"))
        if st.button(t("Refresh saved projects","รีเฟรชโครงการ")) or "cloud_projects" not in st.session_state:
            try: st.session_state.cloud_projects=cloud.list()
            except Exception: st.warning(t("Cannot list cloud projects. Check storage configuration.","ไม่สามารถแสดงโครงการคลาวด์ได้ กรุณาตรวจการตั้งค่า"))
        projects=st.session_state.get("cloud_projects",[])
        if projects:
            chosen=st.selectbox(t("Select project","เลือกโครงการ"),[d["id"] for d in projects],format_func=lambda pid:next(f'{d["project"]} · {d["scanned"]}/{d["pages"]} items · {d["updated"][:10]}' for d in projects if d["id"]==pid))
            if st.button(t("Open saved project","เปิดโครงการ"),disabled=busy):
                try:
                    v,b=cloud.open(chosen);st.session_state.review=v;st.session_state.pop("analysis_job",None);st.session_state.cloud_files=b;st.session_state.active_files=b;st.session_state.upload_generation=st.session_state.get("upload_generation",0)+1;st.session_state.project_name=v["project"];st.session_state.pop("cloud_save_error",None);st.rerun()
                except Exception: st.error(t("Cannot open this project.","ไม่สามารถเปิดโครงการนี้ได้"))
    project=st.text_input(t("Project name","ชื่อโครงการ"),value=state["project"],key="project_name",disabled=busy)
    if state["project"]!=project:
        state["project"]=project
        persist()
    generation=st.session_state.get("upload_generation",0)
    uploads=st.file_uploader(t("Upload project files","อัปโหลดไฟล์โครงการ"),type=["pdf","ifc","xlsx","xls","e2k"],accept_multiple_files=True,key=f"unified_upload_{generation}",disabled=busy)
    st.caption(t("Select PDFs, IFC, ETABS E2K and Excel together. Include ETABS reaction tables for pile checks; the app recognizes pile sheets automatically.","เลือก PDF, IFC, E2K และ Excel พร้อมกัน เพิ่มตารางแรงปฏิกิริยา ETABS เพื่อให้ระบบตรวจเสาเข็มอัตโนมัติ"))
    uploaded_files=[]
    for i,f in enumerate(uploads):
        data=f.getvalue()
        role="Structural"
        if Path(f.name).suffix.lower()==".pdf":
            role=st.selectbox(f.name,["Structural","Architectural","Supporting"],format_func=lambda x:{"Structural":t("Structural drawing","แบบโครงสร้าง"),"Architectural":t("Architectural drawing","แบบสถาปัตยกรรม"),"Supporting":t("Supporting document","เอกสารประกอบ")}[x],key=f"pdf_role_{generation}_{i}_{fingerprint(data)[:16]}")
        excel_role="PMM"
        if Path(f.name).suffix.lower() in {".xlsx",".xls"}:
            from checklist_check import inspect_checklist
            cache=st.session_state.setdefault("checklist_detection",{})
            h=fingerprint(data)
            if h not in cache:
                try:cache[h]=bool(inspect_checklist(data,f.name))
                except Exception:cache[h]=False
            has_checklist=cache[h]
            if has_checklist:
                excel_role=st.selectbox(f.name,["Checklist","PMM + checklist","PMM"],format_func=lambda x:{"Checklist":t("Checklist reference only","รายการตรวจสอบอ้างอิงเท่านั้น"),"PMM + checklist":t("Project PMM and checklist","PMM โครงการและรายการตรวจสอบ"),"PMM":t("Project PMM only","PMM โครงการเท่านั้น")}[x],key=f"excel_role_{generation}_{i}_{fingerprint(data)[:16]}",disabled=busy)
        uploaded_files.append((f.name,upload_type(f.name,role,excel_role),data))
    queued_manifest=[]
    if uploaded_files:
        try:
            queued_manifest=manifest(uploaded_files)
            st.dataframe(pd.DataFrame(queued_manifest)[["name","type","pages"]],hide_index=True,width="stretch")
        except Exception:
            st.error(t("A selected file is invalid or unreadable. Please remove or replace it.","ไฟล์ที่เลือกอ่านไม่ได้ กรุณาลบหรือเปลี่ยนไฟล์"))
    files=st.session_state.get("active_files") or st.session_state.get("cloud_files",[])
    try:active_manifest=manifest(files)
    except Exception:active_manifest=[]
    active_match=bool(active_manifest) and active_manifest==state["manifest"]
    if st.button(t("Start new review with selected files","เริ่มตรวจไฟล์ที่เลือก"),type="primary",disabled=busy or not queued_manifest or not any(d["type"]!="Architectural" for d in queued_manifest)):
        st.session_state.review=init()
        st.session_state.pop("analysis_job",None)
        st.session_state.review.update(project=project,manifest=queued_manifest)
        st.session_state.review["analysis_options"]["architecture"]=any(d["type"]=="Architectural" for d in queued_manifest)
        st.session_state.active_files=uploaded_files
        st.session_state.upload_generation=generation+1
        st.session_state.pop("cloud_files",None)
        st.session_state.pop("cloud_save_error",None)
        st.rerun()
    if not busy and active_match and queued_manifest and all(d["type"]=="Architectural" for d in queued_manifest):
        if st.button(t("Add to current project as architectural PDFs","เพิ่มเป็นแบบสถาปัตยกรรมในโครงการปัจจุบัน")):
            try:
                existing={d["sha256"] for d in state["manifest"] if d["type"]=="Architectural"}
                additions=[]
                for f in uploaded_files:
                    h=fingerprint(f[2])
                    if h not in existing:additions.append(f);existing.add(h)
                if additions:
                    full=files+additions
                    combined=manifest(full)
                    if state.get("cloud_id"):
                        saved=cloud.append_architecture(state,files,additions);state.update(saved);st.session_state.cloud_files=full
                    else:
                        state["manifest"]=combined;invalidate_review(state,True)
                    st.session_state.active_files=full
                    state["analysis_options"]["architecture"]=True
                    persist()
                st.session_state.upload_generation=generation+1
                st.rerun()
            except Exception:st.error(t("Could not add architectural files. Check PDFs or reopen the project.","เพิ่มแบบสถาปัตยกรรมไม่ได้ กรุณาตรวจไฟล์หรือเปิดโครงการใหม่"))
    if uploaded_files and queued_manifest and all(d["type"]=="Architectural" for d in queued_manifest) and not active_match:
        st.info(t("Select structural files as well, or open an existing project to add these architectural PDFs.","เลือกไฟล์โครงสร้างด้วย หรือเปิดโครงการเดิมเพื่อเพิ่มแบบสถาปัตยกรรม"))
    if active_match:
        st.caption(t("Current project files","ไฟล์โครงการปัจจุบัน"))
        st.dataframe(pd.DataFrame(active_manifest)[["id","name","type","pages"]],hide_index=True,width="stretch")
    if uploaded_files and active_match:
        st.info(t("Selected files are not applied yet. Start a new review, add architectural PDFs, or clear the selection to continue the current review.","ไฟล์ที่เลือกยังไม่ถูกนำเข้า เริ่มตรวจใหม่ เพิ่มแบบสถาปัตยกรรม หรือล้างการเลือกเพื่อตรวจโครงการเดิมต่อ"))
    matching=active_match and not uploaded_files
    if cloud and matching and not state.get("cloud_id"):
        st.caption(t("Saving sends the current documents and review to your organization's private cloud bucket. Only your authorized Google account can reopen the project in the app.","การบันทึกจะส่งไฟล์และผลตรวจไปยังพื้นที่คลาวด์ส่วนตัวขององค์กร บัญชี Google ของคุณเท่านั้นที่เปิดโครงการผ่านแอปได้"))
        if st.button(t("Save project to cloud","บันทึกโครงการบนคลาวด์"),disabled=busy):
            try:
                saved=cloud.create(state,files);state.update(saved);st.session_state.cloud_files=files;st.session_state.pop("cloud_projects",None);st.rerun()
            except Exception: st.error(t("Cloud save failed. Check bucket credentials or storage capacity.","บันทึกคลาวด์ไม่สำเร็จ ตรวจสิทธิ์หรือพื้นที่จัดเก็บ"))

with tabs[0]:
    st.subheader(t("Analysis","วิเคราะห์"))
    key=secret("OPENAI_API_KEY")
    # Options are frozen during a run; automatically suggest only supplied inputs.
    available={
        "pdf":any(is_pdf(d) and d["type"]!="Architectural" for d in state["manifest"]),
        "ifc":any(is_ifc(d) for d in state["manifest"]),
        "pmm":any(is_excel(d) and d["type"]!="Checklist" for d in state["manifest"]),
        "e2k":any(is_e2k(d) for d in state["manifest"]),
        "pile":any(is_excel(d) or is_e2k(d) for d in state["manifest"]),
        "architecture":any(is_pdf(d) and d["type"]=="Architectural" for d in state["manifest"]),
        "checklist":any(d["type"] in {"Checklist","PMM + checklist"} for d in state["manifest"]),
        "ai":rules_ready,
    }
    labels={"pdf":t("Structural PDFs","แบบโครงสร้าง PDF"),"ifc":t("IFC column height / supports","IFC ความสูงเสา / จุดรองรับ"),"pmm":t("Column PMM utilization","PMM เสา"),"e2k":t("ETABS model: column height, loads, supports, materials","ETABS: ความสูงเสา น้ำหนัก จุดรองรับ วัสดุ"),"pile":t("Pile service capacity (reaction Excel + E2K)","กำลังรับน้ำหนักเสาเข็ม (Excel แรงปฏิกิริยา + E2K)"),"architecture":t("Architectural agreement","สอดคล้องสถาปัตย์"),"checklist":t("Compare uploaded design checklist","เทียบรายการตรวจสอบที่อัปโหลด"),"ai":t("AI engineering review","AI ตรวจแบบวิศวกรรม")}
    options={}
    with st.sidebar.expander(t("⚙️ Analysis options","⚙️ ตัวเลือกการวิเคราะห์"),expanded=True):
        for k in DEFAULTS:
            options[k]=st.checkbox(labels[k],value=bool(state["analysis_options"].get(k,DEFAULTS[k]) and available[k]),disabled=busy or not available[k],key=f"opt_{st.session_state.get('upload_generation',0)}_{k}") and available[k]
    # The running configuration, not a changed checkbox, defines the displayed report.
    current_options=state["analysis_options"]
    job=st.session_state.get("analysis_job")
    enabled_docs=[d for d in state["manifest"] if selected(d,options)]
    requires_api=any(is_pdf(d) for d in enabled_docs) or options["ai"] or options["checklist"] or options["architecture"]
    if requires_api and not key:st.warning(t("AI key not configured. Uncheck AI, PDFs, architecture and checklist comparison to run local IFC/PMM/E2K checks.","ยังไม่มี API key ปิด AI, PDF, สถาปัตย์ และเทียบรายการตรวจเพื่อใช้ IFC/PMM/E2K"))
    if options["architecture"] and not any(is_pdf(d) and d["type"]=="Structural" for d in enabled_docs):st.warning(t("Architecture requires structural PDFs.","ต้องมีแบบโครงสร้าง PDF"))
    if st.button(t("▶ Analyze selected files","▶ วิเคราะห์ไฟล์ที่เลือก"),type="primary",disabled=busy or not matching or not enabled_docs or (requires_api and not key)):
        previous=state["analysis_options"]
        pending=scan_tasks(state,options)
        pending_docs=[state["manifest"][i] for _,i,_ in pending]
        core_changed=any(previous.get(k)!=options[k] for k in ("pdf","ifc","pmm","e2k","pile","ai"))
        if core_changed or any(d["type"] not in {"Architectural","Checklist"} for d in pending_docs):
            invalidate_review(state,structural_only=True);state["checklist_findings"]=[]
        if previous.get("architecture")!=options["architecture"] or any(is_pdf(d) and d["type"] in {"Structural","Architectural"} for d in pending_docs):
            invalidate_review(state,architecture_only=True)
        if previous.get("checklist")!=options["checklist"] or any(d["type"] in {"Checklist","PMM + checklist"} for d in pending_docs):
            state["checklist_findings"]=[]
        state["analysis_options"]=dict(options)
        state["analysis_status"]="running"
        st.session_state.analysis_job=Run(state,options,files,model,key,RULES if rules_ready else [],guidance)
        persist();st.rerun()
    @st.fragment(run_every=1.0 if busy else None)
    def analysis_controls():
        j=st.session_state.get("analysis_job")
        if not j:return
        statuses={"running":t("Running","กำลังวิเคราะห์"),"paused":t("Suspended","ระงับชั่วคราว"),"cancelled":t("Cancelled","ยกเลิก"),"finished":t("Finished","เสร็จสิ้น"),"finished_with_errors":t("Finished with incomplete items","เสร็จแต่มีรายการไม่ครบ")}
        st.progress(min(1,j.completed/max(1,j.total)),text=f"{statuses[j.status]} · {j.completed}/{j.total} · {j.label(state)}")
        ca,cb,cc=st.columns(3)
        if ca.button(t("⏸ Suspend","⏸ ระงับ"),disabled=j.status!="running"):j.pause();state["analysis_status"]="paused";persist()
        if cb.button(t("▶ Resume","▶ ทำต่อ"),disabled=j.status!="paused"):j.resume();state["analysis_status"]="running";persist()
        if cc.button(t("■ Cancel","■ ยกเลิก"),disabled=j.status not in {"running","paused"}):j.cancel();state["analysis_status"]="cancelled";persist()
        st.caption(t("Suspend finishes the current task; cancel stops subsequent tasks and ignores unfinished results. An in-flight API call may still incur cost. Completed items are retained.","ระงับหลังจบงานปัจจุบัน ยกเลิกจะไม่เริ่มงานถัดไปและไม่รวมผลที่ยังไม่เสร็จ การเรียก API ที่กำลังทำงานอาจมีค่าใช้จ่าย เก็บงานที่เสร็จแล้ว"))
        before=j.status
        if j.advance(state):
            state["analysis_status"]=j.status;persist()
            if j.status in {"finished","finished_with_errors"}:st.rerun()
        if j.status=="cancelled" and j.future is None and busy:st.rerun()
    analysis_controls()
    if not job and state.get("analysis_status") in {"running","paused","cancelled"}:st.caption(t("Previous run interrupted; analyze again to resume from saved results.","งานก่อนหน้าหยุดชะงัก กดวิเคราะห์เพื่อทำต่อจากผลที่บันทึก"))
    visible_docs=[d for d in state["manifest"] if selected(d,current_options)]
    visible_ids=doc_ids(visible_docs)
    # Snapshot for display and export; disabled checks do not contribute evidence or findings.
    display_state={**state,"scans":[s for s in state["scans"] if s["page_id"] in visible_ids]}
    total=len(visible_ids);scanned=len(display_state["scans"])
    if state["errors"]:
        st.warning(t("Unprocessed items: ","รายการที่ยังไม่สำเร็จ: ")+", ".join(p for p in state["errors"] if p in visible_ids))
    if state["category_errors"]:st.warning(t("Incomplete AI checks: ","การตรวจ AI ไม่ครบ: ")+", ".join(state["category_errors"]))
    st.caption(t("Selected evidence processed: ","ประมวลผลหลักฐานที่เลือก: ")+f"{scanned}/{total}")
    pile_report,pile_source=None,None
    if current_options.get("pile") and state["manifest"]:
        pile_report,pile_source=render_pile_setup(state,display_state,lang,busy,persist,generation)

    if current_options.get("pmm"):
        pr=pmm_rows(display_state,True)
        high=[r for r in pr if r["ratio"] is not None and r["ratio"]>0.7 and r["screen"]!="unknown"]
        unknown=[r for r in pr if r["screen"]=="unknown" or r["design_message"]]
        if pr:
            st.subheader(t("PMM exceeding 0.70","PMM เกิน 0.70"))
            st.caption(t("Only governing ratios above target. Pass records your acceptance of the item for review, not structural approval; ratios above 1.00 remain flagged.","แสดงค่าเกินเป้าหมายเท่านั้น การผ่านคือการยอมรับผลตรวจ ไม่ใช่อนุมัติแบบ ค่าเกิน 1.00 ยังคงถูกแจ้งเตือน"))
            if high:
                records=[]
                for r in high:
                    rid=pmm_key(r["Document"],r);a=state["pmm_answers"].get(rid,{})
                    records.append({"ID":rid,"Storey":r["storey"],"Column":r["member"],"PMM":r["ratio"],"Combination":r["combo"],"Source":r["sheet"]+" "+r["cell"],"Pass":a.get("decision")=="confirmed","Question":a.get("decision")=="issue","Note":a.get("note","")})
                df=pd.DataFrame(records).set_index("ID")
                with st.form("pmm_review_grid"):
                    edited=st.data_editor(df,hide_index=True,width="stretch",disabled=["Storey","Column","PMM","Combination","Source"] if not busy else True,column_config={"Pass":st.column_config.CheckboxColumn(t("Pass","ผ่าน")),"Question":st.column_config.CheckboxColumn(t("Question","สงสัย")),"Note":st.column_config.TextColumn(t("Note","หมายเหตุ"))})
                    if st.form_submit_button(t("Save PMM decisions","บันทึกผล PMM"),disabled=busy):
                        if (edited["Pass"] & edited["Question"]).any():st.error(t("Select either Pass or Question, not both.","เลือกผ่านหรือสงสัยอย่างใดอย่างหนึ่ง"))
                        else:
                            for rid,r in edited.iterrows():
                                state["pmm_answers"][rid]={"decision":"confirmed" if r["Pass"] else "issue" if r["Question"] else "pending","note":str(r["Note"] or ""), "reviewer":email,"at":datetime.datetime.now(datetime.timezone.utc).isoformat()}
                            persist();st.rerun()
            else:st.success(t("No reported governing ratios above 0.70.","ไม่พบค่า PMM สูงกว่า 0.70"))
            if unknown:
                with st.expander(t("Missing ratios / design messages","ค่าไม่ครบ / ข้อความเตือน")):
                    st.dataframe(pd.DataFrame(unknown).reindex(columns=["storey","member","ratio","sheet","cell","design_message","screen"]),hide_index=True)
        for s in display_state["scans"]:
            if "pmm_rows" in s["scan"] and s["scan"].get("unreadable"):st.warning("; ".join(s["scan"]["unreadable"]))
    if current_options.get("e2k"):
        for s in display_state["scans"]:
            if "e2k" in s["scan"]:
                st.subheader(t("Column height & slenderness — ETABS primary","ความสูงและความชะลูดเสา — ใช้ ETABS เป็นหลัก"))
                st.caption(s["scan"]["title"])
                show_column_geometry(s["scan"]["e2k"],s["page_id"])
    if current_options.get("ifc"):
        ir=ifc_rows(display_state)
        if ir:
            with st.expander(t("IFC geometric cross-check (secondary when ETABS available)","ตรวจสอบเรขาคณิต IFC (รองเมื่อมี ETABS)"),expanded=not any("e2k" in s["scan"] for s in display_state["scans"])):
                q=[r for r in ir if r["screen"]!="within_lower_limit"]
                st.caption(f"{len(ir)} "+t("columns; flagged or unconfirmed: ","เสา; ต้องทบทวน: ")+str(len(q)))
                st.caption(t("Gross IFC ratio = body height/(0.3b); candidate clear ratio = estimated clear height/(0.3b). These are geometric indices; do not add IFC and ETABS counts.", "อัตราส่วน IFC ตัวเสา = ความสูงตัวเสา/(0.3b); อัตราส่วนช่วงโล่ง = ช่วงโล่งประมาณ/(0.3b) ไม่รวมจำนวนซ้ำกับ ETABS"))
                if q:st.dataframe(pd.DataFrame(q).reindex(columns=["member","storey","B_m","D_m","clear_height_m","body_ratio","ratio","screen","support_screen","note"]).rename(columns={"body_ratio":"Gross IFC L/(0.3b) (provisional)","ratio":"Candidate clear L/(0.3b)"}),hide_index=True)
                if q:
                    choices={r["Document"]+"|"+r["guid"]:r for r in q}
                    rid=st.selectbox(t("Review IFC item","ทบทวนรายการ IFC"),list(choices),format_func=lambda k:choices[k]["member"]+" · "+choices[k]["storey"]+" · "+choices[k]["screen"])
                    old=state["ifc_answers"].get(rid,{})
                    with st.form("ifc_response"):
                        decision=st.radio(t("Decision","ผล"),["pending","confirmed","issue","skipped"],index=["pending","confirmed","issue","skipped"].index(old.get("decision","pending")))
                        note=st.text_area(t("Engineer note","หมายเหตุวิศวกร"),old.get("note",""))
                        if st.form_submit_button(t("Save IFC decision","บันทึกผล IFC"),disabled=busy):
                            state["ifc_answers"][rid]={"decision":decision,"note":note,"reviewer":email,"at":datetime.datetime.now(datetime.timezone.utc).isoformat()};persist();st.rerun()

        for s in display_state["scans"]:
            if "ifc_columns" in s["scan"] and s["scan"].get("unreadable"):st.warning("; ".join(s["scan"]["unreadable"]))
    if current_options.get("e2k"):
        for s in display_state["scans"]:
            if "e2k" in s["scan"]:
                r=s["scan"]["e2k"]
                with st.expander("ETABS · "+s["scan"]["title"],expanded=False):
                    st.caption(s["scan"]["summary"])
                    for label,records in [(t("Materials (MPa where units known)","วัสดุ (MPa เมื่อทราบหน่วย)"),r["materials"]),(t("Assigned materials","วัสดุที่กำหนดให้ชิ้นส่วน"),r["assigned_materials"]),(t("Load patterns","กรณีน้ำหนัก"),r["load_patterns"]),(t("Assigned loads (native units)","น้ำหนักที่กำหนด (หน่วยเดิม)"),r["load_groups"]),(t("Support assignments","จุดรองรับ"),r["support_groups"])]:
                        st.write(label)
                        if records:st.dataframe(pd.DataFrame(records),hide_index=True)
                        else:st.caption(t("No recognized records","ไม่พบข้อมูลที่อ่านได้"))
                    for w in r["warnings"]:st.warning(w)
    if current_options.get("checklist"):
        compared=state.get("checklist_findings",[])
        refs=checklist_rows(display_state)
        if refs:
            with st.expander(t("Uploaded checklist comparison","เทียบรายการตรวจสอบที่อัปโหลด"),expanded=True):
                st.caption(f"{len(compared)}/{len(refs)} "+t("items compared; historical marks are not evidence of current compliance.","รายการที่เทียบแล้ว ผลเดิมไม่ใช่หลักฐานของโครงการปัจจุบัน"))
                if compared:st.dataframe(pd.DataFrame(compared).reindex(columns=["section","rule","reference_passed","reference_nc","status","observation","sheet","row"]),hide_index=True)
    if display_state["scans"]:
        with st.expander(t("Evidence inventory","รายการหลักฐาน")):
            for s in display_state["scans"]:st.write(s["page_id"],s["scan"].get("title",""),s["scan"].get("summary",""))
with tabs[1]:
    st.subheader(t("Architectural agreement (optional)","ตรวจความสอดคล้องสถาปัตย์ (ไม่บังคับ)"))
    st.caption(t("Upload architectural PDFs in the first tab and enable Architectural agreement in Analysis options. The same Analyze button performs all selected checks.","อัปโหลดแบบสถาปัตย์ในแท็บแรก เปิดตัวเลือกความสอดคล้องสถาปัตย์ แล้วใช้ปุ่มวิเคราะห์เดียวกัน"))
    arch_status=architecture_status(state) if current_options.get("architecture") else "not_requested"
    st.info({"not_requested":t("Not requested","ไม่ได้ร้องขอ"),"missing_structural_pdf":t("Missing structural PDF","ไม่มี PDF โครงสร้าง"),"pending":t("Pending / incomplete","รอตรวจ / ไม่ครบ"),"reviewed":t("Reviewed — see Questions and Report","ตรวจแล้ว ดูคำถามและรายงาน")}[arch_status])
    arch_findings=[r for r in report_rows(state) if r["Category"]==ARCH_CATEGORY] if rules_ready and current_options.get("architecture") else []
    if arch_findings:st.dataframe(pd.DataFrame(arch_findings),hide_index=True)
with tabs[2]:
    st.subheader(t("Engineer questions","คำถามสำหรับวิศวกร"))
    with st.expander(t("Saved engineering guidance for future projects","แนวทางวิศวกรสำหรับโครงการในอนาคต")):
        st.caption(t("Private to your Google account. GPT can consider these general rationales when reviewing the same rules in future projects. They do not override rules or prove compliance.","เป็นข้อมูลส่วนตัวของบัญชี Google ของคุณ GPT ใช้ประกอบการพิจารณากฎเดิมในโครงการถัดไป ไม่ใช้แทนกฎหรือหลักฐานการออกแบบ"))
        if guidance:
            for entry in guidance:
                st.write(entry["rule_id"]+" · "+entry["text"])
                if st.button(t("Remove guidance","ลบแนวทาง"),key="remove_guidance_"+entry["id"]):
                    try:cloud.remove_guidance(entry["id"]);st.rerun()
                    except Exception:st.error(t("Cannot remove guidance; retry.","ลบแนวทางไม่ได้ กรุณาลองใหม่"))
        else:st.caption(t("No saved guidance yet.","ยังไม่มีแนวทางที่บันทึกไว้"))

    if not state["findings"]: st.info(t("Run AI inspection first.","กรุณาตรวจด้วย AI ก่อน"))
    labels={"supported":t("Preliminary support","มีหลักฐานเบื้องต้น"),"concern":t("Potential issue","ข้อสังเกตความเสี่ยง"),"needs_confirmation":t("Needs confirmation","ต้องยืนยัน"),"not_applicable":t("Potentially N/A","อาจไม่เกี่ยวข้อง")}
    decisions={"pending":t("Pending","รอดำเนินการ"),"confirmed":t("Confirmed by engineer","วิศวกรยืนยัน"),"issue":t("Issue / action required","พบปัญหา / ต้องแก้ไข"),"skipped":t("Skipped","ข้าม"),"not_applicable":t("Not applicable","ไม่เกี่ยวข้อง")}
    answer_count=sum(a.get("decision")!="pending" for a in state["answers"].values())
    st.caption(f'{answer_count}/{len(state["findings"])} '+t("engineer responses","คำตอบวิศวกร"))
    pending_only=st.checkbox(t("Show unanswered only","แสดงเฉพาะที่ยังไม่ตอบ"),True)
    category_filter=st.selectbox(t("Category","หมวด"),["All"]+CATEGORIES)
    ordered=sorted([f for f in state["findings"] if rules_ready and f["rule_id"] in RULE_MAP and (architecture_status(state)!="not_requested" or RULE_MAP[f["rule_id"]]["category"]!=ARCH_CATEGORY)],key=lambda f:({"critical":0,"major":1,"minor":2,"info":3}[f["severity"]],f["status"]!="concern",f["rule_id"]))
    filtered=[f for f in ordered if (category_filter=="All" or RULE_MAP[f["rule_id"]]["category"]==category_filter) and (not pending_only or state["answers"].get(f["rule_id"],{}).get("decision","pending")=="pending")]
    if filtered:
        choice=st.selectbox(t("Question","คำถาม"),[f["rule_id"] for f in filtered],format_func=lambda rid:f'{rid} · {RULE_MAP[rid]["category"]} · {next(f["question"] for f in filtered if f["rule_id"]==rid)[:110]}')
        f=next(f for f in filtered if f["rule_id"]==choice);r=RULE_MAP[choice]
        st.markdown(f'### {f["question"]}')
        st.caption(f'{labels[f["status"]]} · {f["severity"]} · {r["category"]}')
        st.write(f["observation"])
        with st.expander(t("Original rule and supporting evidence","กฎเดิมและหลักฐาน"),expanded=True):
            st.write(r["rule"]);st.caption("; ".join(r["sources"]))
            for e in f["evidence"]:
                st.write(f'{e["page_id"]} — {e["location"]}: {e["quote"]}')
                if matching and not any(not is_pdf(d) and e["page_id"].startswith(d["id"]+":") for d in active_manifest) and st.button(t("View page","ดูหน้า")+f' {e["page_id"]}',key=f'view_{choice}_{e["page_id"]}_{f["evidence"].index(e)}'):
                    docid,pid=e["page_id"].split(":P")
                    i=next(i for i,d in enumerate(active_manifest) if d["id"]==docid)
                    _,imgs=page_images(files[i][2],int(pid)-1,False);st.image(imgs[0][1])
        old=state["answers"].get(choice,{})
        with st.form("answer_"+choice):
            decision=st.radio(t("Your decision","ผลการพิจารณา"),list(decisions),format_func=decisions.get,index=list(decisions).index(old.get("decision","pending")))
            note=st.text_area(t("Your response / disagreement / supporting calculation","คำตอบ / ข้อโต้แย้ง / หลักฐานคำนวณ"),old.get("note",""))
            reuse=st.checkbox(t("Save a generalized rationale as guidance for future projects","บันทึกเหตุผลทั่วไปเป็นแนวทางสำหรับโครงการถัดไป"))
            future=st.text_area(t("Reusable rationale (omit project-specific or confidential details)","เหตุผลทั่วไป (ไม่ระบุข้อมูลเฉพาะหรือข้อมูลลับของโครงการ)"),max_chars=1600)
            if st.form_submit_button(t("Save and continue","บันทึกและดำเนินการต่อ"),type="primary",disabled=busy):
                if decision in {"confirmed","issue","not_applicable"} and not note.strip(): st.error(t("Add a supporting explanation.","กรุณาระบุคำอธิบายประกอบ"))
                elif reuse and not future.strip():st.error(t("Enter the generalized rationale to reuse.","กรุณาระบุเหตุผลทั่วไป"))
                else:
                    if reuse:
                        try:cloud.add_guidance(choice,future)
                        except Exception:
                            st.error(t("Could not save reusable guidance. Your response has not been submitted; retry or uncheck reuse.","บันทึกแนวทางไม่สำเร็จ ยังไม่ได้ส่งคำตอบ กรุณาลองใหม่หรือยกเลิกการนำกลับใช้"));st.stop()
                    state["answers"][choice]={"decision":decision,"note":note.strip(),"reviewer":email,"at":datetime.datetime.now(datetime.timezone.utc).isoformat()};persist();st.rerun()
    elif state["findings"]: st.success(t("No questions match this filter.","ไม่มีคำถามตามตัวกรองนี้"))
with tabs[3]:
    st.subheader(t("Inspection report","รายงานผลตรวจ"))
    rows=report_rows(state) if rules_ready else []
    rows=[r for r in rows if (r["Category"]==ARCH_CATEGORY and current_options.get("architecture")) or (r["Category"]!=ARCH_CATEGORY and current_options.get("ai"))]
    ifc_report=ifc_rows(display_state) if current_options.get("ifc") else []
    pmm_report=pmm_rows(display_state) if current_options.get("pmm") else []
    pmm_governing=[r for r in pmm_rows(display_state,True) if r["screen"] in {"above_target","above_1","unknown"} or r["design_message"]] if current_options.get("pmm") else []
    e2k_report=[s["scan"]["e2k"] for s in display_state["scans"] if "e2k" in s["scan"]] if current_options.get("e2k") else []
    checklist_report=state.get("checklist_findings",[]) if current_options.get("checklist") else []
    arch_status=architecture_status(state) if current_options.get("architecture") else "not_requested"
    required_rules=[r for r in RULES if (r["category"]==ARCH_CATEGORY and arch_status!="not_requested") or (r["category"]!=ARCH_CATEGORY and current_options.get("ai"))]
    st.caption(t("Architectural agreement: ","ความสอดคล้องสถาปัตย์: ")+{"not_requested":t("Not requested","ไม่ได้ร้องขอ"),"missing_structural_pdf":t("Missing structural PDF","ไม่มี PDF โครงสร้าง"),"pending":t("Pending","รอตรวจ"),"reviewed":t("Reviewed","ตรวจแล้ว")}[arch_status])
    unresolved=sum(r["Engineer decision"] in {"pending","skipped","issue"} for r in rows)
    cols=st.columns(3);cols[0].metric(t("Scanned pages","สแกนแล้ว"),f"{scanned}/{total}");cols[1].metric(t("Reviewed rules","กฎที่ตรวจ"),f"{len(rows)}/{len(required_rules)}");cols[2].metric(t("Unresolved reviewed rules","กฎที่ยังไม่ปิด"),unresolved)
    st.warning(t("Preliminary QA report only; skipped/pending issues and unreviewed pages/rules remain unresolved. No final release is implied.","รายงานตรวจเบื้องต้นเท่านั้น รายการข้าม/รอยืนยัน และหน้า/กฎที่ยังไม่ตรวจยังคงค้างอยู่ ไม่ใช่การอนุมัติแบบ"))
    pmm_all_governing=pmm_rows(display_state,True) if current_options.get("pmm") else []
    executive=conclusions(scanned,total,rows,e2k_report,pmm_all_governing,pile_report,lang)
    st.subheader(t("Executive conclusion & next actions","สรุปผลและสิ่งที่ต้องดำเนินการ"))
    if not executive:st.info(t("Analyze the selected project files to generate conclusions.","วิเคราะห์ไฟล์โครงการเพื่อสรุปผล"))
    for item in executive:
        with st.container(border=True):
            st.markdown("**"+item["title"]+"**")
            if item["level"]=="warning":st.warning(item["text"])
            else:st.write(item["text"])
    if pile_report:
        with st.expander(t("Pile review by service combination","ตรวจเสาเข็มตามชุดน้ำหนักใช้งาน")):
            st.caption(pile_source)
            render_pile_result(pile_report,lang,detail=False)
            for warning in pile_report["combo_warnings"]:st.warning(warning)
    elif current_options.get("pile") and state["manifest"]:
        st.warning(t("Pile capacity has not been evaluated. Provide solved reaction results and allowable-load evidence.","ยังไม่ได้ตรวจกำลังรับน้ำหนักเสาเข็ม ต้องมีผลแรงปฏิกิริยาและหลักฐานกำลังรับน้ำหนัก"))
    if rows:
        with st.expander(t("Full AI checklist findings","ผลตรวจ AI ทั้งหมด")):
            st.dataframe(pd.DataFrame(rows)[["ID","Category","AI status","Severity","Engineer decision","Observation","Question"]],hide_index=True,width="stretch")
    if e2k_report:
        with st.expander(t("ETABS column results — full table","ผลตรวจเสาจาก ETABS — ตารางเต็ม")):
            for m in e2k_report:
                st.write(column_conclusion(m.get("column_geometry"),lang))
                rr=m.get("column_geometry",{}).get("rows",[])
                if rr:st.dataframe(pd.DataFrame(rr).reindex(columns=["member","storey","section","joint_length_m","estimated_clear_height_m","joint_ratio","estimated_clear_ratio","screen"]),hide_index=True,width="stretch")
    if ifc_report:
        with st.expander(t("IFC column screening results","ผลคัดกรองเสาจาก IFC")):
            st.dataframe(pd.DataFrame(ifc_report).reindex(columns=["member","storey","clear_height_m","B_m","D_m","ratio","screen","bottom_support_found","top_support_found","support_screen","Engineer decision","Engineer note"]),hide_index=True,width="stretch")
    if pmm_report:
        with st.expander(t("Column PMM exceptions","ผล PMM เสาที่ต้องทบทวน")):
            st.dataframe(pd.DataFrame(pmm_governing).reindex(columns=["Document","storey","member","ratio","screen","sheet","cell","combo","design_message","Engineer decision","Engineer note"]),hide_index=True,width="stretch")
    if rows or ifc_report or pmm_report or e2k_report or checklist_report or pile_report:
        wb=Workbook();ws=wb.active;ws.title="Review"
        if rows: ws.append(list(rows[0]))
        else: ws.append(["No AI checklist items reviewed yet"])
        if ifc_report:
            sh=wb.create_sheet("IFC columns")
            keys=list(dict.fromkeys(k for r in ifc_report for k in r))
            sh.append(keys)
            for r in ifc_report:
                vals=[]
                for k in keys:
                    x=r.get(k)
                    if isinstance(x,(list,dict)):x=json.dumps(x,ensure_ascii=False)
                    if isinstance(x,str) and x.startswith(("=","+","-","@")):x="'"+x
                    vals.append(x)
                sh.append(vals)
            sh.freeze_panes="A2";sh.auto_filter.ref=sh.dimensions
            for c in sh[1]:c.font=Font(bold=True)

        for sheet_name,records in [("PMM exceptions",pmm_governing)]:
            if records:
                sh=wb.create_sheet(sheet_name);keys=list(records[0]);sh.append(keys)
                for r in records:
                    sh.append([("'"+v if isinstance(v,str) and v.startswith(("=","+","-","@")) else v) for v in [r.get(k) for k in keys]])
                sh.freeze_panes="A2";sh.auto_filter.ref=sh.dimensions
                for c in sh[1]:c.font=Font(bold=True)
        # Export exact ETABS records and checklist results with provenance.
        def add_records(title,records):
            if not records:return
            sh=wb.create_sheet(title);keys=list(dict.fromkeys(k for r in records for k in r))
            sh.append(keys)
            for r in records:
                vals=[]
                for k in keys:
                    x=r.get(k)
                    if isinstance(x,(list,dict)):x=json.dumps(x,ensure_ascii=False)
                    if isinstance(x,str) and x.startswith(("=","+","-","@")):x="'"+x
                    vals.append(x)
                sh.append(vals)
            sh.freeze_panes="A2";sh.auto_filter.ref=sh.dimensions
            for c in sh[1]:c.font=Font(bold=True)
        for field,title in [("materials","E2K materials"),("assigned_materials","E2K assigned materials"),("load_patterns","E2K patterns"),("loads","E2K loads"),("supports","E2K supports"),("support_groups","E2K support groups")]:
            add_records(title,[{"Model":i+1,**r} for i,m in enumerate(e2k_report) for r in m[field]])
        add_records("E2K columns",[{"Model":i+1,**r} for i,m in enumerate(e2k_report) for r in m.get("column_geometry",{}).get("rows",[])])
        add_records("E2K story levels",[{"Model":i+1,**r} for i,m in enumerate(e2k_report) for r in m.get("column_geometry",{}).get("stories",[])])
        add_records("Column conclusions",[{"Model":i+1,"Conclusion":column_conclusion(m.get("column_geometry"),lang)} for i,m in enumerate(e2k_report)])
        add_records("Executive conclusions",executive)
        if pile_report:
            add_records("Pile summary",[{"Workbook":pile_source,"Conclusion":pile_conclusion(pile_report,lang),"Unit":pile_report["unit"],"Basis confirmed":pile_report["confirmed"],"Coverage":f"{pile_report['covered']}/{pile_report['expected']}","Warnings":"; ".join(pile_report["combo_warnings"])}])
            add_records("Pile service combinations",pile_report["by_combo"])
            add_records("Pile governing",pile_report["per_pile"])
            add_records("Pile joint combo results",pile_report["checks"])
            add_records("Pile raw and excluded",pile_report["rows"])
            add_records("Pile combination definitions",pile_report["definitions"])
        add_records("Checklist comparison",checklist_report)
        for r in rows:
            ws.append([("'"+str(x)) if str(x).startswith(("=","+","-","@")) else x for x in r.values()])
        ws.freeze_panes="A2";ws.auto_filter.ref=ws.dimensions
        for c in ws[1]:c.font=Font(bold=True)
        for col,width in zip("ABCDEFGHIJK",[12,24,65,35,24,14,65,65,65,24,65]):ws.column_dimensions[col].width=width
        for row in ws.iter_rows(min_row=2):
            for c in row:c.alignment=Alignment(wrap_text=True,vertical="top")
        meta=wb.create_sheet("Coverage");meta.append(["Project",state["project"]]);meta.append(["Reviewer",email]);meta.append(["Scanned pages",f"{scanned}/{total}"]);meta.append(["Reviewed rules",f"{len(rows)}/{len(required_rules)}"]);meta.append(["Disclaimer","Preliminary QA only; not approval"]);meta.append(["Document ID","File","Type","Pages"])
        for d in state["manifest"]:meta.append([d["id"],d["name"],d["type"],d["pages"]])
        meta.append(["Analysis status",state.get("analysis_status","not started")]);meta.append(["Enabled checks",", ".join(k for k,v in current_options.items() if v)]);meta.append(["Architectural agreement",arch_status]);meta.append(["Pending categories",", ".join(c for c in CATEGORIES if c not in state["reviewed_categories"] and ((c==ARCH_CATEGORY and arch_status!="not_requested") or (c!=ARCH_CATEGORY and current_options.get("ai"))))])
        meta.append(["Failed pages",", ".join(state["errors"])])
        buf=io.BytesIO();wb.save(buf)
        doc=Document();doc.add_heading("STRUCTURAL CHECK SUPERVISOR™",0);doc.add_paragraph(f"{state['project']} | {email}")
        doc.add_paragraph(f"Preliminary QA only – scanned pages {scanned}/{total}; reviewed rules {len(rows)}/{len(required_rules)}; unresolved reviewed rules {unresolved}. Not design approval.")
        doc.add_paragraph("Architectural agreement: "+arch_status)
        doc.add_paragraph("Pending categories: "+", ".join(c for c in CATEGORIES if c not in state["reviewed_categories"] and ((c==ARCH_CATEGORY and arch_status!="not_requested") or (c!=ARCH_CATEGORY and current_options.get("ai")))))
        doc.add_heading(t("Executive conclusion & next actions","สรุปผลและสิ่งที่ต้องดำเนินการ"),1)
        for item in executive:
            doc.add_heading(item["title"],2);doc.add_paragraph(item["text"])
        if pile_report:
            doc.add_heading(t("Pile service load vs allowable capacity","น้ำหนักใช้งานเทียบกำลังรับน้ำหนักเสาเข็ม"),1)
            doc.add_paragraph(str(pile_source))
            doc.add_paragraph(pile_conclusion(pile_report,lang))
            for warning in pile_report["combo_warnings"]:doc.add_paragraph(warning)
            table=doc.add_table(rows=1,cols=7);table.style="Table Grid"
            for c,label in zip(table.rows[0].cells,["Combination","Joint","Service load","Allowable","D/C","Over / uplift","Missing / unknown"]):c.text=label
            for r in pile_report["by_combo"]:
                cells=table.add_row().cells
                vals=[r["combination"],r["governing_point"],r["max_demand"],r["allowable"],round(r["max_ratio"],3) if r["max_ratio"] is not None else None,f"{r['over_limit']} / {r['uplift']}",f"{r['missing']} / {r['unknown']}"]
                for c,x in zip(cells,vals):c.text="" if x is None else str(x)
            doc.add_paragraph("See XLSX for each joint / combination, allowable-load source, model match, exclusions and all original reaction rows.")
        for d in state["manifest"]:doc.add_paragraph(f'{d["id"]}: {d["name"]} ({d["type"]}, {d["pages"]} pages)')
        if ifc_report:
            doc.add_heading("IFC column geometric screening",1)
            doc.add_paragraph("L/(0.3b), b=min(B,D); 32–34 is an internal review band, not code approval. Candidate face-to-face clear height is not verified effective length. Up to ten priority examples; full results in XLSX.")
            table=doc.add_table(rows=1,cols=7)
            for c,label in zip(table.rows[0].cells,["Member","Storey","L clear m","b m","L/(0.3b)","Screen / support","Engineer"]):c.text=label
            for r in sorted(ifc_report,key=lambda x:-(x.get("ratio") or x.get("body_ratio") or 0))[:10]:
                cells=table.add_row().cells
                vals=[r["member"],r["storey"],r["clear_height_m"],r["B_m"],r["ratio"],r["screen"]+" / "+r.get("support_screen","unknown"),r["Engineer decision"]]
                for c,x in zip(cells,vals):c.text="" if x is None else str(x)
        if pmm_report:
            doc.add_heading("Reported column PMM utilization",1)
            doc.add_paragraph(f"Target ≤0.70; >0.70 through 1.00: review; >1.00: priority review. {len(pmm_report)} reported rows; up to twenty priority examples below; full flagged source rows in Excel. No independent capacity calculation.")
            flagged=[r for r in pmm_governing if r["screen"]!="within_target" or r["design_message"]]
            table=doc.add_table(rows=1,cols=7)
            for c,label in zip(table.rows[0].cells,["Storey","Column","Ratio","Source","Combo","Screen / message","Engineer"]):c.text=label
            for r in sorted(flagged,key=lambda x:-(x.get("ratio") or 0))[:20]:
                cells=table.add_row().cells
                for c,x in zip(cells,[r["storey"],r["member"],r["ratio"],r["Document"]+" "+r["sheet"]+":"+r["cell"],r["combo"],r["screen"]+" "+r["design_message"],r["Engineer decision"]+" "+r["Engineer note"]]):c.text="" if x is None else str(x)
        for m in e2k_report:
            doc.add_heading("ETABS model evidence",1)
            doc.add_paragraph(f"{m['program']} — native units {m['units']}; {len(m['load_patterns'])} load patterns, {len(m['supports'])} explicit support assignments. See XLSX for full input records. Not solved.")
            doc.add_heading(t("Column height conclusion","สรุปผลความสูงเสา"),2)
            doc.add_paragraph(column_conclusion(m.get("column_geometry"),lang))
            doc.add_paragraph("Joint and estimated clear L/(0.3b) are geometric indices, not effective kLu/r. Up to five priority examples shown below; see XLSX for every member and evidence.")
            for x in [r for r in m.get("column_geometry",{}).get("rows",[]) if r["screen"] in {"above_34","review_32_34","unknown"}][:5]:
                if x["screen"] in {"above_34","review_32_34","unknown"}:doc.add_paragraph(f"{x['member']} / {x['storey']}: {x['section']}; joint L={x['joint_length_m']} m, geometric index={x['joint_ratio']}; estimated clear L={x['estimated_clear_height_m']} m, index={x['estimated_clear_ratio']}. {x['clear_basis']}")
            for x in m["materials"]:doc.add_paragraph(f"{x['material']}: f'c={x.get('FC_MPa')} MPa, fy={x.get('FY_MPa')} MPa; source lines {x['source_lines']}")
        if checklist_report:
            doc.add_heading("Uploaded checklist comparison",1)
            for r in checklist_report:doc.add_paragraph(f"{r['sheet']} row {r['row']}: {r['rule']} — {r['status']}: {r['observation']}")
        for r in rows:
            doc.add_heading(f'{r["ID"]} · {r["Category"]} · {r["Severity"]}',2)
            for k in ["Rule","Source","AI status","Observation","Evidence","Question","Engineer decision","Engineer note"]:doc.add_paragraph(f"{k}: {r[k]}")
        out=io.BytesIO();doc.save(out)
        c1,c2=st.columns(2);c1.download_button(t("Download XLSX","ดาวน์โหลด XLSX"),buf.getvalue(),"structural_inspection.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");c2.download_button(t("Download DOCX","ดาวน์โหลด DOCX"),out.getvalue(),"structural_inspection.docx","application/vnd.openxmlformats-officedocument.wordprocessingml.document")
