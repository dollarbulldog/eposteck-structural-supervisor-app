import io, json, os, datetime
from pathlib import Path
import streamlit as st
import pandas as pd
from docx import Document
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment
from openai import OpenAI
from engine import *
from cloud_store import CloudStore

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
st.info(t("AI-assisted QA only. Findings require an engineer's verification; this is not design approval.","ระบบช่วยตรวจแบบด้วย AI เท่านั้น วิศวกรต้องตรวจสอบผล ไม่ใช่การอนุมัติแบบ"))
def init():
    return {"version":"1.0","project":"","manifest":[],"scans":[],"errors":{},"category_errors":{},"findings":[],"reviewed_categories":[],"answers":{},"ifc_answers":{},"pmm_answers":{},"language":lang,"owner":email}
if "review" not in st.session_state: st.session_state.review=init()
state=st.session_state.review
state.setdefault("ifc_answers",{})
state.setdefault("pmm_answers",{})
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
            if st.button(t("Open saved project","เปิดโครงการ")):
                try:
                    v,b=cloud.open(chosen);st.session_state.review=v;st.session_state.cloud_files=b;st.session_state.active_files=b;st.session_state.upload_generation=st.session_state.get("upload_generation",0)+1;st.session_state.project_name=v["project"];st.session_state.pop("cloud_save_error",None);st.rerun()
                except Exception: st.error(t("Cannot open this project.","ไม่สามารถเปิดโครงการนี้ได้"))
    project=st.text_input(t("Project name","ชื่อโครงการ"),value=state["project"],key="project_name")
    if state["project"]!=project:
        state["project"]=project
        persist()
    generation=st.session_state.get("upload_generation",0)
    uploads=st.file_uploader(t("Upload project files","อัปโหลดไฟล์โครงการ"),type=["pdf","ifc","xlsx","xls"],accept_multiple_files=True,key=f"unified_upload_{generation}")
    st.caption(t("Select PDF, IFC and Excel files together. IFC and Excel are classified automatically. Choose a role for each PDF.","เลือก PDF, IFC และ Excel พร้อมกันได้ ระบบจำแนก IFC และ Excel อัตโนมัติ เลือกประเภทสำหรับ PDF แต่ละไฟล์"))
    uploaded_files=[]
    for i,f in enumerate(uploads):
        data=f.getvalue()
        role="Structural"
        if Path(f.name).suffix.lower()==".pdf":
            role=st.selectbox(f.name,["Structural","Architectural","Supporting"],format_func=lambda x:{"Structural":t("Structural drawing","แบบโครงสร้าง"),"Architectural":t("Architectural drawing","แบบสถาปัตยกรรม"),"Supporting":t("Supporting document","เอกสารประกอบ")}[x],key=f"pdf_role_{generation}_{i}_{fingerprint(data)[:16]}")
        uploaded_files.append((f.name,upload_type(f.name,role),data))
    queued_manifest=[]
    if uploaded_files:
        try:
            queued_manifest=manifest(uploaded_files)
            st.dataframe(pd.DataFrame(queued_manifest)[["name","type","pages"]],hide_index=True,use_container_width=True)
        except Exception:
            st.error(t("A selected file is invalid or unreadable. Please remove or replace it.","ไฟล์ที่เลือกอ่านไม่ได้ กรุณาลบหรือเปลี่ยนไฟล์"))
    files=st.session_state.get("active_files") or st.session_state.get("cloud_files",[])
    try:active_manifest=manifest(files)
    except Exception:active_manifest=[]
    active_match=bool(active_manifest) and active_manifest==state["manifest"]
    if st.button(t("Start new review with selected files","เริ่มตรวจไฟล์ที่เลือก"),type="primary",disabled=not queued_manifest or not any(d["type"]!="Architectural" for d in queued_manifest)):
        st.session_state.review=init()
        st.session_state.review.update(project=project,manifest=queued_manifest)
        st.session_state.active_files=uploaded_files
        st.session_state.upload_generation=generation+1
        st.session_state.pop("cloud_files",None)
        st.session_state.pop("cloud_save_error",None)
        st.rerun()
    if active_match and queued_manifest and all(d["type"]=="Architectural" for d in queued_manifest):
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
                st.session_state.upload_generation=generation+1
                st.rerun()
            except Exception:st.error(t("Could not add architectural files. Check PDFs or reopen the project.","เพิ่มแบบสถาปัตยกรรมไม่ได้ กรุณาตรวจไฟล์หรือเปิดโครงการใหม่"))
    if uploaded_files and queued_manifest and all(d["type"]=="Architectural" for d in queued_manifest) and not active_match:
        st.info(t("Select structural files as well, or open an existing project to add these architectural PDFs.","เลือกไฟล์โครงสร้างด้วย หรือเปิดโครงการเดิมเพื่อเพิ่มแบบสถาปัตยกรรม"))
    if active_match:
        st.caption(t("Current project files","ไฟล์โครงการปัจจุบัน"))
        st.dataframe(pd.DataFrame(active_manifest)[["id","name","type","pages"]],hide_index=True,use_container_width=True)
    if uploaded_files and active_match:
        st.info(t("Selected files are not applied yet. Start a new review, add architectural PDFs, or clear the selection to continue the current review.","ไฟล์ที่เลือกยังไม่ถูกนำเข้า เริ่มตรวจใหม่ เพิ่มแบบสถาปัตยกรรม หรือล้างการเลือกเพื่อตรวจโครงการเดิมต่อ"))
    matching=active_match and not uploaded_files
    if cloud and matching and not state.get("cloud_id"):
        st.caption(t("Saving sends the current documents and review to your organization's private cloud bucket. Only your authorized Google account can reopen the project in the app.","การบันทึกจะส่งไฟล์และผลตรวจไปยังพื้นที่คลาวด์ส่วนตัวขององค์กร บัญชี Google ของคุณเท่านั้นที่เปิดโครงการผ่านแอปได้"))
        if st.button(t("Save project to cloud","บันทึกโครงการบนคลาวด์")):
            try:
                saved=cloud.create(state,files);state.update(saved);st.session_state.cloud_files=files;st.session_state.pop("cloud_projects",None);st.rerun()
            except Exception: st.error(t("Cloud save failed. Check bucket credentials or storage capacity.","บันทึกคลาวด์ไม่สำเร็จ ตรวจสิทธิ์หรือพื้นที่จัดเก็บ"))

with tabs[0]:
    total=sum(d["pages"] for d in state["manifest"])
    scanned=len(state["scans"])
    core_docs,core_scans,core_ids=scoped_review(state)
    core_total=len(core_ids);core_scanned=len(core_scans)
    structure_categories=[c for c in CATEGORIES if c!=ARCH_CATEGORY]
    st.subheader(t("Inspect drawings","ตรวจแบบ"))
    st.progress(core_scanned/max(1,core_total),text=f"{core_scanned}/{core_total} "+t("Structural items processed","รายการโครงสร้างที่ตรวจแล้ว"))
    detail=True
    key=secret("OPENAI_API_KEY")
    if not key: st.warning(t("OpenAI API key is not configured.","ยังไม่ได้ตั้งค่า OpenAI API key"))
    if not active_match and state["manifest"]: st.warning(t("Current project files unavailable. Reopen the saved project.","ไม่พบไฟล์โครงการปัจจุบัน กรุณาเปิดโครงการที่บันทึกไว้ใหม่"))
    if state["language"]!=lang: st.caption(t("AI output language was set when review started; interface language can change independently.","ภาษาผลตรวจ AI กำหนดตอนเริ่มตรวจ ภาษาเมนูเปลี่ยนได้"))
    if state["findings"] and core_scanned<core_total: st.warning(t("Review results will be discarded if new pages are scanned. Save the existing review if needed.","ผลตรวจเดิมจะถูกล้างเมื่อสแกนหน้าเพิ่ม ควรบันทึกก่อน"))
    done={s["page_id"] for s in state["scans"]}
    ifc_pending=[(i,d) for i,d in enumerate(state["manifest"]) if is_ifc(d) and f'{d["id"]}:P1' not in done]
    pdf_pending=bool(pending_pdf(state["manifest"],state["scans"]))
    pmm_pending=[(i,d) for i,d in enumerate(state["manifest"]) if is_excel(d) and f'{d["id"]}:P1' not in done]
    if any(is_excel(d) for d in state["manifest"]):
        st.subheader(t("Column PMM ratio check","ตรวจค่า PMM เสา"))
        st.caption(t("Target ≤0.70; >0.70–1.00: review; >1.00: priority review. Reported utilization only; no structural calculation or GPT call.","เป้าหมาย ≤0.70; >0.70–1.00: ทบทวน; >1.00: ตรวจด่วน ตรวจค่าที่รายงานเท่านั้น ไม่คำนวณโครงสร้างหรือเรียก GPT"))
        if st.button(t("Analyze Excel PMM / retry","ตรวจ Excel PMM / ลองใหม่"),type="primary",disabled=not matching or not pmm_pending):
            for i,d in pmm_pending:
                pid=f'{d["id"]}:P1'
                try:
                    result=extract_pmm(d,files[i][2],state["language"])
                    state["scans"].append(result);state["errors"].pop(pid,None)
                    invalidate_review(state,structural_only=True)
                except Exception as e:state["errors"][pid]=type(e).__name__
                persist()
            st.rerun()
        pr=pmm_rows(state,True)
        all_pmm=pmm_rows(state)
        for scan in state["scans"]:
            x=scan["scan"]
            if "pmm_rows" in x:
                st.caption(x["title"]+" · "+t("PMM sheets: ","แท็บ PMM: ")+", ".join(x["matched_sheets"]))
                for msg in x.get("unreadable",[]):st.warning(msg)
        if pr:
            c=st.columns(4)
            c[0].metric(t("Result rows","แถวผลตรวจ"),len(all_pmm))
            c[1].metric(t("Above 0.70 to 1.00","เกิน 0.70 ถึง 1.00"),sum(r["screen"]=="above_target" for r in pr))
            c[2].metric(t("Above 1.00","เกิน 1.00"),sum(r["screen"]=="above_1" for r in pr))
            c[3].metric(t("Unknown / messages","ไม่ทราบ / ข้อความเตือน"),sum(r["screen"]=="unknown" or bool(r["design_message"]) for r in pr))
            st.caption(t("Worst reported ratio by exact storey/member within each workbook, plus rows with missing values or design messages. Source rows remain in the report.","แสดงค่า PMM สูงสุดของเสาแต่ละชั้นในแต่ละไฟล์ และแถวที่ไม่ทราบค่า/มีข้อความเตือน เก็บข้อมูลต้นฉบับในรายงาน"))
            st.dataframe(pd.DataFrame(pr).reindex(columns=["Document","storey","member","section","ratio","screen","sheet","cell","combo","station","design_message","Engineer decision"]),hide_index=True,use_container_width=True)
            flagged=[r for r in pr if r["screen"]!="within_target" or r["design_message"]]
            if flagged:
                opts={pmm_key(r["Document"],r):r for r in flagged}
                rid=st.selectbox(t("PMM item to review","รายการ PMM ที่ต้องทบทวน"),list(opts),format_func=lambda k:f'{opts[k]["storey"]} · {opts[k]["member"]} · {opts[k]["ratio"]} · {opts[k]["sheet"]}:{opts[k]["cell"]}')
                r=opts[rid];st.write(t("Confirm the controlling design combination and section; verify any high or missing reported ratio.","ตรวจสอบชุดแรงและหน้าตัดที่ควบคุม พร้อมยืนยันค่า PMM ที่สูงหรือขาดหาย"))
                old=state["pmm_answers"].get(rid,{})
                with st.form("pmm_answer_"+rid):
                    options=["pending","confirmed","issue","skipped"]
                    decision=st.radio(t("PMM decision","ผลพิจารณา PMM"),options,index=options.index(old.get("decision","pending")),format_func=lambda x:{"pending":t("Pending","รอตรวจ"),"confirmed":t("Confirmed","ยืนยัน"),"issue":t("Issue / action","ต้องแก้ไข"),"skipped":t("Skipped","ข้าม")}[x])
                    note=st.text_area(t("Engineer note","หมายเหตุวิศวกร"),old.get("note",""))
                    if st.form_submit_button(t("Save PMM response","บันทึกผล PMM")):
                        if decision in {"confirmed","issue"} and not note.strip():st.error(t("Provide supporting evidence.","กรุณาระบุหลักฐาน"))
                        else:
                            state["pmm_answers"][rid]={"decision":decision,"note":note.strip(),"reviewer":email,"at":datetime.datetime.now(datetime.timezone.utc).isoformat()};persist();st.rerun()
    if any(is_ifc(d) for d in state["manifest"]):
        st.subheader(t("IFC column clear-height and support check","ตรวจความสูงช่วงโล่งและจุดรองรับเสา IFC"))
        st.caption(t("Local IFC geometry processing; no GPT call. L/(0.3b), b=min(B,D). ≤32: lower screen band; >32–34: review; >34: priority review. L is candidate geometric clear height, not confirmed effective length.","ประมวลผล IFC โดยไม่ใช้ GPT: L/(0.3b), b=min(B,D). ≤32 อยู่ในช่วงคัดกรอง; >32–34 ทบทวน; >34 ควรตรวจเป็นลำดับแรก L คือความสูงช่วงโล่งจากเรขาคณิต ไม่ใช่ความยาวประสิทธิผล"))
        if st.button(t("Analyze IFC / retry","วิเคราะห์ IFC / ลองใหม่"),type="primary",disabled=not matching or not ifc_pending):
            i,d=ifc_pending[0];pid=f'{d["id"]}:P1'
            try:
                with st.spinner(t("Processing IFC geometry…","กำลังประมวลผลเรขาคณิต IFC…")):
                    result=extract_ifc(d,files[i][2],state["language"])
                    state["scans"].append(result);state["errors"].pop(pid,None)
                    invalidate_review(state,structural_only=True)
            except Exception as e:
                state["errors"][pid]=type(e).__name__
            persist();st.rerun()
        ir=ifc_rows(state)
        if ir:
            c=st.columns(4)
            c[0].metric(t("Columns","จำนวนเสา"),len(ir))
            c[1].metric(t("Above 34","เกิน 34"),sum(r["screen"]=="above_range" for r in ir))
            c[2].metric(t("32–34 review","ทบทวน 32–34"),sum(r["screen"]=="review_range" for r in ir))
            c[3].metric(t("Unconfirmed support / height","จุดรองรับ / ช่วงโล่งไม่ยืนยัน"),sum(r["screen"]=="unknown" for r in ir))
            tbl=pd.DataFrame(ir)
            cols_show=["Document","member","storey","B_m","D_m","body_height_m","clear_height_m","body_ratio","ratio","screen","geometry_status","bottom_support_found","top_support_found","support_screen","Engineer decision","guid"]
            st.dataframe(tbl.reindex(columns=cols_show),hide_index=True,use_container_width=True)
            q=[r for r in ir if r["screen"]!="within_lower_limit"]
            if q:
                st.caption(t("Select a flagged or unconfirmed column for engineer confirmation.","เลือกเสาที่ต้องทบทวนหรือข้อมูลไม่ยืนยัน"))
                choices={r["Document"]+"|"+r["guid"]:r for r in q}
                rid=st.selectbox(t("IFC column","เสา IFC"),list(choices),format_func=lambda k:choices[k]["member"]+" · "+choices[k]["storey"]+" · "+choices[k]["screen"])
                r=choices[rid]
                st.write(r["note"]);st.caption(t("End-face detection is a geometry check, not proof of support or load path.","การตรวจพบผิวสัมผัสเป็นเพียงเรขาคณิต ไม่ยืนยันการรองรับหรือเส้นทางถ่ายแรง"));st.write({"GUID":r["guid"],"support GUIDs":r["support_guids"],"candidate vertical segments [bottom Z, top Z, L] m":r["clear_segments_m"]})
                old=state["ifc_answers"].get(rid,{})
                with st.form("ifc_answer_"+rid):
                    options=["pending","confirmed","issue","skipped"]
                    choice=st.radio(t("Engineer decision","ผลพิจารณาวิศวกร"),options,index=options.index(old.get("decision","pending")),format_func=lambda x:{"pending":t("Pending","รอตรวจ"),"confirmed":t("Confirmed","ยืนยัน"),"issue":t("Issue / action","ต้องแก้ไข"),"skipped":t("Skipped","ข้าม")}[x])
                    note=st.text_area(t("Verification / corrected clear height / calculation","ผลยืนยัน / ความสูงช่วงโล่งที่แก้ไข / รายการคำนวณ"),old.get("note",""))
                    if st.form_submit_button(t("Save column response","บันทึกผลตรวจเสา")):
                        if choice in {"confirmed","issue"} and not note.strip():st.error(t("Provide supporting evidence.","กรุณาระบุหลักฐาน"))
                        else:
                            state["ifc_answers"][rid]={"decision":choice,"note":note.strip(),"reviewer":email,"at":datetime.datetime.now(datetime.timezone.utc).isoformat()};persist();st.rerun()
        else:
            for s in state["scans"]:
                if "ifc_columns" in s.get("scan",{}): st.warning(s["scan"]["summary"]+" "+str(s["scan"].get("unreadable",[])))
    if st.button(t("Scan all structural PDFs / retry","ตรวจ PDF โครงสร้างทั้งหมด / ลองใหม่"),type="primary",disabled=not matching or not key or not pdf_pending):
        client=OpenAI(api_key=key,timeout=180,max_retries=1)
        done={s["page_id"] for s in state["scans"]}
        pending=[(d,p,files[i][2]) for i,d,p in pending_pdf(state["manifest"],state["scans"])]
        prog=st.progress(0)
        for j,(d,p,b) in enumerate(pending):
            pid=f'{d["id"]}:P{p+1}'
            prog.progress(j/max(1,len(pending)),text=pid)
            try:
                result=extract_page(client,model,d,p,b,state["language"],detail)
                state["scans"].append(result); state["errors"].pop(pid,None)
                # Do not mix findings from earlier incomplete evidence with updated evidence.
                invalidate_review(state)
            except Exception as e:
                state["errors"][pid]=type(e).__name__
            prog.progress((j+1)/max(1,len(pending)),text=pid)
            persist()
        st.rerun()
    if any(p in core_ids for p in state["errors"]): st.warning(t("Failed pages remain unreviewed: ","หน้าที่ตรวจไม่สำเร็จ: ")+", ".join(p for p in state["errors"] if p in core_ids))
    if state["scans"]:
        with st.expander(t("Page inventory / extracted observations","รายการหน้า / ข้อมูลที่อ่านได้")):
            for s in core_scans:
                st.markdown(f'**{s["page_id"]}** · {s["scan"].get("sheet","")} · {s["scan"].get("title","")}')
                st.write(s["scan"].get("summary",""))
                st.caption(str(s["scan"].get("unreadable",[])))
    st.divider()
    st.subheader(t("Structural checklist and engineering judgment","ตรวจรายการโครงสร้างและข้อสังเกตวิศวกรรม"))
    remaining=[c for c in structure_categories if c not in state["reviewed_categories"]]
    st.progress((len(structure_categories)-len(remaining))/max(1,len(structure_categories)),text=f"{len(structure_categories)-len(remaining)}/{len(structure_categories)} "+t("categories","หมวด"))
    if st.button(t("Review structural checklist","ตรวจรายการโครงสร้าง"),type="primary",disabled=not rules_ready or not key or not matching or core_total==0 or core_scanned!=core_total or not remaining):
        for category in remaining:
            try:
                with st.spinner(t("Analyzing ","กำลังตรวจ ")+category):
                    result=review_category(OpenAI(api_key=key,timeout=300,max_retries=1),model,category,core_scans,core_docs,state["language"],guidance)
                    state["findings"].extend(result);state["reviewed_categories"].append(category);state["category_errors"].pop(category,None)
            except Exception as e:state["category_errors"][category]=type(e).__name__
            persist()
        st.rerun()
    core_errors={c:v for c,v in state["category_errors"].items() if c!=ARCH_CATEGORY}
    if core_errors:st.warning(t("Category failed; retry: ","หมวดที่ตรวจไม่สำเร็จ: ")+str(core_errors))
    if core_total and core_scanned<core_total:st.caption(t("Process structural files before checklist review.","ตรวจไฟล์โครงสร้างก่อนตรวจรายการ"))
with tabs[1]:
    st.subheader(t("Architectural agreement (optional)","ตรวจความสอดคล้องสถาปัตย์ (ไม่บังคับ)"))
    st.caption(t("Compare matching structural and architectural plans for grids, column positions, dimensions, levels, openings and conflicts. Skip this tab if not needed.","เปรียบเทียบแนวกริด ตำแหน่งเสา มิติ ระดับ ช่องเปิด และข้อขัดแย้งของแบบโครงสร้างกับสถาปัตย์ ข้ามได้หากไม่ต้องการ"))
    existing_arch=[d for d in state["manifest"] if d["type"]=="Architectural"]
    if existing_arch:st.dataframe(pd.DataFrame(existing_arch)[["name","pages"]],hide_index=True,use_container_width=True)
    if not existing_arch:st.caption(t("To add architectural PDFs, use the unified uploader in the Structural tab and select Architectural drawing.","เพิ่มแบบสถาปัตยกรรมผ่านปุ่มอัปโหลดในแท็บโครงสร้าง แล้วเลือกประเภทแบบสถาปัตยกรรม"))
    if not state["manifest"]:st.info(t("Start a project in the first tab.","เริ่มโครงการในแท็บแรก"))
    arch_status=architecture_status(state)
    if arch_status=="not_requested":st.info(t("Not requested — structural review can be completed without this check.","ไม่ได้ร้องขอ — ตรวจโครงสร้างได้โดยไม่ต้องตรวจส่วนนี้"))
    elif arch_status=="missing_structural_pdf":st.warning(t("Structural PDFs are needed for architectural comparison.","ต้องมี PDF โครงสร้างเพื่อเปรียบเทียบ"))
    elif arch_status=="reviewed":st.success(t("Architectural comparison completed; see Questions and Report.","ตรวจเปรียบเทียบแล้ว ดูคำถามและรายงาน"))
    else:st.info(t("Architectural comparison pending.","รอตรวจเปรียบเทียบแบบ"))
    arch_docs,arch_scans,arch_ids=scoped_review(state,True)
    if arch_status in {"pending","reviewed"}:
        st.progress(len(arch_scans)/max(1,len(arch_ids)),text=f"{len(arch_scans)}/{len(arch_ids)} "+t("PDF pages processed","หน้า PDF ที่ตรวจแล้ว"))
        if st.button(t("Check architectural agreement","ตรวจความสอดคล้องแบบ"),type="primary",disabled=not matching or not key or not rules_ready or ARCH_CATEGORY not in CATEGORIES or arch_status=="reviewed"):
            client=OpenAI(api_key=key,timeout=180,max_retries=1)
            pending=[(i,d,p) for i,d,p in pending_pdf(state["manifest"],state["scans"])+pending_pdf(state["manifest"],state["scans"],True) if d["id"] in {x["id"] for x in arch_docs}]
            prog=st.progress(0)
            for j,(i,d,p) in enumerate(pending):
                pid=f'{d["id"]}:P{p+1}'
                try:
                    result=extract_page(client,model,d,p,files[i][2],state["language"],True)
                    state["scans"].append(result);state["errors"].pop(pid,None)
                    invalidate_review(state,d["type"]=="Architectural")
                except Exception as e:state["errors"][pid]=type(e).__name__
                prog.progress((j+1)/max(1,len(pending)),text=pid);persist()
            docs,evidence,expected=scoped_review(state,True)
            if {s["page_id"] for s in evidence}==expected:
                try:
                    with st.spinner(t("Comparing drawings…","กำลังเปรียบเทียบแบบ…")):
                        result=review_category(OpenAI(api_key=key,timeout=300,max_retries=1),model,ARCH_CATEGORY,evidence,docs,state["language"],guidance)
                        invalidate_review(state,True);state["findings"].extend(result);state["reviewed_categories"].append(ARCH_CATEGORY)
                except Exception as e:state["category_errors"][ARCH_CATEGORY]=type(e).__name__
                persist()
            st.rerun()
        if ARCH_CATEGORY in state["category_errors"]:st.warning(t("Comparison failed; retry.","เปรียบเทียบไม่สำเร็จ กรุณาลองใหม่"))
        failed=[p for p in state["errors"] if p in arch_ids]
        if failed:st.warning(t("Unprocessed pages: ","หน้าที่ยังตรวจไม่สำเร็จ: ")+", ".join(failed))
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
            if st.form_submit_button(t("Save and continue","บันทึกและดำเนินการต่อ"),type="primary"):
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
    if architecture_status(state)=="not_requested":rows=[r for r in rows if r["Category"]!=ARCH_CATEGORY]
    ifc_report=ifc_rows(state)
    pmm_report=pmm_rows(state)
    pmm_governing=pmm_rows(state,True)
    arch_status=architecture_status(state)
    required_rules=[r for r in RULES if r["category"]!=ARCH_CATEGORY or arch_status!="not_requested"]
    st.caption(t("Architectural agreement: ","ความสอดคล้องสถาปัตย์: ")+{"not_requested":t("Not requested","ไม่ได้ร้องขอ"),"missing_structural_pdf":t("Missing structural PDF","ไม่มี PDF โครงสร้าง"),"pending":t("Pending","รอตรวจ"),"reviewed":t("Reviewed","ตรวจแล้ว")}[arch_status])
    unresolved=sum(r["Engineer decision"] in {"pending","skipped","issue"} for r in rows)
    cols=st.columns(3);cols[0].metric(t("Scanned pages","สแกนแล้ว"),f"{scanned}/{total}");cols[1].metric(t("Reviewed rules","กฎที่ตรวจ"),f"{len(rows)}/{len(required_rules)}");cols[2].metric(t("Unresolved reviewed rules","กฎที่ยังไม่ปิด"),unresolved)
    st.warning(t("Preliminary QA report only; skipped/pending issues and unreviewed pages/rules remain unresolved. No final release is implied.","รายงานตรวจเบื้องต้นเท่านั้น รายการข้าม/รอยืนยัน และหน้า/กฎที่ยังไม่ตรวจยังคงค้างอยู่ ไม่ใช่การอนุมัติแบบ"))
    if rows: st.dataframe(pd.DataFrame(rows)[["ID","Category","AI status","Severity","Engineer decision","Observation","Question"]],hide_index=True,use_container_width=True)
    if ifc_report: 
        st.subheader(t("IFC column screening results","ผลคัดกรองเสาจาก IFC"))
        st.dataframe(pd.DataFrame(ifc_report).reindex(columns=["member","storey","clear_height_m","B_m","D_m","ratio","screen","bottom_support_found","top_support_found","support_screen","Engineer decision","Engineer note"]),hide_index=True,use_container_width=True)
    if pmm_report:
        st.subheader(t("Column PMM results","ผล PMM เสา"))
        st.dataframe(pd.DataFrame(pmm_governing).reindex(columns=["Document","storey","member","ratio","screen","sheet","cell","combo","design_message","Engineer decision","Engineer note"]),hide_index=True,use_container_width=True)
    if rows or ifc_report or pmm_report:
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

        for sheet_name,records in [("PMM governing",pmm_governing),("PMM all rows",pmm_report)]:
            if records:
                sh=wb.create_sheet(sheet_name);keys=list(records[0]);sh.append(keys)
                for r in records:
                    sh.append([("'"+v if isinstance(v,str) and v.startswith(("=","+","-","@")) else v) for v in [r.get(k) for k in keys]])
                sh.freeze_panes="A2";sh.auto_filter.ref=sh.dimensions
                for c in sh[1]:c.font=Font(bold=True)
        for r in rows:
            ws.append([("'"+str(x)) if str(x).startswith(("=","+","-","@")) else x for x in r.values()])
        ws.freeze_panes="A2";ws.auto_filter.ref=ws.dimensions
        for c in ws[1]:c.font=Font(bold=True)
        for col,width in zip("ABCDEFGHIJK",[12,24,65,35,24,14,65,65,65,24,65]):ws.column_dimensions[col].width=width
        for row in ws.iter_rows(min_row=2):
            for c in row:c.alignment=Alignment(wrap_text=True,vertical="top")
        meta=wb.create_sheet("Coverage");meta.append(["Project",state["project"]]);meta.append(["Reviewer",email]);meta.append(["Scanned pages",f"{scanned}/{total}"]);meta.append(["Reviewed rules",f"{len(rows)}/{len(required_rules)}"]);meta.append(["Disclaimer","Preliminary QA only; not approval"]);meta.append(["Document ID","File","Type","Pages"])
        for d in state["manifest"]:meta.append([d["id"],d["name"],d["type"],d["pages"]])
        meta.append(["Architectural agreement",arch_status]);meta.append(["Pending categories",", ".join(c for c in CATEGORIES if c not in state["reviewed_categories"] and (c!=ARCH_CATEGORY or arch_status!="not_requested"))])
        meta.append(["Failed pages",", ".join(state["errors"])])
        buf=io.BytesIO();wb.save(buf)
        doc=Document();doc.add_heading("STRUCTURAL CHECK SUPERVISOR™",0);doc.add_paragraph(f"{state['project']} | {email}")
        doc.add_paragraph(f"Preliminary QA only – scanned pages {scanned}/{total}; reviewed rules {len(rows)}/{len(required_rules)}; unresolved reviewed rules {unresolved}. Not design approval.")
        doc.add_paragraph("Architectural agreement: "+arch_status)
        doc.add_paragraph("Pending categories: "+", ".join(c for c in CATEGORIES if c not in state["reviewed_categories"] and (c!=ARCH_CATEGORY or arch_status!="not_requested")))
        for d in state["manifest"]:doc.add_paragraph(f'{d["id"]}: {d["name"]} ({d["type"]}, {d["pages"]} pages)')
        if ifc_report:
            doc.add_heading("IFC column geometric screening",1)
            doc.add_paragraph("L/(0.3b), b=min(B,D); 32–34 is an internal review band, not code approval. Candidate face-to-face clear height is not verified effective length.")
            table=doc.add_table(rows=1,cols=7)
            for c,label in zip(table.rows[0].cells,["Member","Storey","L clear m","b m","L/(0.3b)","Screen / support","Engineer"]):c.text=label
            for r in ifc_report:
                cells=table.add_row().cells
                vals=[r["member"],r["storey"],r["clear_height_m"],r["B_m"],r["ratio"],r["screen"]+" / "+r.get("support_screen","unknown"),r["Engineer decision"]]
                for c,x in zip(cells,vals):c.text="" if x is None else str(x)
        if pmm_report:
            doc.add_heading("Reported column PMM utilization",1)
            doc.add_paragraph(f"Target ≤0.70; >0.70 through 1.00: review; >1.00: priority review. {len(pmm_report)} reported rows; see Excel for all source rows. No independent capacity calculation.")
            flagged=[r for r in pmm_governing if r["screen"]!="within_target" or r["design_message"]]
            table=doc.add_table(rows=1,cols=7)
            for c,label in zip(table.rows[0].cells,["Storey","Column","Ratio","Source","Combo","Screen / message","Engineer"]):c.text=label
            for r in flagged:
                cells=table.add_row().cells
                for c,x in zip(cells,[r["storey"],r["member"],r["ratio"],r["Document"]+" "+r["sheet"]+":"+r["cell"],r["combo"],r["screen"]+" "+r["design_message"],r["Engineer decision"]+" "+r["Engineer note"]]):c.text="" if x is None else str(x)
        for r in rows:
            doc.add_heading(f'{r["ID"]} · {r["Category"]} · {r["Severity"]}',2)
            for k in ["Rule","Source","AI status","Observation","Evidence","Question","Engineer decision","Engineer note"]:doc.add_paragraph(f"{k}: {r[k]}")
        out=io.BytesIO();doc.save(out)
        c1,c2=st.columns(2);c1.download_button(t("Download XLSX","ดาวน์โหลด XLSX"),buf.getvalue(),"structural_inspection.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");c2.download_button(t("Download DOCX","ดาวน์โหลด DOCX"),out.getvalue(),"structural_inspection.docx","application/vnd.openxmlformats-officedocument.wordprocessingml.document")
