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
    if st.button(t("Sign in with Google","เข้าสู่ระบบด้วย Google"),type="primary"): st.login()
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
    return {"version":"1.0","project":"","manifest":[],"scans":[],"errors":{},"category_errors":{},"findings":[],"reviewed_categories":[],"answers":{},"ifc_answers":{},"language":lang,"owner":email}
if "review" not in st.session_state: st.session_state.review=init()
state=st.session_state.review
state.setdefault("ifc_answers",{})
if state["owner"]!=email:
    st.session_state.clear();st.rerun()
cloud=None
cloud_cfg=secret("cloud",{})
if all(cloud_cfg.get(x) for x in ("bucket","endpoint_url","access_key_id","secret_access_key")):
    try: cloud=CloudStore(cloud_cfg,email)
    except Exception: st.sidebar.error(t("Cloud configuration failed.","การตั้งค่าคลาวด์ไม่สำเร็จ"))
# The public Git repository contains no private checklist; load it only after login.
admin_emails={str(a).strip().lower() for a in secret("ADMIN_EMAILS",[]) if isinstance(a,str)}
if not cloud:
    st.error(t("Administrator must configure private cloud storage before use.","ผู้ดูแลต้องตั้งค่าพื้นที่คลาวด์ส่วนตัวก่อนใช้งาน"));st.stop()
try:
    private_rules=cloud.get_rules()
except cloud.client.exceptions.NoSuchKey:
    st.warning(t("Private rule database is not installed yet.","ยังไม่ได้ติดตั้งฐานข้อมูลกฎส่วนตัว"))
    if email in admin_emails:
        rule_file=st.file_uploader(t("Install private rule JSON (one time)","ติดตั้งไฟล์กฎส่วนตัว JSON (ครั้งเดียว)"),type=["json"])
        if rule_file and st.button(t("Install rules in private cloud","ติดตั้งกฎบนคลาวด์ส่วนตัว"),type="primary"):
            try: cloud.install_rules(json.loads(rule_file.getvalue()));st.rerun()
            except Exception: st.error(t("Rule installation failed or rules already installed.","ติดตั้งกฎไม่สำเร็จ หรือมีกฎอยู่แล้ว"))
    st.stop()
except Exception:
    st.error(t("Cannot read private rule database. Check cloud credentials and connectivity.","ไม่สามารถอ่านฐานข้อมูลกฎส่วนตัว โปรดตรวจสอบสิทธิ์คลาวด์"));st.stop()
configure_rules(private_rules)
st.sidebar.caption(f"Rules v1.0 ({len(RULES)})")
def persist():
    if cloud and state.get("cloud_id"):
        try:
            saved=cloud.save(state);state.update(saved);st.session_state.pop("cloud_save_error",None)
        except Exception:
            st.session_state["cloud_save_error"]=True
if "cloud_save_error" in st.session_state:
    st.sidebar.error(t("Cloud save failed or changed in another browser. Save a local checkpoint; reopen to resolve before continuing.","บันทึกคลาวด์ไม่สำเร็จหรือมีการแก้ไขจากเบราว์เซอร์อื่น โปรดบันทึก JSON และเปิดโครงการใหม่"))
if state.get("cloud_id") and cloud:
    st.sidebar.caption(t("Cloud project · autosave","โครงการบนคลาวด์ · บันทึกอัตโนมัติ"))
    if st.sidebar.button(t("Retry cloud save","ลองบันทึกคลาวด์อีกครั้ง")):
        persist();st.rerun()
elif not cloud:
    st.sidebar.warning(t("Cloud storage not configured; local checkpoint only.","ยังไม่ได้ตั้งค่าคลาวด์ ใช้ไฟล์ JSON เท่านั้น"))

tabs=st.tabs([t("1. Documents","1. เอกสาร"),t("2. AI inspection","2. ตรวจด้วย AI"),t("3. Questions","3. ตอบคำถาม"),t("4. Report","4. รายงาน")])
files=[]
with tabs[0]:
    st.subheader(t("Drawing set","ชุดแบบก่อสร้าง"))
    if cloud:
        st.subheader(t("My saved projects","โครงการที่บันทึกไว้"))
        if st.button(t("Refresh saved projects","รีเฟรชโครงการ")) or "cloud_projects" not in st.session_state:
            try: st.session_state.cloud_projects=cloud.list()
            except Exception: st.warning(t("Cannot list cloud projects. Check storage configuration.","ไม่สามารถแสดงโครงการคลาวด์ได้ กรุณาตรวจการตั้งค่า"))
        projects=st.session_state.get("cloud_projects",[])
        if projects:
            chosen=st.selectbox(t("Select project","เลือกโครงการ"),[d["id"] for d in projects],format_func=lambda pid:next(f'{d["project"]} · {d["scanned"]}/{d["pages"]} pages · {d["updated"][:10]}' for d in projects if d["id"]==pid))
            if st.button(t("Open saved project","เปิดโครงการ")):
                try:
                    v,b=cloud.open(chosen);st.session_state.review=v;st.session_state.cloud_files=b;st.session_state.upload_generation=st.session_state.get("upload_generation",0)+1;st.session_state.project_name=v["project"];st.session_state.pop("cloud_save_error",None);st.rerun()
                except Exception: st.error(t("Cannot open this project.","ไม่สามารถเปิดโครงการนี้ได้"))
    project=st.text_input(t("Project name","ชื่อโครงการ"),value=state["project"],key="project_name")
    if state["project"]!=project:
        state["project"]=project
        persist()
    for kind,le,lt in [("Structural","Structural PDF(s)","แบบโครงสร้าง PDF"),("Architectural","Architectural PDF (optional)","แบบสถาปัตยกรรม PDF (ถ้ามี)"),("Supporting","Calculations / geotechnical / MEP PDFs (optional)","รายการคำนวณ / รายงานดิน / แบบ MEP (ถ้ามี)")]:
        for f in st.file_uploader(t(le,lt),type=["pdf"],accept_multiple_files=True,key="upload_"+kind+str(st.session_state.get("upload_generation",0))):
            files.append((f.name,kind,f.getvalue()))
    for f in st.file_uploader(t("Structural IFC model(s) — optional alongside PDFs","โมเดลโครงสร้าง IFC (อัปโหลดร่วมกับ PDF ได้)"),type=["ifc"],accept_multiple_files=True,key="upload_ifc"+str(st.session_state.get("upload_generation",0))):
        files.append((f.name,"Structural",f.getvalue()))
    st.caption(t("At least one structural PDF or IFC is required. IFC is used for geometric column screening; PDF drawings are still needed for detailing and drawing completeness.","ต้องมี PDF โครงสร้างหรือ IFC อย่างน้อยหนึ่งไฟล์ ใช้ IFC ตรวจเรขาคณิตเสา ส่วนรายละเอียดและความครบถ้วนของแบบยังต้องใช้ PDF"))
    uploaded_files=files[:]
    if not files and state.get("cloud_id") and st.session_state.get("cloud_files"):
        files=st.session_state.cloud_files
        st.caption(t("Using saved cloud files.","กำลังใช้ PDF ที่บันทึกบนคลาวด์"))
    try: active_manifest=manifest(files)
    except Exception as e:
        st.error(t("A PDF or IFC is invalid or unreadable. Check the files.","ไฟล์ PDF อ่านไม่ได้หรือมีรหัสผ่าน กรุณาตรวจสอบ"));active_manifest=[]
    if active_manifest:
        st.dataframe(pd.DataFrame(active_manifest)[["id","name","type","pages"]],hide_index=True,use_container_width=True)
    matching=bool(active_manifest) and active_manifest==state["manifest"]
    if st.button(t("Start new review with these files","เริ่มตรวจชุดแบบนี้"),type="primary",disabled=not uploaded_files or not any(d["type"]=="Structural" for d in active_manifest)):
        st.session_state.review=init()
        st.session_state.review.update(project=project,manifest=active_manifest)
        st.session_state.pop("cloud_files",None)
        st.session_state.pop("cloud_save_error",None)
        st.rerun()
    if cloud and matching and not state.get("cloud_id"):
        st.caption(t("Saving sends the current documents and review to your organization's private cloud bucket. Only your authorized Google account can reopen the project in the app.","การบันทึกจะส่ง PDF และผลตรวจไปยังพื้นที่คลาวด์ส่วนตัวขององค์กร บัญชี Google ของคุณเท่านั้นที่เปิดโครงการผ่านแอปได้"))
        if st.button(t("Save project to cloud","บันทึกโครงการบนคลาวด์")):
            try:
                saved=cloud.create(state,files);state.update(saved);st.session_state.cloud_files=files;st.session_state.pop("cloud_projects",None);st.rerun()
            except Exception: st.error(t("Cloud save failed. Check bucket credentials or storage capacity.","บันทึกคลาวด์ไม่สำเร็จ ตรวจสิทธิ์หรือพื้นที่จัดเก็บ"))

    st.caption(t("Resume from a locally saved checkpoint: upload the same documents and restore the JSON. Cloud storage is optional; local checkpoint is also available.","เริ่มต่อจากไฟล์บันทึก: อัปโหลด PDF เดิมและกู้คืน JSON สามารถบันทึกคลาวด์หรือใช้ JSON ได้"))
    chk=st.file_uploader(t("Restore review checkpoint","กู้คืนไฟล์ตรวจแบบ"),type=["json"],key="restore")
    if chk and st.button(t("Restore","กู้คืน")):
        try:
            v=json.loads(chk.getvalue())
            if v.get("owner")!=email or v.get("version")!="1.0" or v.get("manifest")!=active_manifest: raise ValueError()
            v.setdefault("ifc_answers",{})
            if not all(k in v for k in init()) or not isinstance(v["scans"],list) or not isinstance(v["findings"],list) or not isinstance(v["answers"],dict): raise ValueError()
            valid_ids={d["id"]+f":P{i+1}" for d in active_manifest for i in range(d["pages"])}
            if any(s.get("page_id") not in valid_ids for s in v["scans"]):raise ValueError()
            if any(f.get("rule_id") not in RULE_MAP for f in v["findings"]):raise ValueError()
            # Local checkpoint is user-editable; restored results never represent signed approval.
            v.pop("cloud_id",None);v.pop("cloud_etag",None);v.pop("cloud_updated_at",None)
            st.session_state.review=v
            st.rerun()
        except Exception:
            st.error(t("Invalid checkpoint, wrong owner, or PDF mismatch.","ไฟล์บันทึกไม่ถูกต้อง เจ้าของไม่ตรง หรือ PDF ไม่ตรง"))
with tabs[1]:
    total=sum(d["pages"] for d in state["manifest"])
    scanned=len(state["scans"])
    st.subheader(t("Inspect drawings","ตรวจแบบ"))
    st.progress(scanned/max(1,total),text=f"{scanned}/{total} "+t("PDF pages / IFC models processed","หน้า PDF / โมเดล IFC ที่ตรวจแล้ว"))
    st.caption(t("Dense drawings: full page + four overlapping high-resolution crops. Each page uses one AI request. Category review uses extracted evidence.","แบบละเอียด: ภาพเต็มหน้า + ภาพย่อยซ้อนกัน 4 ภาพ แต่ละหน้าส่ง AI หนึ่งครั้ง จากนั้นตรวจแยกหมวด"))
    detail=st.checkbox(t("High-resolution crops (recommended)","ใช้ภาพย่อยความละเอียดสูง (แนะนำ)"),True)
    batch=st.selectbox(t("Pages per batch","จำนวนหน้าต่อรอบ"),[1,3,5,10,20],index=2)
    key=secret("OPENAI_API_KEY")
    if not key: st.warning(t("OpenAI API key is not configured.","ยังไม่ได้ตั้งค่า OpenAI API key"))
    if not matching and state["manifest"]: st.warning(t("Uploaded PDFs differ from the active review. Re-upload the original set.","PDF ไม่ตรงกับชุดตรวจปัจจุบัน กรุณาอัปโหลดชุดเดิม"))
    if state["language"]!=lang: st.caption(t("AI output language was set when review started; interface language can change independently.","ภาษาผลตรวจ AI กำหนดตอนเริ่มตรวจ ภาษาเมนูเปลี่ยนได้"))
    if state["findings"] and scanned<total: st.warning(t("Review results will be discarded if new pages are scanned. Download a checkpoint first.","ผลตรวจเดิมจะถูกล้างเมื่อสแกนหน้าเพิ่ม ควรบันทึกก่อน"))
    done={s["page_id"] for s in state["scans"]}
    ifc_pending=[(i,d) for i,d in enumerate(state["manifest"]) if is_ifc(d) and f'{d["id"]}:P1' not in done]
    pdf_pending=any(not is_ifc(d) and any(f'{d["id"]}:P{p+1}' not in done for p in range(d["pages"])) for d in state["manifest"])
    if any(is_ifc(d) for d in state["manifest"]):
        st.subheader(t("IFC column clear-height check","ตรวจความสูงช่วงโล่งของเสา IFC"))
        st.caption(t("Local IFC geometry processing; no GPT call. L/(0.3b), b=min(B,D). ≤32: lower screen band; >32–34: review; >34: priority review. L is candidate geometric clear height, not confirmed effective length.","ประมวลผล IFC โดยไม่ใช้ GPT: L/(0.3b), b=min(B,D). ≤32 อยู่ในช่วงคัดกรอง; >32–34 ทบทวน; >34 ควรตรวจเป็นลำดับแรก L คือความสูงช่วงโล่งจากเรขาคณิต ไม่ใช่ความยาวประสิทธิผล"))
        if st.button(t("Analyze IFC / retry","วิเคราะห์ IFC / ลองใหม่"),type="primary",disabled=not matching or not ifc_pending):
            i,d=ifc_pending[0];pid=f'{d["id"]}:P1'
            try:
                with st.spinner(t("Processing IFC geometry…","กำลังประมวลผลเรขาคณิต IFC…")):
                    result=extract_ifc(d,files[i][2],state["language"])
                    state["scans"].append(result);state["errors"].pop(pid,None)
                    state["findings"]=[];state["reviewed_categories"]=[];state["answers"]={};state["category_errors"]={}
            except Exception as e:
                state["errors"][pid]=type(e).__name__
            persist();st.rerun()
        ir=ifc_rows(state)
        if ir:
            c=st.columns(4)
            c[0].metric(t("Columns","จำนวนเสา"),len(ir))
            c[1].metric(t("Above 34","เกิน 34"),sum(r["screen"]=="above_range" for r in ir))
            c[2].metric(t("32–34 review","ทบทวน 32–34"),sum(r["screen"]=="review_range" for r in ir))
            c[3].metric(t("Unconfirmed clear height","ช่วงโล่งไม่ยืนยัน"),sum(r["screen"]=="unknown" for r in ir))
            tbl=pd.DataFrame(ir)
            cols_show=["Document","member","storey","B_m","D_m","body_height_m","clear_height_m","body_ratio","ratio","screen","geometry_status","Engineer decision","guid"]
            st.dataframe(tbl.reindex(columns=cols_show),hide_index=True,use_container_width=True)
            q=[r for r in ir if r["screen"]!="within_lower_limit"]
            if q:
                st.caption(t("Select a flagged or unconfirmed column for engineer confirmation.","เลือกเสาที่ต้องทบทวนหรือข้อมูลไม่ยืนยัน"))
                choices={r["Document"]+"|"+r["guid"]:r for r in q}
                rid=st.selectbox(t("IFC column","เสา IFC"),list(choices),format_func=lambda k:choices[k]["member"]+" · "+choices[k]["storey"]+" · "+choices[k]["screen"])
                r=choices[rid]
                st.write(r["note"]);st.write({"GUID":r["guid"],"support GUIDs":r["support_guids"],"candidate vertical segments [bottom Z, top Z, L] m":r["clear_segments_m"]})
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
    if st.button(t("Scan next PDF pages / retry failed pages","สแกนหน้า PDF ถัดไป / ลองหน้าที่ผิดพลาดใหม่"),type="primary",disabled=not matching or not key or not pdf_pending):
        client=OpenAI(api_key=key,timeout=180,max_retries=1)
        done={s["page_id"] for s in state["scans"]}
        pending=[(d,p,files[i][2]) for i,d in enumerate(state["manifest"]) if not is_ifc(d) for p in range(d["pages"]) if f'{d["id"]}:P{p+1}' not in done][:batch]
        prog=st.progress(0)
        for j,(d,p,b) in enumerate(pending):
            pid=f'{d["id"]}:P{p+1}'
            prog.progress(j/max(1,len(pending)),text=pid)
            try:
                result=extract_page(client,model,d,p,b,state["language"],detail)
                state["scans"].append(result); state["errors"].pop(pid,None)
                # Do not mix findings from earlier incomplete evidence with updated evidence.
                state["findings"]=[];state["reviewed_categories"]=[];state["answers"]={};state["category_errors"]={}
            except Exception as e:
                state["errors"][pid]=type(e).__name__
            prog.progress((j+1)/max(1,len(pending)),text=pid)
            persist()
        st.rerun()
    if state["errors"]: st.warning(t("Failed pages remain unreviewed: ","หน้าที่ตรวจไม่สำเร็จ: ")+", ".join(state["errors"]))
    if state["scans"]:
        with st.expander(t("Page inventory / extracted observations","รายการหน้า / ข้อมูลที่อ่านได้")):
            for s in state["scans"]:
                st.markdown(f'**{s["page_id"]}** · {s["scan"].get("sheet","")} · {s["scan"].get("title","")}')
                st.write(s["scan"].get("summary",""))
                st.caption(str(s["scan"].get("unreadable",[])))
    st.divider()
    st.subheader(t("Review checklist and engineering judgment","ตรวจรายการและข้อสังเกตวิศวกรรม"))
    st.progress(len(state["reviewed_categories"])/len(CATEGORIES),text=f'{len(state["reviewed_categories"])}/{len(CATEGORIES)} '+t("categories","หมวด"))
    if not any(d["type"]=="Architectural" for d in state["manifest"]): st.warning(t("No architectural PDFs supplied. Coordination must remain unresolved.","ไม่มีแบบสถาปัตยกรรม ไม่สามารถยืนยันการประสานแบบได้"))
    if st.button(t("Review next category","ตรวจหมวดถัดไป"),disabled=not key or not matching or total==0 or scanned!=total or len(state["reviewed_categories"])==len(CATEGORIES)):
        category=next(c for c in CATEGORIES if c not in state["reviewed_categories"])
        try:
            with st.spinner(t("Analyzing ","กำลังตรวจ ")+category):
                result=review_category(OpenAI(api_key=key,timeout=300,max_retries=1),model,category,state["scans"],state["manifest"],state["language"])
                state["findings"].extend(result);state["reviewed_categories"].append(category);state["category_errors"].pop(category,None)
        except Exception as e: state["category_errors"][category]=type(e).__name__
        persist();st.rerun()
    if state["category_errors"]: st.warning(t("Category failed; retry: ","หมวดที่ตรวจไม่สำเร็จ: ")+str(state["category_errors"]))
    if total and scanned<total: st.caption(t("All pages must be scanned before category review.","ต้องสแกนทุกหน้าก่อนตรวจแต่ละหมวด"))
with tabs[2]:
    st.subheader(t("Engineer questions","คำถามสำหรับวิศวกร"))
    if not state["findings"]: st.info(t("Run AI inspection first.","กรุณาตรวจด้วย AI ก่อน"))
    labels={"supported":t("Preliminary support","มีหลักฐานเบื้องต้น"),"concern":t("Potential issue","ข้อสังเกตความเสี่ยง"),"needs_confirmation":t("Needs confirmation","ต้องยืนยัน"),"not_applicable":t("Potentially N/A","อาจไม่เกี่ยวข้อง")}
    decisions={"pending":t("Pending","รอดำเนินการ"),"confirmed":t("Confirmed by engineer","วิศวกรยืนยัน"),"issue":t("Issue / action required","พบปัญหา / ต้องแก้ไข"),"skipped":t("Skipped","ข้าม"),"not_applicable":t("Not applicable","ไม่เกี่ยวข้อง")}
    answer_count=sum(a.get("decision")!="pending" for a in state["answers"].values())
    st.caption(f'{answer_count}/{len(state["findings"])} '+t("engineer responses","คำตอบวิศวกร"))
    pending_only=st.checkbox(t("Show unanswered only","แสดงเฉพาะที่ยังไม่ตอบ"),True)
    category_filter=st.selectbox(t("Category","หมวด"),["All"]+CATEGORIES)
    ordered=sorted(state["findings"],key=lambda f:({"critical":0,"major":1,"minor":2,"info":3}[f["severity"]],f["status"]!="concern",f["rule_id"]))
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
                if matching and not any(is_ifc(d) and e["page_id"].startswith(d["id"]+":") for d in active_manifest) and st.button(t("View page","ดูหน้า")+f' {e["page_id"]}',key=f'view_{choice}_{e["page_id"]}_{f["evidence"].index(e)}'):
                    docid,pid=e["page_id"].split(":P")
                    i=next(i for i,d in enumerate(active_manifest) if d["id"]==docid)
                    _,imgs=page_images(files[i][2],int(pid)-1,False);st.image(imgs[0][1])
        old=state["answers"].get(choice,{})
        with st.form("answer_"+choice):
            decision=st.radio(t("Your decision","ผลการพิจารณา"),list(decisions),format_func=decisions.get,index=list(decisions).index(old.get("decision","pending")))
            note=st.text_area(t("Answer / supporting calculation / action","คำตอบ / หลักฐานคำนวณ / การแก้ไข"),old.get("note",""))
            if st.form_submit_button(t("Save and continue","บันทึกและดำเนินการต่อ"),type="primary"):
                if decision in {"confirmed","issue","not_applicable"} and not note.strip(): st.error(t("Add a supporting explanation.","กรุณาระบุคำอธิบายประกอบ"))
                else:
                    state["answers"][choice]={"decision":decision,"note":note.strip(),"reviewer":email,"at":datetime.datetime.now(datetime.timezone.utc).isoformat()};persist();st.rerun()
    elif state["findings"]: st.success(t("No questions match this filter.","ไม่มีคำถามตามตัวกรองนี้"))
with tabs[3]:
    st.subheader(t("Inspection report","รายงานผลตรวจ"))
    rows=report_rows(state)
    ifc_report=ifc_rows(state)
    unresolved=sum(r["Engineer decision"] in {"pending","skipped","issue"} for r in rows)
    cols=st.columns(3);cols[0].metric(t("Scanned pages","สแกนแล้ว"),f"{scanned}/{total}");cols[1].metric(t("Reviewed rules","กฎที่ตรวจ"),f"{len(rows)}/{len(RULES)}");cols[2].metric(t("Unresolved reviewed rules","กฎที่ยังไม่ปิด"),unresolved)
    st.warning(t("Preliminary QA report only; skipped/pending issues and unreviewed pages/rules remain unresolved. No final release is implied.","รายงานตรวจเบื้องต้นเท่านั้น รายการข้าม/รอยืนยัน และหน้า/กฎที่ยังไม่ตรวจยังคงค้างอยู่ ไม่ใช่การอนุมัติแบบ"))
    if rows: st.dataframe(pd.DataFrame(rows)[["ID","Category","AI status","Severity","Engineer decision","Observation","Question"]],hide_index=True,use_container_width=True)
    if state["manifest"]:
        st.download_button(t("Save review checkpoint (JSON)","บันทึกงานตรวจ (JSON)"),json.dumps(state,ensure_ascii=False,indent=2).encode(),"structural.review.json","application/json")
    if ifc_report: 
        st.subheader(t("IFC column screening results","ผลคัดกรองเสาจาก IFC"))
        st.dataframe(pd.DataFrame(ifc_report).reindex(columns=["member","storey","clear_height_m","B_m","D_m","ratio","screen","Engineer decision","Engineer note"]),hide_index=True,use_container_width=True)
    if rows or ifc_report:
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

        for r in rows:
            ws.append([("'"+str(x)) if str(x).startswith(("=","+","-","@")) else x for x in r.values()])
        ws.freeze_panes="A2";ws.auto_filter.ref=ws.dimensions
        for c in ws[1]:c.font=Font(bold=True)
        for col,width in zip("ABCDEFGHIJK",[12,24,65,35,24,14,65,65,65,24,65]):ws.column_dimensions[col].width=width
        for row in ws.iter_rows(min_row=2):
            for c in row:c.alignment=Alignment(wrap_text=True,vertical="top")
        meta=wb.create_sheet("Coverage");meta.append(["Project",state["project"]]);meta.append(["Reviewer",email]);meta.append(["Scanned pages",f"{scanned}/{total}"]);meta.append(["Reviewed rules",f"{len(rows)}/{len(RULES)}"]);meta.append(["Disclaimer","Preliminary QA only; not approval"]);meta.append(["Document ID","File","Type","Pages"])
        for d in state["manifest"]:meta.append([d["id"],d["name"],d["type"],d["pages"]])
        meta.append(["Pending categories",", ".join(c for c in CATEGORIES if c not in state["reviewed_categories"])])
        meta.append(["Failed pages",", ".join(state["errors"])])
        buf=io.BytesIO();wb.save(buf)
        doc=Document();doc.add_heading("STRUCTURAL CHECK SUPERVISOR™",0);doc.add_paragraph(f"{state['project']} | {email}")
        doc.add_paragraph(f"Preliminary QA only – scanned pages {scanned}/{total}; reviewed rules {len(rows)}/{len(RULES)}; unresolved reviewed rules {unresolved}. Not design approval.")
        doc.add_paragraph("Pending categories: "+", ".join(c for c in CATEGORIES if c not in state["reviewed_categories"]))
        for d in state["manifest"]:doc.add_paragraph(f'{d["id"]}: {d["name"]} ({d["type"]}, {d["pages"]} pages)')
        if ifc_report:
            doc.add_heading("IFC column geometric screening",1)
            doc.add_paragraph("L/(0.3b), b=min(B,D); 32–34 is an internal review band, not code approval. Candidate face-to-face clear height is not verified effective length.")
            table=doc.add_table(rows=1,cols=7)
            for c,label in zip(table.rows[0].cells,["Member","Storey","L clear m","b m","L/(0.3b)","Screen","Engineer"]):c.text=label
            for r in ifc_report:
                cells=table.add_row().cells
                vals=[r["member"],r["storey"],r["clear_height_m"],r["B_m"],r["ratio"],r["screen"],r["Engineer decision"]]
                for c,x in zip(cells,vals):c.text="" if x is None else str(x)
        for r in rows:
            doc.add_heading(f'{r["ID"]} · {r["Category"]} · {r["Severity"]}',2)
            for k in ["Rule","Source","AI status","Observation","Evidence","Question","Engineer decision","Engineer note"]:doc.add_paragraph(f"{k}: {r[k]}")
        out=io.BytesIO();doc.save(out)
        c1,c2=st.columns(2);c1.download_button(t("Download XLSX","ดาวน์โหลด XLSX"),buf.getvalue(),"structural_inspection.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");c2.download_button(t("Download DOCX","ดาวน์โหลด DOCX"),out.getvalue(),"structural_inspection.docx","application/vnd.openxmlformats-officedocument.wordprocessingml.document")
