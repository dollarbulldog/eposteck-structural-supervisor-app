"""Compact pile check UI: one source at a time, no automatic blending of projects."""
import streamlit as st
import pandas as pd
from pile_check import check_piles, candidate_map, suggested_combos, pile_conclusion, obvious_strength

def render_pile_setup(state,display_state,lang,busy,persist,generation):
    def t(en,th):return th if lang=="Thai" else en
    scans=display_state["scans"]
    sources=[s for s in scans if s["scan"].get("pile_rows")]
    models=[s for s in scans if "e2k" in s["scan"]]
    st.subheader(t("Pile service-load check","ตรวจน้ำหนักใช้งานเสาเข็ม"))
    if not sources:
        st.info(t("No recognized pile reaction workbook yet. Export ETABS Joint Reactions (Story, Point, Load/Output Case, FZ) into Excel and upload it with the model. An E2K file does not contain solved reactions.","ยังไม่พบตารางแรงปฏิกิริยาเสาเข็ม ส่งออก ETABS Joint Reactions (Story, Point, Load/Output Case, FZ) เป็น Excel และอัปโหลดพร้อมโมเดล E2K ไม่มีผลวิเคราะห์แรงปฏิกิริยา"))
        for s in scans:
            for w in s["scan"].get("pile_warnings",[]):st.caption(w)
        return None,None
    mid=None
    if len(models)==1:mid=models[0]["page_id"]
    elif len(models)>1:
        choices=[None]+[s["page_id"] for s in models]
        old=state.get("pile_model")
        mid=st.selectbox(t("ETABS model for matching","โมเดล ETABS สำหรับเทียบ"),choices,index=choices.index(old) if old in choices else 0,format_func=lambda x:next((s["scan"]["title"] for s in models if s["page_id"]==x),t("No model selected","ยังไม่เลือกโมเดล")),key=f"pile_model_{generation}",disabled=busy)
        if mid!=old:state["pile_model"]=mid;persist()
    model=next((s["scan"]["e2k"] for s in models if s["page_id"]==mid),None)
    if model and model.get("column_geometry",{}).get("point_mapping_version")!=1:
        st.warning(t("Reanalyze the saved E2K to extract pile joint IDs before comparing.","วิเคราะห์ E2K ใหม่เพื่อดึงหมายเลขจุดเสาเข็มก่อนเทียบ"))
        return None,None
    if not model:st.warning(t("Workbook-only screening: select the matching ETABS model if available. Workbook IDs are not independently verified.","ตรวจจากสมุดงานเท่านั้น ควรเลือกโมเดล ETABS ที่ตรงกัน ยังไม่ได้ยืนยันหมายเลขจุด"))
    mp=candidate_map(model)
    # Prefer workbook with highest exact model-joint overlap; source still explicitly displayed and selectable.
    scores={s["page_id"]:len({(r["story"].casefold(),r["point"].casefold()) for r in s["scan"]["pile_rows"]}&set(mp)) for s in sources}
    ids=[s["page_id"] for s in sources]
    default=max(ids,key=scores.get) if model else ids[0]
    old=state.get("pile_selection",default)
    if old not in ids:old=default
    pid=st.selectbox(t("Reaction workbook (do not mix projects)","ไฟล์แรงปฏิกิริยา (ไม่รวมต่างโครงการ)"),ids,index=ids.index(old),format_func=lambda p:next(s["scan"]["title"] for s in sources if s["page_id"]==p)+(f" · {scores[p]} "+t("matching joint IDs","จุดตรงกัน") if model else ""),key=f"pile_workbook_{generation}",disabled=busy)
    if pid!=state.get("pile_selection"):state["pile_selection"]=pid;persist()
    s=next(s for s in sources if s["page_id"]==pid);raw=s["scan"]["pile_rows"];name=s["scan"]["title"]
    if len(sources)>1 and model:
        for other in sources:
            op=other["page_id"]
            if op!=pid:st.caption(other["scan"]["title"]+f" — {scores[op]} "+t("joint IDs overlap; not included in this review.","จุดตรงกัน ไม่รวมในการตรวจนี้"))
    exported={r["combo"] for r in raw}
    model_names=set((model or {}).get("combinations",{}))
    all_combos=sorted(c for c in exported|model_names if not obvious_strength(c,model))
    unexported=suggested_combos([{"combo":c} for c in model_names-exported],model)
    if unexported:st.caption(t("Service-like model combinations not exported: ","ชุดใช้งานที่ยังไม่ได้ส่งออก: ")+", ".join(unexported))

    suggested=suggested_combos(raw,model)
    stored=state.get("pile_settings",{}).get(pid,{})
    # Changing model invalidates previous confirmation.
    if stored.get("model_id")!=mid:stored={}
    combos=[c for c in stored.get("combos",suggested) if c in all_combos]
    unit=stored.get("unit","Unconfirmed");positive=stored.get("positive",True);confirmed=stored.get("confirmed",False);overrides=stored.get("overrides",{})
    preview=check_piles(raw,model,combos,unit,positive,confirmed,overrides)
    with st.expander(t("Confirm service combinations, units and allowable loads","ยืนยันชุดน้ำหนักใช้งาน หน่วย และกำลังรับน้ำหนัก"),expanded=not preview["confirmed"]):
        st.caption(t("Suggested service names (WS/SLS/ASD) are provisional. Verify their factors and scope. Positive vertical reaction is assumed compression until confirmed; no unit conversion is made.","ชื่อชุดน้ำหนัก WS/SLS/ASD เป็นข้อเสนอเบื้องต้น ตรวจตัวคูณและขอบเขต สมมติแรงปฏิกิริยาบวกเป็นแรงอัดจนกว่าจะยืนยัน ไม่แปลงหน่วย"))
        with st.form(f"pile_assumptions_{generation}_{pid}_{mid}"):
            chosen=st.multiselect(t("Service cases / combinations to check","กรณี/ชุดน้ำหนักใช้งานที่ตรวจ"),all_combos,default=combos)
            units=["Unconfirmed","kN","tf","N","kip","lbf"]
            u=st.selectbox(t("Force and capacity unit (same for both)","หน่วยแรงและกำลัง (ตรงกันทั้งสอง)"),units,index=units.index(unit) if unit in units else 0)
            sign=st.radio(t("Reaction sign for compression","เครื่องหมายแรงอัด"),[True,False],index=0 if positive else 1,format_func=lambda v:t("Positive","บวก") if v else t("Negative","ลบ"),horizontal=True)
            st.caption(t("Enter missing allowable loads only. Existing workbook capacities, including literal Excel divisors, are retained.","กรอกเฉพาะกำลังรับน้ำหนักที่ขาด ค่าที่มีใน Excel และตัวหารคงที่จะไม่ถูกเปลี่ยน"))
            newover=dict(overrides)
            groups=sorted({r.get("section") or r["sheet"] for r in preview["rows"] if r["mapping"] in {"matched","workbook_only"} and r["allowable_native"] is None})
            for group in groups:
                oldcap=overrides.get(group,{})
                a=st.number_input(f"{group} · "+t("Allowable load","กำลังรับน้ำหนัก"),min_value=0.,value=float(oldcap.get("allowable",0)),step=1.)
                ref=st.text_input(f"{group} · "+t("Capacity source / report","ที่มากำลังรับน้ำหนัก"),value=oldcap.get("source",""))
                newover[group]={"allowable":a,"source":ref.strip()}
            verify=st.checkbox(t("I confirm workbook/model revision, pile identity/type, selected service cases, vertical reaction axis/sign, units, and comparable allowable-load basis.","ยืนยันไฟล์/รุ่นโมเดล ประเภทเสาเข็ม ชุดน้ำหนักใช้งาน แกน/เครื่องหมายแรง หน่วย และฐานกำลังรับน้ำหนักที่เปรียบเทียบได้"),value=confirmed)
            if st.form_submit_button(t("Save review assumptions","บันทึกสมมติฐาน"),disabled=busy):
                if verify and (u=="Unconfirmed" or not chosen):st.error(t("Choose service combinations and a force unit before confirming.","เลือกชุดน้ำหนักและหน่วยก่อนยืนยัน"))
                else:
                    state.setdefault("pile_settings",{})[pid]={"model_id":mid,"combos":chosen,"unit":u,"positive":sign,"confirmed":verify,"overrides":newover}
                    persist();st.rerun()
    for w in preview["combo_warnings"]:st.warning(w)
    for w in s["scan"].get("pile_warnings",[]):st.caption(w)
    render_pile_result(preview,lang,detail=True)
    return preview,name

def render_pile_result(r,lang,detail=False):
    def t(en,th):return th if lang=="Thai" else en
    if r is None:return
    cols=st.columns(3)
    cols[0].metric(t("Joints covered","จุดที่ตรวจได้"),f"{r['covered']}/{r['expected']}")
    cols[1].metric(t("Above allowable","เกินกำลังรับน้ำหนัก"),str(r["over_limit_piles"]) if r["covered"] else "—")
    cols[2].metric(t("Governing D/C","D/C ควบคุม"),f"{r['worst']['ratio']:.3f}" if r["worst"] else "—")
    st.write(pile_conclusion(r,lang))
    if not r["confirmed"]:st.caption(t("Provisional • confirmation required","ผลเบื้องต้น • ต้องยืนยัน"))
    exc=[p for p in r["per_pile"] if (p["ratio"] is not None and p["ratio"]>1) or p["uplift_any"] or p["unknown_count"] or p["combos_covered"]<p["combos_expected"]]
    if exc:
        st.write(t("Piles requiring attention","เสาเข็มที่ต้องทบทวน"))
        df=pd.DataFrame(exc).reindex(columns=["point","member","section","combo","demand","allowable","ratio","uplift_any","unknown_count"])
        st.dataframe(df.rename(columns={"point":t("Joint","จุด"),"member":t("Pile","เสาเข็ม"),"section":t("Section","หน้าตัด"),"combo":t("Governing case","ชุดควบคุม"),"demand":t("Service reaction","แรงใช้งาน"),"allowable":t("Allowable","กำลังรับ"),"ratio":"D/C","uplift_any":t("Uplift","แรงถอน"),"unknown_count":t("Unknown cases","กรณีไม่ชัด")}),hide_index=True,width="stretch",column_config={"D/C":st.column_config.NumberColumn(format="%.3f")})
    elif r["covered"]:
        st.info(t("No over-limit matched pile found in the selected cases. This does not establish full capacity or design approval.","ไม่พบเสาเข็มที่ตรงกันเกินกำลังในชุดที่เลือก ไม่ใช่การยืนยันกำลังทั้งหมดหรืออนุมัติแบบ"))
    if r["by_combo"]:
        st.write(t("Each service combination","แต่ละชุดน้ำหนักใช้งาน"))
        df=pd.DataFrame(r["by_combo"])
        st.dataframe(df[["combination","governing_point","max_demand","allowable","max_ratio","over_limit","uplift","missing","unknown"]].rename(columns={"combination":t("Case","ชุดน้ำหนัก"),"governing_point":t("Joint","จุด"),"max_demand":t("Reaction","แรงปฏิกิริยา"),"allowable":t("Allowable","กำลังรับ"),"max_ratio":"D/C","over_limit":t("Over","เกิน"),"uplift":t("Uplift","ถอน"),"missing":t("Missing","ขาด"),"unknown":t("Unknown","ไม่ชัด")}),hide_index=True,width="stretch",column_config={"D/C":st.column_config.NumberColumn(format="%.3f")})
    if detail:
        with st.expander(t("Matching discrepancies, combination definitions and full details","ข้อมูลไม่ตรง นิยามชุดน้ำหนัก และรายละเอียดทั้งหมด")):
            if r["missing_points"]:st.warning(t("Model joints with no matching selected records: ","จุดโมเดลที่ไม่มีผลตรงกัน: ")+", ".join(r["missing_points"][:100]))
            if r["excluded"]:
                st.write(r["excluded"])
                bad=[x for x in r["rows"] if x["status"]=="excluded"]
                if bad:
                    bad=sorted(bad,key=lambda x:-(x["ratio"] or 0))
                    st.dataframe(pd.DataFrame(bad).drop_duplicates(["story","point","sheet","mapping"])[["story","point","sheet","section","mapping","combo","demand","allowable","ratio"]],hide_index=True)
            if r["definitions"]:st.dataframe(pd.DataFrame(r["definitions"]),hide_index=True)
            if r["per_pile"]:st.dataframe(pd.DataFrame(r["per_pile"])[["point","member","section","combo","demand","allowable","ratio","status","combos_covered","combos_expected","capacity_basis","sources"]],hide_index=True)
            if r["checks"] and r["combos"]:
                case=st.selectbox(t("Inspect all piles in a combination","ดูเสาเข็มทั้งหมดตามชุดน้ำหนัก"),r["combos"],key="pile_combo_detail")
                case_rows=[x for x in r["checks"] if x["combo"]==case]
                if case_rows:
                    st.dataframe(pd.DataFrame(case_rows).reindex(columns=["point","member","section","demand","allowable","ratio","min_demand","status","sources"]),hide_index=True,width="stretch")
                else:st.info(t("No matched results for this case.","ไม่พบผลที่ตรงกันสำหรับชุดนี้"))

