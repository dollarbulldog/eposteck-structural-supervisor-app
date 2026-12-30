"""Review uploaded pile reaction tables. Does not solve ETABS or evaluate Excel formulas."""
import io, math, re
from collections import defaultdict, Counter
import shlex
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

def num(v):
    try:
        if isinstance(v,bool):return None
        x=float(v)
        return x if math.isfinite(x) else None
    except (TypeError,ValueError):return None

def ident(v):
    if v is None:return ""
    if isinstance(v,float) and v.is_integer():return str(int(v))
    return str(v).strip()

def norm(v):return re.sub(r"[^a-z0-9]","",ident(v).lower())

def size_hint(sheet):
    # Legacy ALPS grouped sheet labels; hinted size is not proof of pile identity.
    m=re.fullmatch(r"(?:pilelayout|pille)\s*(\d{2})\s*",sheet.strip(),re.I)
    if m:return int(m[1])/100
    m=re.search(r"\bpiles?\s*(?:ø|dia\.?\s*)?(\d+(?:\.\d+)?)\s*(mm|cm|m)\b",sheet,re.I)
    return float(m[1])*{"mm":.001,"cm":.01,"m":1}[m[2].lower()] if m else None

def blocks(row):
    n=[norm(x) for x in row]; starts=[i for i,x in enumerate(n) if x in {"story","storey","level"}]
    result=[]
    for j,start in enumerate(starts):
        end=starts[j+1] if j+1<len(starts) else len(n);h=n[start:end]
        def find(names):return next((start+i for i,v in enumerate(h) if v in names),None)
        pt=find({"point","joint","label","pointlabel","jointlabel","uniquename"})
        combo=find({"load","outputcase","loadcase","loadcombination","combo","case","combination"})
        f=find({"fz","f3","verticalreaction","verticalforce","verticalreactionkn","fzkn"})
        cap=find({"safeload","allowableload","allowable","allowablecapacity","allowableloadkn","qa","qall","qallowable"})
        step=find({"steptype"});stepno=find({"stepnum","stepnumber","step"})
        if pt is not None and combo is not None and f is not None:
            result.append((start,pt,combo,f,cap,step,stepno,find({"sr","ratio","utilization","dcr"}),row[f]))
    return result

def parse_pile_workbook(data,name):
    if not name.lower().endswith(".xlsx"):
        # Legacy xls: only cached explicit capacity fields are available.
        import pandas as pd
        w=pd.ExcelFile(io.BytesIO(data),engine="xlrd")
        sheets=[(s, w.parse(s,header=None).fillna("").values.tolist(),None) for s in w.sheet_names]
        return parse_sheets(sheets)
    values=load_workbook(io.BytesIO(data),read_only=True,data_only=True)
    formulas=load_workbook(io.BytesIO(data),read_only=True,data_only=False)
    try:return parse_sheets((s.title,s.iter_rows(values_only=True),formulas[s.title].iter_rows(values_only=True)) for s in values)
    finally:values.close();formulas.close()

def parse_sheets(sheets):
    out=[];warnings=[];seen={}
    for sheet,rows,formulas in sheets:
        active=[];hint=size_hint(sheet);n=0
        if formulas is None:paired=((r,()) for r in rows)
        else:paired=zip(rows,formulas)
        for i,(row,fr) in enumerate(paired,1):
            if i<=25:
                b=blocks(row)
                if b:active=b;continue
            if not active: 
                if i>=25:break
                continue
            for st,pt,co,f,cap,step,stepno,rat,head in active:
                def get(k):return row[k] if k is not None and k<len(row) else None
                story=ident(get(st));point=ident(get(pt));combo=ident(get(co));force=num(get(f))
                if not story or not point or not combo or force is None:continue
                # Reject repeated headers and units rows. Capacity only from a labelled column or exact simple formula.
                a=num(get(cap));basis=f"{get_column_letter(cap+1)}{i} labelled allowable/safe load" if a is not None and cap is not None else ""
                if a is None:
                    k=rat if rat is not None else f+1
                    formula=fr[k] if k<len(fr) else None
                    if isinstance(formula,str):
                        match=re.fullmatch(r"=\+?\s*\$?"+get_column_letter(f+1)+r"\$?"+str(i)+r"\s*/\s*([0-9]+(?:\.[0-9]+)?)\s*",formula,re.I)
                        if match:a=num(match[1]);basis=f"{get_column_letter(k+1)}{i}: {formula}"
                if a is not None and a<=0:a=None;basis=""
                key=(sheet,story,point,combo,ident(get(step)),ident(get(stepno)),force,a,norm(head))
                source=f"{sheet}!{get_column_letter(f+1)}{i}"
                if key in seen:
                    seen[key]["sources"].append(source);continue
                r=dict(sheet=sheet,row=i,story=story,point=point,combo=combo,step=ident(get(step)),step_number=ident(get(stepno)),force_native=force,force_header=ident(head),allowable_native=a,capacity_source=basis,sheet_size_hint_m=hint,sources=[source])
                seen[key]=r;out.append(r);n+=1
            if len(out)>100000:raise ValueError("Pile reaction table exceeds 100,000 unique rows; split workbook.")
        if n and hint is not None:warnings.append(f"{sheet.strip()}: grouping size inferred from sheet label; verify pile type.")
    return {"rows":out,"warnings":warnings,"sheets":sorted({r["sheet"] for r in out})}

def candidate_map(model):
    result=defaultdict(list)
    for r in (model or {}).get("column_geometry",{}).get("rows",[]):
        if r.get("screen")=="foundation_candidate" and r.get("bottom_point") and r.get("lower_storey"):
            result[(r["lower_storey"].casefold(),str(r["bottom_point"]).casefold())].append(r)
    return result

def suggested_combos(rows,model=None):
    names=sorted({r["combo"] for r in rows})
    # Suggestions ONLY, never a certification. Explicitly exclude ULS/strength and incomplete component-only cases.
    return [n for n in names if re.fullmatch(r"WS\d+[A-Z]*|SLS|SERVICE(?:[_ -].*)?|ASD(?:[_ -].*)?",n,re.I)]

def combo_evidence(model,combos):
    if not model:return [],[]
    known={r["name"]:r["type"] for r in model.get("load_patterns",[])}
    defined=model.get("combinations",{})
    table=[];warnings=[];e_without=[]
    for name in combos:
        records=defined.get(name,[]);terms=[]
        for r in records:
            try:t=shlex.split(r["record"])
            except (ValueError,KeyError):continue
            if len(t)>=6 and t[2] in {"LOAD","COMBO"} and t[4]=="SF":terms.append((t[3],t[5],t[2]))
        description=" + ".join(f"{f} × {n}" for n,f,_ in terms) if terms else ("Individual load pattern" if name in known else "Not found in E2K")
        table.append({"combination":name,"definition":description})
        if not records and name not in known:warnings.append(f"{name}: no exact case/combination definition in selected E2K.")
        if re.fullmatch(r"WS\d+E",name,re.I) and terms and all(typ=="LOAD" and known.get(n) in {"DEAD","SUPERDEAD","LIVE"} for n,f,typ in terms):e_without.append(name)
    if e_without:warnings.append(f"{len(e_without)} E-labelled service combinations contain only gravity loads in this E2K ({', '.join(e_without)}). Confirm whether earthquake terms are intended; this is not a code-compliance determination.")
    return table,warnings

def obvious_strength(name,model=None):
    if re.search(r"(?:^|[_ -])(?:ULS|STRENGTH)(?:$|[_ -])",name,re.I):return True
    for item in (model or {}).get("combinations",{}).get(name,[]):
        if re.search(r'DESIGN\s+"?STEELSTRENGTH',item.get("record",""),re.I):return True
    return False

def check_piles(rows,model=None,combos=None,unit="Unconfirmed",positive=True,confirmed=False,overrides=None):
    requested=list(dict.fromkeys(combos if combos is not None else suggested_combos(rows,model)))
    strength_excluded=[c for c in requested if obvious_strength(c,model)]
    combos=[c for c in requested if c not in strength_excluded]
    mp=candidate_map(model);has_model=bool(model);overrides=overrides or {}
    full=[];matched=set();excluded=Counter();source_keys=set()
    def key(r):return (r["story"].casefold(),r["point"].casefold())
    for r in rows:
        if r["combo"] not in combos:continue
        k=key(r);source_keys.add(k);cand=mp.get(k,[])
        section=cand[0].get("section") if len(cand)==1 else None
        label=cand[0].get("member") if len(cand)==1 else None
        b=cand[0].get("B_m") if len(cand)==1 else None
        d=cand[0].get("D_m") if len(cand)==1 else None
        hint=r.get("sheet_size_hint_m")
        if has_model and len(cand)!=1:
            match="unmatched_joint" if not cand else "ambiguous_joint"
        elif hint is not None and b and d and (abs(b-hint)>.005 or abs(d-hint)>.005):
            match="pile_type_mismatch"
        else:match="matched" if has_model else "workbook_only"
        if match=="matched":matched.add(k)
        if match not in {"matched","workbook_only"}:excluded[match]+=1
        group=section or r["sheet"]
        a=r["allowable_native"];basis=r["capacity_source"]
        override=overrides.get(group,{})
        # User entry fills missing explicit capacity only; never silently changes workbook allowable load.
        if a is None and num(override.get("allowable")) and override.get("source"):
            a=num(override["allowable"]);basis="Engineer input: "+override["source"]
        demand=r["force_native"]*(1 if positive else -1)
        ratio=demand/a if demand>=0 and a and a>0 else None
        status="excluded" if match not in {"matched","workbook_only"} else ("uplift" if demand<0 else "unknown_capacity" if ratio is None else "over_limit" if ratio>1 else "within_limit")
        full.append({**r,"member":label,"section":section,"mapping":match,"demand":demand,"allowable":a,"capacity_basis":basis,"ratio":ratio,"status":status,"confirmed_basis":bool(confirmed and unit!="Unconfirmed"),"force_unit":unit})
    # Do not double-count repeated blocks/sheets. Conflicting reported capacities at the same joint/combination must be verified.
    groups=defaultdict(list)
    for r in full:
        if r["status"]!="excluded":groups[(key(r),r["combo"])].append(r)
    checks=[]
    for (k,combo),rs in groups.items():
        caps={r["allowable"] for r in rs if r["allowable"] is not None}
        # Distinct force values are retained as separate reported steps/envelope cases; governing ratio and uplift are independent.
        maxrow=max(rs,key=lambda r:r["demand"]);minrow=min(rs,key=lambda r:r["demand"])
        if len(caps)>1:
            status="capacity_conflict";ratio=None
        elif not caps or any(r["allowable"] is None for r in rs):
            status="unknown_capacity";ratio=None
        else:
            allow=next(iter(caps));ratio=max(0,maxrow["demand"])/allow
            status="over_limit" if ratio>1 else "uplift" if minrow["demand"]<0 else "within_limit"
        checks.append({**maxrow,"status":status,"ratio":ratio,"min_demand":minrow["demand"],"uplift":minrow["demand"]<0,"sources":list(dict.fromkeys(x for r in rs for x in r["sources"]))})
    checks.sort(key=lambda r:(r["status"] not in {"over_limit","uplift","capacity_conflict","unknown_capacity"},-(r["ratio"] or 0),r["point"],r["combo"]))
    expected=set(mp) if has_model else source_keys
    by_combo=[]
    for combo in combos:
        rr=[r for r in checks if r["combo"]==combo];present={key(r) for r in rr};rat=[r for r in rr if r["ratio"] is not None]
        w=max(rat,key=lambda r:r["ratio"]) if rat else None
        by_combo.append(dict(combination=combo,covered=len(present),expected=len(expected),missing=len(expected-present),over_limit=sum(r["status"]=="over_limit" for r in rr),uplift=sum(r["uplift"] for r in rr),unknown=sum(r["status"] in {"capacity_conflict","unknown_capacity"} for r in rr),governing_point=w["point"] if w else None,max_demand=w["demand"] if w else None,allowable=w["allowable"] if w else None,max_ratio=w["ratio"] if w else None))
    # Per-pile governing compression, plus uplift even if a different combination governs.
    pp=defaultdict(list)
    for r in checks:pp[key(r)].append(r)
    per_pile=[]
    for k,rr in pp.items():
        rated=[r for r in rr if r["ratio"] is not None];w=max(rated,key=lambda r:r["ratio"]) if rated else rr[0]
        per_pile.append({**w,"combos_covered":len(rr),"combos_expected":len(combos),"uplift_any":any(r["uplift"] for r in rr),"unknown_count":sum(r["status"] in {"capacity_conflict","unknown_capacity"} for r in rr)})
    per_pile.sort(key=lambda r:(-(r["ratio"] or 0),r["point"]))
    definitions,combo_warnings=combo_evidence(model,combos)
    if strength_excluded:combo_warnings.append("Explicit strength combinations excluded from allowable-load check: "+", ".join(strength_excluded))
    return {"definitions":definitions,"combo_warnings":combo_warnings,"rows":full,"checks":checks,"per_pile":per_pile,"by_combo":by_combo,"expected":len(expected),"covered":len(pp),"matched":len(matched),"excluded":dict(excluded),"excluded_points":len({key(r) for r in full if r["status"]=="excluded"}),"missing_points":[f"{s} / {p}" for s,p in sorted(expected-set(pp))],"source_points":len(source_keys),"combos":combos,"unit":unit,"confirmed":bool(confirmed and unit!="Unconfirmed"),"has_model":has_model,"over_limit_piles":sum(any(r["status"]=="over_limit" for r in rr) for rr in pp.values()),"over_limit_checks":sum(r["status"]=="over_limit" for r in checks),"uplift_checks":sum(r["uplift"] for r in checks),"unknown_checks":sum(r["status"] in {"capacity_conflict","unknown_capacity"} for r in checks),"worst":next((r for r in per_pile if r["ratio"] is not None),None)}

def pile_conclusion(report,lang="English"):
    if not report or not report["combos"]:
        return "ยังไม่มีชุดน้ำหนักใช้งานที่เลือก กรุณาเลือกจากผลแรงปฏิกิริยา ETABS" if lang=="Thai" else "No service combinations selected. Select the applicable service cases from exported ETABS reaction results."
    r=report;w=r["worst"];n=r["over_limit_piles"];unit=r["unit"] if r["unit"]!="Unconfirmed" else ("หน่วยตามไฟล์" if lang=="Thai" else "reported force units")
    missing=sum(x["missing"] for x in r["by_combo"])
    if lang=="Thai":
        if not r["covered"]:return f"ไม่สามารถตรวจสอบกำลังรับน้ำหนักเสาเข็มของโมเดลได้: ไม่พบจุดที่ตรงกัน (0/{r['expected']}) กรุณายืนยันไฟล์แรงปฏิกิริยาและรุ่นโมเดล ไม่ใช่ผลผ่านการตรวจ."
        text=f"ตรวจได้ {r['covered']}/{r['expected']} จุด จาก {len(r['combos'])} ชุดน้ำหนักที่เลือก: {n} จุดเกินกำลังรับน้ำหนักที่ระบุ ({r['over_limit_checks']} กรณี), {r['uplift_checks']} กรณีแรงถอน และ {r['unknown_checks']} กรณีกำลังไม่ชัดเจน."
        if w:text+=f" กรณีควบคุม จุด {w['point']} / {w['combo']}: {w['demand']:.2f}/{w['allowable']:.2f} {unit} (D/C {w['ratio']:.3f})."
        text+=f" ขาดข้อมูล {missing} คู่จุด-ชุดน้ำหนัก; แยก {r['excluded_points']} จุดที่ไม่ตรงโมเดล/ประเภทเสาเข็ม. ตรวจสอบการกระจายแรง กำลังรับน้ำหนักจากรายงานดิน และแบบจำลองก่อนยอมรับ แรงปฏิกิริยาฐานไม่ใช่แรงที่หัวเสาเข็มเสมอ ต้องตรวจน้ำหนักเสาเข็มและตำแหน่งอ้างอิงกำลัง."
        if not r["confirmed"]:text+=" ผลเบื้องต้นเท่านั้น ยังไม่ยืนยันหน่วย ชุดน้ำหนัก และฐานกำลังรับน้ำหนัก."
        if not r["has_model"]:text+=" ไม่ได้เทียบกับโมเดล E2K."
    else:
        if not r["covered"]:return f"Cannot assess pile capacity against the selected model: 0/{r['expected']} joints match the selected service results. Confirm the reaction workbook and model revision; no capacity pass is established."
        text=f"Reviewed {r['covered']}/{r['expected']} pile joints across {len(r['combos'])} selected service combinations. {n} joints exceed the reported allowable load ({r['over_limit_checks']} joint/combination checks), {r['uplift_checks']} checks show uplift, and {r['unknown_checks']} checks have missing or conflicting capacity."
        if w:
            text+=f" Governing compression: joint {w['point']}"+(f" ({w['member']}, {w['section']})" if w.get("member") else "")+f", {w['combo']}: {w['demand']:.2f} / {w['allowable']:.2f} {unit} = {w['ratio']:.3f}."
            if w['ratio']>1:text+=f" Demand is {(w['ratio']-1)*100:.1f}% above allowable; investigate load distribution or confirmed pile capacity before acceptance."
        text+=f" Missing {missing} joint/combination checks; {r['excluded_points']} worksheet joints have at least one unmatched or mismatched record excluded from the model-linked comparison. Verify source model revision, service combination coverage, reaction sign and capacity basis. A base reaction is not automatically the pile-head load; account for pile self-weight and the geotechnical capacity reference location."
        if not r["confirmed"]:text+=" Provisional only: engineer has not confirmed units, service cases and allowable-load basis."
        if not r["has_model"]:text+=" Workbook-only check; ETABS pile identity has not been verified."
    return text
