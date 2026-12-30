"""Deterministic column geometry from legacy ETABS story-based E2K records.
Geometry is not a stability or effective-length calculation.
"""
import math
from collections import Counter, defaultdict

def inspect_columns(records, factor):
    from e2k_check import number, pairs
    stories=[(t[0],pairs(t[1:]),i) for i,t,_ in records["STORY"] if t]
    names=[s[0] for s in stories]
    z={}
    for n,p,i in reversed(stories):
        e=number(p.get("ELEV")); h=number(p.get("HEIGHT")); j=names.index(n)
        if e is not None:z[n]=e
        elif h is not None and j+1<len(names) and names[j+1] in z:z[n]=z[names[j+1]]+h
    # Some files specify top elevation; propagate its story heights downward.
    for j,(n,p,i) in enumerate(stories[:-1]):
        h=number(p.get("HEIGHT"))
        if n in z and h is not None and names[j+1] not in z:z[names[j+1]]=z[n]-h
    points={t[0]:(number(t[1]),number(t[2])) for _,t,_ in records["POINT"] if len(t)==3}
    lines={t[0]:(t[1].upper(),t[2],t[3],number(t[4]),i) for i,t,_ in records["LINE"] if len(t)==5}
    sections={t[0]:(pairs(t[1:]),i) for i,t,_ in records["FRAMESECTION"] if t}
    shells={t[0]:(pairs(t[1:]),i) for i,t,_ in records["SHELLPROP"] if t}
    assignments={}
    for i,t,_ in records["LINEASSIGN"]:
        if len(t)>1:
            a=assignments.setdefault((t[0],t[1]),[{},[]]);a[0].update(pairs(t[2:]));a[1].append(i)
    # Story-based E2K: assigned story is upper end of column, integer offset locates lower end.
    def ends(member,story):
        line=lines.get(member)
        if not line or story not in names:return None
        typ,a,b,k,li=line
        if k is None or k<0 or k!=int(k):return None
        j=names.index(story)+int(k)
        if j>=len(names):return None
        return (a,story),(b,names[j])
    connections=defaultdict(list); horizontal=defaultdict(list)
    for (m,s),(p,src) in assignments.items():
        ep=ends(m,s)
        if not ep:continue
        typ=lines[m][0]
        for e in ep:connections[e].append((m,s,typ))
        if typ=="BEAM" and ep[0][1]==ep[1][1]:
            sec,sl=sections.get(p.get("SECTION"),({},None))
            d=number(sec.get("D")); ang=number(p.get("ANG","0")); cp=number(p.get("CARDINALPT"))
            if d and d>0 and factor and ang==0 and cp in (7,8,9) and not any("OFFSET" in key for key in p):
                for e in ep:horizontal[e].append((d*factor,"beam "+m+" (top insertion)",src[0],sl))
    areas={}
    for i,t,_ in records["AREA"]:
        if len(t)<4:continue
        n=number(t[2])
        if n is None or n!=int(n) or n<3:continue
        n=int(n)
        if len(t)!=3+2*n:continue
        offsets=[number(x) for x in t[3+n:]]
        if any(x is None or x<0 or x!=int(x) for x in offsets):continue
        areas[t[0]]=(t[1].upper(),t[3:3+n],offsets)
    floor_regions=defaultdict(list)
    for i,t,_ in records["AREAASSIGN"]:
        if len(t)<2 or t[0] not in areas or t[1] not in names:continue
        typ,pts,offsets=areas[t[0]]
        p=pairs(t[2:]);
        if not p.get("SECTION"):continue
        sec,sl=shells.get(p.get("SECTION"),({},None));d=number(sec.get("TB"))
        for pt,off in zip(pts,offsets):
            j=names.index(t[1])+int(off)
            if j<len(names):connections[(pt,names[j])].append((t[0],t[1],typ))
        if typ=="FLOOR" and all(x==0 for x in offsets):
            poly=[points.get(pt) for pt in pts]
            if all(x is not None and None not in x for x in poly):
                floor_regions[t[1]].append((poly,d,t[0],i,sl,not any("OFFSET" in key or "CARDINAL" in key for key in p)))
    def contains(poly,xy):
        # Boundary or interior, in native plan coordinates. Not analytical mesh connectivity.
        x,y=xy;inside=False
        for a,b in zip(poly,poly[1:]+poly[:1]):
            ax,ay=a;bx,by=b;dx=bx-ax;dy=by-ay
            if abs(dx*(y-ay)-dy*(x-ax))<=1e-8*max(1,math.hypot(dx,dy)) and min(ax,bx)-1e-8<=x<=max(ax,bx)+1e-8 and min(ay,by)-1e-8<=y<=max(ay,by)+1e-8:return True
            if (ay>y)!=(by>y) and x<(bx-ax)*(y-ay)/(by-ay)+ax:inside=not inside
        return inside
    def floor_faces(e):
        xy=points.get(e[0]); hits=[]
        if not xy or None in xy:return hits
        for poly,d,m,i,sl,valid in floor_regions[e[1]]:
            if contains(poly,xy):hits.append((d*factor if d and factor and valid else None,m,i,sl))
        return hits
    supports={}
    for i,t,_ in records["POINTASSIGN"]:
        if len(t)<2:continue
        p=pairs(t[2:]);found=any(k.startswith("SP") or k in {"RESTRAINT","RESTRAINTS","SPRING","SPRINGPROP","LINK"} for k in p)
        if found:supports.setdefault((t[0],t[1]),[]).append(i)
    rows=[]
    for (m,s),(p,src) in assignments.items():
        if m not in lines or lines[m][0]!="COLUMN":continue
        ep=ends(m,s);sec,sl=sections.get(p.get("SECTION"),({},None))
        shape=sec.get("SHAPE","").lower(); d=number(sec.get("D")); b=number(sec.get("B"))
        if shape in {"circle","circular"}:b=d
        if shape not in {"rectangular","rectangle","circle","circular"}:b=d=None
        if not factor or not b or not d or min(b,d)<=0:b=d=None
        else:b*=factor;d*=factor
        h=l=None;top=bottom=None;upper=[];lower=[];base_support=[];pile=False
        if ep:
            top,bottom=ep
            upper=[c for c in connections[top] if c[:2]!=(m,s)]
            lower=[c for c in connections[bottom] if c[:2]!=(m,s)]
            base_support=supports.get(bottom,[])
            pile=bool(base_support and bottom[1]==names[-1] and (any(x in s.upper() for x in ("CAP","PILE","FOUND")) or shape in {"circle","circular"}))
            xy1=points.get(top[0]);xy2=points.get(bottom[0])
            if factor and top[1] in z and bottom[1] in z and xy1 and xy2 and None not in (*xy1,*xy2):
                h=(z[top[1]]-z[bottom[1]])*factor
                if h>0:l=math.hypot(h,math.dist(xy1,xy2)*factor)
        ratio=l/(.3*min(b,d)) if l and b and d else None
        clear=None; clear_ratio=None; basis="Not established; joint length used for screening."
        faces=list(horizontal.get(top,[])) if top else []
        below_floors=floor_faces(bottom) if bottom else []
        above_floors=floor_faces(top) if top else []
        for depth,mf,fl,slf in above_floors:
            if depth and depth>0:faces.append((depth,"slab "+mf+" (assumed top alignment; plan overlap)",fl,slf))
        # For a vertical member use upper beam/slab underside, assuming lower story is the lower support face.
        if not pile and l and h and abs(l-h)<1e-7 and faces and (lower or base_support or below_floors):
            depth,why,fl,slabline=max(faces,key=lambda x:x[0])
            if h>depth:
                clear=h-depth;clear_ratio=clear/(.3*min(b,d)) if b and d else None
                basis=f"Estimated H minus {depth:.3f} m: {why}, E2K lines {fl}/{slabline}; lower story assumed at support top. Verify physical faces."
        screen=("unknown" if ratio is None else "above_34" if ratio>34 else "review_32_34" if ratio>32 else "at_or_below_32")
        if pile:screen="foundation_candidate"
        support_status="Bottom connection or restraint recorded; actual restraint not verified." if lower or base_support else "No shared lower joint connection/explicit restraint found; verify connectivity."
        rows.append(dict(member=m,storey=s,top_point=top[0] if top else None,bottom_point=bottom[0] if bottom else None,lower_storey=bottom[1] if bottom else None,section=p.get("SECTION"),B_m=round(b,4) if b else None,D_m=round(d,4) if d else None,joint_height_m=round(h,4) if h else None,joint_length_m=round(l,4) if l else None,joint_ratio=round(ratio,2) if ratio is not None else None,estimated_clear_height_m=round(clear,4) if clear else None,estimated_clear_ratio=round(clear_ratio,2) if clear_ratio is not None else None,screen=screen,clear_basis=basis,role="possible pile/foundation member — confirm" if pile else "building column candidate",support_status=support_status,upper_connections=[x[0] for x in upper],lower_connections=[x[0] for x in lower],bottom_support_lines=base_support,upper_floor_overlap=[x[1] for x in above_floors],lower_floor_overlap=[x[1] for x in below_floors],connectivity_line=lines[m][4],assignment_lines=src,section_line=sl))
    counts=Counter(r["screen"] for r in rows)
    ordered=sorted(rows,key=lambda r:(r["screen"]=="foundation_candidate",r["joint_ratio"] is None,-(r["joint_ratio"] or 0)))
    return {"point_mapping_version":1,"rows":ordered,"counts":dict(counts),"known_heights":sum(r["joint_height_m"] is not None for r in rows),"estimated_clear_heights":sum(r["estimated_clear_height_m"] is not None for r in rows),"stories":[{"storey":n,"elevation_m":round(z[n]*factor,4) if n in z and factor else None,"line":i} for n,p,i in stories]}

def column_conclusion(g,lang="English"):
    if not g:return "Reanalyze the ETABS file to calculate column geometry." if lang!="Thai" else "วิเคราะห์ไฟล์ ETABS ใหม่เพื่อคำนวณเรขาคณิตเสา"
    rows=g["rows"];c=g["counts"]; n=len(rows); known=g["known_heights"]; f=c.get("foundation_candidate",0); a=c.get("above_34",0); b=c.get("review_32_34",0); u=c.get("unknown",0); ok=c.get("at_or_below_32",0)
    worst=next((r for r in rows if r["screen"]=="above_34"),None)
    missing=sum(r["support_status"].startswith("No shared") for r in rows if r["screen"]!="foundation_candidate")
    if lang=="Thai":
        result=f"ETABS: คำนวณความสูงระหว่างจุดต่อได้ {known}/{n} ชิ้นส่วนโดยตรงจากโมเดล ไม่ใช้ AI ประมาณค่า พบ {a} เสาเกิน 34, {b} เสาอยู่ช่วง 32–34, {ok} เสาไม่เกิน 32 และ {u} เสาข้อมูลไม่พอ แยก {f} ชิ้นส่วนที่อาจเป็นเสาเข็ม/ฐานรากให้ยืนยันต่างหาก."
        if worst:result+=f" ควรตรวจ {worst['member']} ชั้น {worst['storey']} ก่อน: ช่วงจุดต่อ {worst['joint_length_m']} ม., L/(0.3b)={worst['joint_ratio']}."
        clear_high=sum(r["estimated_clear_ratio"] is not None and r["estimated_clear_ratio"]>34 for r in rows)
        result+=f" ประมาณช่วงโล่งได้ {g['estimated_clear_heights']} เสาตามสมมติฐานที่ระบุ; {clear_high} เสายังคงเกิน 34; {missing} เสาไม่พบหลักฐานการเชื่อมต่อด้านล่างโดยตรง ต้องตรวจการยึดรั้ง ความสูงช่วงโล่ง และผลอันดับสอง ไม่ใช่ผลอนุมัติแบบ."
    else:
        result=f"ETABS: calculated joint heights for {known}/{n} column-type assignments directly from the model, without AI estimation. Using the conservative joint length, {a} building-column candidates exceed 34, {b} are in the 32–34 review band, {ok} are at or below 32, and {u} have insufficient geometry. Separately verify {f} possible pile/foundation members; they are not included in the building-column bands."
        if worst:result+=f" Review {worst['member']} at {worst['storey']} first: joint length {worst['joint_length_m']:.3f} m, L/(0.3b)={worst['joint_ratio']:.2f}."
        clear_high=sum(r["estimated_clear_ratio"] is not None and r["estimated_clear_ratio"]>34 for r in rows)
        result+=f" Candidate clear heights estimated for {g['estimated_clear_heights']} building-column assignments under stated face assumptions; {clear_high} still exceed 34 using estimated clear height. {missing} building-column candidates have no directly shared lower joint connection or explicit restraint recorded; verify connectivity. Confirm physical clear height, lateral restraint and second-order effects before acceptance."
    return result
