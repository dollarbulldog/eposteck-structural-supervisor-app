"""Evidence-only ETABS text-export parser, retaining exact source lines and native units."""
import shlex, math
from collections import Counter, defaultdict
FORCE={"KN":1000,"N":1,"MN":1e6,"KIP":4448.221615,"LB":4.448221615,"KGF":9.80665,"TONF":9806.65}
LENGTH={"M":1,"MM":.001,"CM":.01,"IN":.0254,"FT":.3048}
DOF={"UX","UY","UZ","RX","RY","RZ"}
def number(x):
    try:v=float(x);return v if math.isfinite(v) else None
    except (ValueError,TypeError):return None
def pairs(tokens):
    return {tokens[i].upper():tokens[i+1] for i in range(0,len(tokens)-1,2)}
def inspect_e2k(data):
    text=data.decode("utf-8-sig",errors="replace")
    records=defaultdict(list); warnings=[]
    for i,raw in enumerate(text.splitlines(),1):
        s=raw.strip()
        if not s or s.startswith("$"):continue
        try:tokens=shlex.split(s,posix=True,comments=False)
        except ValueError:continue
        if tokens:records[tokens[0].upper()].append((i,tokens[1:],s))
    if not records["PROGRAM"] and not records["UNITS"]:raise ValueError("No ETABS program/unit records found")
    program=records["PROGRAM"][0][1] if records["PROGRAM"] else []
    units=records["UNITS"][0][1] if records["UNITS"] else []
    force=units[0].upper() if units else "";length=units[1].upper() if len(units)>1 else ""
    factor=FORCE[force]/LENGTH[length]**2/1e6 if force in FORCE and length in LENGTH else None
    if factor is None:warnings.append("Unknown model units; material strengths remain in native units.")
    materials={}
    for i,t,s in records["MATERIAL"]:
        if not t:continue
        m=materials.setdefault(t[0],{"material":t[0],"source_lines":[],"records":[]})
        m["source_lines"].append(i);m["records"].append(s)
        p=pairs(t[1:])
        for k in ("DESIGNTYPE","TYPE","FC","FY","FU","FYS","E","W"):
            if k not in p:continue
            if k in {"TYPE","DESIGNTYPE"}:m[k]=p[k];continue
            v=number(p[k]);m[k+"_native"]=v
            if k in {"FC","FY","FU","FYS","E"}:m[k+"_MPa"]=v*factor if v is not None and factor is not None else None
    support_map={}
    for i,t,s in records["POINTASSIGN"]:
        if len(t)<2:continue
        p=pairs(t[2:])
        springs={k:number(v) if number(v) is not None else v for k,v in p.items() if k.startswith("SP") and k[2:] in DOF}
        if not springs and not any(k in p for k in ("RESTRAINT","RESTRAINTS","SPRING","SPRINGPROP","LINK")):continue
        r=support_map.setdefault((t[0],t[1]),{"point":t[0],"storey":t[1],"restrained_dof":"","spring":None,"link":None,"spring_components_native":{},"source_lines":[],"records":[]})
        fixed=(p.get("RESTRAINT") or p.get("RESTRAINTS") or "").upper().split()
        r["restrained_dof"]=" ".join(sorted(set(r["restrained_dof"].split())|set(fixed)))
        r["spring_components_native"].update(springs)
        r["spring"]=p.get("SPRING") or p.get("SPRINGPROP") or r["spring"]
        r["link"]=p.get("LINK") or r["link"]
        r["source_lines"].append(i);r["records"].append(s)
    assignments=list(support_map.values())
    for r in assignments:
        explicit=set(r["restrained_dof"].split())|{k[2:] for k in r["spring_components_native"]}
        r["unlisted_dof"]=" ".join(sorted(DOF-explicit))
        r["line"]=r["source_lines"][0];r["record"]=" | ".join(r["records"])
    line_types={t[0]:t[1].upper() for _,t,_ in records["LINE"] if len(t)>1}
    sections={}
    for kind in ("FRAMESECTION","SHELLPROP"):
        for i,t,s in records[kind]:
            if t:
                p=pairs(t[1:]);sections[t[0]]={"section":t[0],"material":p.get("MATERIAL"),"property_type":p.get("PROPTYPE"),"line":i,"record":s}
    material_assignments=defaultdict(list)
    for kind in ("LINEASSIGN","AREAASSIGN"):
        for i,t,s in records[kind]:
            if len(t)<2:continue
            p=pairs(t[2:]);sec=sections.get(p.get("SECTION"),{})
            typ=line_types.get(t[0],"UNKNOWN") if kind=="LINEASSIGN" else sec.get("property_type") or "UNKNOWN"
            if sec.get("material"):
                material_assignments[(typ,sec["material"])].append({"member":t[0],"storey":t[1],"section":p.get("SECTION"),"line":i,"section_line":sec["line"]})
    assigned_materials=[{"object_type":typ,"material":mat,"count":len(v),"FC_MPa":materials.get(mat,{}).get("FC_MPa"),"FY_MPa":materials.get(mat,{}).get("FY_MPa"),"example_assignments":v[:8],"material_source_lines":materials.get(mat,{}).get("source_lines",[])} for (typ,mat),v in material_assignments.items()]
    patterns=[]
    for kind in ("LOADCASE","LOADPATTERN"):
        for i,t,s in records[kind]:
            if not t:continue
            p=pairs(t[1:]);patterns.append({"name":t[0],"type":p.get("TYPE"),"selfweight":number(p.get("SELFWEIGHT")),"line":i,"record":s})
    loads=[]
    for kind in ("POINTLOAD","LINELOAD","AREALOAD"):
        for i,t,s in records[kind]:
            if len(t)<2:continue
            p=pairs(t[2:])
            loads.append({"kind":kind,"object":t[0],"storey":t[1],"case":p.get("LC") or p.get("LOAD"),"type":p.get("TYPE"),"direction":p.get("DIR"),"FVAL_native":number(p.get("FVAL")),"line":i,"record":s})
    grouped=defaultdict(list)
    for r in loads:grouped[(r["kind"],r["case"],r["type"],r["direction"])].append(r)
    load_groups=[]
    for (kind,case,typ,direction),rows in grouped.items():
        vals=[r["FVAL_native"] for r in rows if r["FVAL_native"] is not None]
        load_groups.append({"kind":kind,"case":case,"type":typ,"direction":direction,"count":len(rows),"min_FVAL_native":min(vals) if vals else None,"max_FVAL_native":max(vals) if vals else None,"example_lines":[r["line"] for r in rows[:5]]})
    restraint_groups=defaultdict(list)
    for r in assignments:restraint_groups[(r["storey"],r["restrained_dof"],r["spring"],r["link"],tuple(sorted(r["spring_components_native"].items())))].append(r)
    supports=[{"storey":k[0],"restrained_dof":k[1],"spring":k[2],"link":k[3],"spring_components_native":dict(k[4]),"count":len(v),"example_points":[r["point"] for r in v[:8]],"example_lines":[r["source_lines"] for r in v[:8]]} for k,v in restraint_groups.items()]
    combos=defaultdict(list)
    for i,t,s in records["COMBO"]:
        if t:combos[t[0]].append({"line":i,"record":s})
    if not assignments:warnings.append("No recognized explicit point support assignments found; restraint absence is not established.")
    if not patterns:warnings.append("No recognized static load pattern definitions found.")
    from e2k_columns import inspect_columns
    column_geometry=inspect_columns(records,LENGTH.get(length))
    return {"column_geometry":column_geometry,"program":" ".join(program),"units":units,"materials":list(materials.values()),"assigned_materials":assigned_materials,"load_patterns":patterns,"load_groups":load_groups,"loads":loads,"support_groups":supports,"supports":assignments,"combinations":dict(combos),"wind_seismic":[{"line":i,"record":s} for k in ("WIND","QUAKE","SEISMIC","RESPONSE","SPECTRUM") for i,t,s in records[k]],"record_counts":{k:len(v) for k,v in records.items() if v},"warnings":warnings}
