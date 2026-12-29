"""Read reported column PMM utilization; no recalculation or design certification."""
import io, math, re
from collections import defaultdict
import pandas as pd

TARGET=0.70
def norm(x):return re.sub(r"[^a-z0-9]","",str(x).lower())
ALIASES={
    "ratio":{"pmmratio","pmmratiototal","pmmutilization","pmminteractionratio","pmmdcratio","pmmdc","pmmratiopercent","pmmratiopct"},
    "member":{"colline","column","columnlabel","label","member","memberlabel","uniquename","columnid","frame","framelabel"},
    "storey":{"story","storey","level","floor"},
    "section":{"secid","section","sectionname","designsection"},
    "combo":{"pmmcombo","pmmcombination","combo","loadcombo","controllingcombo","loadcombination"},
    "station":{"stnloc","station","stationlocation"},
    "status":{"status","designstatus"},
    "error":{"errmsg","errormsg","errormessage","error"},
    "warning":{"warnmsg","warningmsg","warningmessage","warning"},
}
def cell(x):
    if x is None or pd.isna(x):return ""
    return str(x).strip()
def parse_ratio(v,percent=False):
    if isinstance(v,bool) or not cell(v):return None
    s=cell(v)
    try:
        n=float(s[:-1].strip())/100 if s.endswith("%") else float(s)/(100 if percent else 1)
    except (TypeError,ValueError):return None
    return n if math.isfinite(n) and n>=0 else None
def band(r):
    if r is None:return "unknown"
    if r>1:return "above_1"
    if r>TARGET:return "above_target"
    return "within_target"
def header_map(row):
    result={}
    for k,aliases in ALIASES.items():
        found=[i for i,x in enumerate(row) if norm(x) in aliases]
        if len(found)==1: result[k]=found[0]
    return result
def has_message(v):
    return norm(v) not in {"","nomessage","none","ok","pass","passed","na","0","noerror","nowarning"}
def inspect_pmm(data,name):
    ext=name.lower().rsplit(".",1)[-1]
    if ext not in {"xlsx","xls"}:raise ValueError("Unsupported Excel format")
    rows=[];matched=[];skipped=[];warnings=[]
    with pd.ExcelFile(io.BytesIO(data),engine="openpyxl" if ext=="xlsx" else "xlrd") as book:
        for sheet in book.sheet_names:
            first=book.parse(sheet,header=None,nrows=30,dtype=object,keep_default_na=False)
            h=None;m={}
            for i,r in enumerate(first.itertuples(index=False,name=None)):
                candidate=header_map(r)
                if {"ratio","member"}<=candidate.keys():h=i;m=candidate;break
            if h is None:
                skipped.append(sheet);continue
            matched.append(sheet)
            raw=book.parse(sheet,header=None,dtype=object,keep_default_na=False)
            # Explicit percentage heading alone permits whole percentage values.
            heading=cell(raw.iloc[h,m["ratio"]])
            percent=norm(heading).endswith(("percent","pct"))
            for j in range(h+1,len(raw)):
                rr=raw.iloc[j]
                def get(k):return cell(rr.iloc[m[k]]) if k in m else ""
                member=get("member");story=get("storey");value=get("ratio")
                if not member and not value:continue
                if norm(member) in ALIASES["member"] and norm(value) in ALIASES["ratio"]:continue
                if not member and norm(value) in {"ratio","unit","percent",""}:continue
                # Unit rows in common ETABS exports have blank member and a percent or unit.
                if not member and value in {"%","-"}:continue
                ratio=parse_ratio(rr.iloc[m["ratio"]],percent)
                msg="; ".join(f"{k}: {get(k)}" for k in ("status","error","warning") if has_message(get(k)))
                status=band(ratio)
                if not member or (("storey" in m) and not story): status="unknown"
                rows.append({"sheet":sheet,"row":j+1,"member":member,"storey":story,"section":get("section"),"combo":get("combo"),"station":get("station"),"reported_ratio":value,"ratio":ratio,"screen":status,"design_message":msg,"cell":f"{_col(m['ratio']+1)}{j+1}"})
    if not matched:warnings.append("No table with explicit PMM ratio and column identifier headers detected. Export column PMM results from the analysis software.")
    if matched and not rows:warnings.append("Recognized PMM tables contain no usable result rows.")
    if any(r["screen"]=="unknown" for r in rows):warnings.append("Some result rows lack valid numeric PMM or member identity; verify source workbook and cached formulas.")
    return {"rows":rows,"matched_sheets":matched,"skipped_sheets":skipped,"warnings":warnings}
def _col(n):
    s=""
    while n:n,r=divmod(n-1,26);s=chr(65+r)+s
    return s
def governing_rows(rows):
    """Worst reported station/load case for exact storey/member within a workbook.
    Preserve unknown and design-message rows separately, never conceal them."""
    groups={};other=[]
    for r in rows:
        if r["screen"]=="unknown" or r["design_message"]:other.append(r)
        if r["screen"]=="unknown":continue
        key=(r["storey"],r["member"])
        if key not in groups or r["ratio"]>groups[key]["ratio"]:groups[key]=r
    # Source row identity is unique within workbook; no duplicate evidence rows.
    result={(r["sheet"],r["row"]):r for r in list(groups.values())+other}
    return sorted(result.values(),key=lambda r:(r["screen"]!="above_1",r["screen"]!="unknown",not bool(r["design_message"]),-(r["ratio"] if r["ratio"] is not None else -1),r["sheet"],r["row"]))
