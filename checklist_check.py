"""Read uploaded checklist reference rows without treating historical ticks as evidence."""
import io,re
import pandas as pd
def norm(v):return re.sub(r"[^a-z0-9]","",str(v).lower())
def value(v):return "" if pd.isna(v) else str(v).strip()
def inspect_checklist(data,name):
    result=[]
    with pd.ExcelFile(io.BytesIO(data),engine="openpyxl" if name.lower().endswith(".xlsx") else "xlrd") as book:
        for sheet in book.sheet_names:
            if "checklist" not in norm(sheet):continue
            raw=book.parse(sheet,header=None,dtype=object,keep_default_na=False)
            h=None;cols={}
            for i,r in enumerate(raw.head(30).itertuples(index=False,name=None)):
                c={norm(v):j for j,v in enumerate(r) if value(v)}
                if "checklistitem" in c:h=i;cols=c;break
            if h is None:continue
            for j in range(h+1,len(raw)):
                def get(k):return value(raw.iloc[j,cols[k]]) if k in cols else ""
                item=get("checklistitem")
                if not item:continue
                result.append({"sheet":sheet,"row":j+1,"kind":"checklist","item":get("item"),"section":get("section"),"rule":item,"reference_passed":get("passed"),"reference_nc":get("nc"),"reference_released":get("released")})
            for i,r in enumerate(raw.head(10).itertuples(index=False,name=None)):
                headers={norm(v):j for j,v in enumerate(r) if value(v)}
                flag_col=headers.get("hiddenmistakeredflag")
                if flag_col is None:continue
                cat_col=headers.get("category")
                for j in range(i+1,len(raw)):
                    flag=value(raw.iloc[j,flag_col])
                    if flag:
                        result.append({"sheet":sheet,"row":j+1,"kind":"red_flag","item":"","section":value(raw.iloc[j,cat_col]) if cat_col is not None else "Red flags","rule":flag,"reference_passed":"","reference_nc":"","reference_released":""})
                break
    return result

def material_screen(row,scans):
    """Narrow numerical comparison for explicit column/wall f'c requirements."""
    rule=row["rule"]
    m=re.search(r"f\s*c\s*['′]?\s*(>=|≥|>|<=|≤|<)\s*(\d+(?:\.\d+)?)\s*MPa",rule,re.I)
    if not m:return None
    targets=set()
    if re.search(r"\bcolumns?\b",rule,re.I):targets.add("COLUMN")
    if re.search(r"\b(?:shear\s+)?walls?\b",rule,re.I):targets.add("WALL")
    # Avoid interpreting compound or exception-heavy rules as literal universal limits.
    if not targets or re.search(r"\b(?:or|unless|except|if|pilecap|beam|slab)\b",rule,re.I):return None
    op,limit=m.group(1),float(m.group(2))
    def meets(x):
        return {">":x>limit,">=":x>=limit,"≥":x>=limit,"<":x<limit,"<=":x<=limit,"≤":x<=limit}[op]
    evidence=[];bad=[]
    for s in scans:
        for r in s["scan"].get("e2k",{}).get("assigned_materials",[]):
            if r["object_type"] not in targets or r["FC_MPa"] is None:continue
            location=f"Material lines {r['material_source_lines']}; assignment examples {r['example_assignments'][:2]}"
            quote=f"{r['count']} {r['object_type']} assignments use {r['material']}, f'c={r['FC_MPa']} MPa"
            evidence.append({"page_id":s["page_id"],"location":location,"quote":quote})
            if not meets(r["FC_MPa"]):bad.append(quote)
    if not bad:return None  # do not automatically pass even if recognized assignments meet a numeric target
    return {**row,"status":"concern","observation":"Explicit checklist comparison: "+ "; ".join(bad)+f"; reference requires f'c {op} {limit:g} MPa. Verify intended project criterion, section assignments and drawing specifications. No independent capacity calculation.","evidence":evidence,"method":"deterministic E2K material screen"}
