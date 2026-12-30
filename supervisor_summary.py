"""Plain-language executive conclusions sourced from deterministic screens and AI findings."""
from collections import Counter

def conclusions(scanned,total,rows,models,pmm,pile,lang="English"):
    thai=lang=="Thai";out=[]
    def tr(en,th):return th if thai else en
    if scanned<total:out.append({"title":tr("Incomplete evidence","หลักฐานยังไม่ครบ"),"level":"warning","text":tr(f"{total-scanned} of {total} selected items have not been processed. Finish the analysis before relying on the review.",f"ยังไม่ได้ประมวลผล {total-scanned} จาก {total} รายการ กรุณาตรวจให้ครบก่อนใช้ผล")})
    for m in models:
        g=m.get("column_geometry") or {};rs=g.get("rows",[])
        if not rs:continue
        b=[r for r in rs if r["screen"]!="foundation_candidate"]
        high=[r for r in b if r.get("estimated_clear_ratio") is not None and r["estimated_clear_ratio"]>34]
        joint=[r for r in b if r["screen"]=="above_34"];unknown=[r for r in b if r["screen"]=="unknown"]
        clear_known=sum(r.get("estimated_clear_height_m") is not None for r in b)
        worst=max(high,key=lambda r:r["estimated_clear_ratio"]) if high else (max(joint,key=lambda r:r["joint_ratio"]) if joint else None)
        msg=tr(f"{len(joint)} of {len(b)} building-column candidates exceed 34 using joint length; {len(high)} exceed 34 even using estimated clear height ({clear_known}/{len(b)} estimates). {len(unknown)} have unknown geometry.",f"เสา {len(joint)}/{len(b)} ต้นเกิน 34 จากช่วงจุดต่อ และ {len(high)} ต้นยังเกิน 34 จากช่วงโล่งประมาณ (ประมาณได้ {clear_known}/{len(b)}); เรขาคณิตไม่ชัด {len(unknown)} ต้น")
        if worst:
            ratio=worst.get("estimated_clear_ratio");basis=tr("estimated clear","ช่วงโล่งประมาณ") if ratio is not None else tr("joint length","ช่วงจุดต่อ")
            if ratio is None:ratio=worst.get("joint_ratio")
            msg+=tr(f" Start with {worst['member']} / {worst['storey']} ({worst['section']}): {basis} index {ratio:.2f}. Verify actual bracing, clear height and second-order effects; consider a larger least dimension if the structural analysis requires it.",f" เริ่มตรวจ {worst['member']} / {worst['storey']} ({worst['section']}): ดัชนี {basis} {ratio:.2f} ตรวจการยึดรั้ง ช่วงโล่งจริง และผลอันดับสองก่อนพิจารณาเพิ่มมิติหน้าตัด")
        out.append({"title":tr("Column slenderness","ความชะลูดเสา"),"level":"warning" if joint or unknown else "info","text":msg})
    if pmm:
        rated=[r for r in pmm if r.get("ratio") is not None and r.get("screen")!="unknown"]
        over=[r for r in rated if r["ratio"]>1];target=[r for r in rated if .7<r["ratio"]<=1];unknown=len(pmm)-len(rated)
        msg=tr(f"{len(over)} reported governing rows exceed 1.00; {len(target)} exceed the 0.70 internal target through 1.00; {unknown} unknown. Review overloaded reported members first.",f"ค่า PMM ควบคุม {len(over)} แถวเกิน 1.00; {len(target)} แถวเกินเป้าหมาย 0.70 ถึง 1.00; ไม่ทราบ {unknown} แถว ตรวจรายการเกิน 1.00 ก่อน")
        if rated:
            w=max(rated,key=lambda r:r["ratio"]);msg+=tr(f" Highest reported ratio {w['ratio']:.3f}: {w['member']} / {w['storey']} ({w['Document']} {w['sheet']} {w['cell']}). Verify design combination and reinforcement.",f" ค่าสูงสุด {w['ratio']:.3f}: {w['member']} / {w['storey']} ({w['Document']} {w['sheet']} {w['cell']}) ตรวจชุดน้ำหนักและเหล็กเสริม")
        out.append({"title":tr("Column PMM","PMM เสา"),"level":"warning" if over or target or unknown else "info","text":msg})
    if pile is not None:
        from pile_check import pile_conclusion
        out.append({"title":tr("Pile service-load capacity","กำลังรับน้ำหนักใช้งานเสาเข็ม"),"level":"warning" if not pile["confirmed"] or pile["over_limit_piles"] or pile["covered"]<pile["expected"] or pile["unknown_checks"] or pile["uplift_checks"] or pile["excluded"] else "info","text":pile_conclusion(pile,lang)})
        for w in pile.get("combo_warnings",[]):out.append({"title":tr("Load combination investigation","ตรวจสอบนิยามชุดน้ำหนัก"),"level":"warning","text":w})
    priorities=[r for r in rows if r["AI status"] in {"concern","needs_confirmation"} and r.get("Engineer decision") not in {"confirmed","not_applicable"}]
    priorities.sort(key=lambda r:({"critical":0,"major":1,"minor":2,"info":3}.get(r["Severity"],4),r["AI status"]!="concern"))
    for r in priorities[:3]:
        out.append({"title":tr("AI review: ","ผลตรวจ AI: ")+str(r["Category"])+" · "+str(r["ID"]),"level":"warning" if r["Severity"] in {"critical","major"} else "info","text":str(r["Observation"])+"\n"+tr("Action / question: ","การดำเนินการ / คำถาม: ")+str(r["Question"])})
    if rows:
        c=Counter(r["AI status"] for r in rows)
        out.append({"title":tr("AI checklist coverage","รายการตรวจ AI"),"level":"info","text":tr(f"{len(rows)} rules reviewed: {c['concern']} concerns, {c['needs_confirmation']} need confirmation. Open Questions for the remaining items and evidence; supported rules are not engineering approval.",f"ตรวจแล้ว {len(rows)} กฎ: ข้อกังวล {c['concern']} รายการ ต้องยืนยัน {c['needs_confirmation']} รายการ ดูหลักฐานและรายการที่เหลือในแท็บคำถาม ไม่ใช่การอนุมัติแบบ")})
    return out
