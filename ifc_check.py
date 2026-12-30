"""IFC geometric column screening; no analysis model or effective-length inference."""
import math
import numpy as np

LOWER_LIMIT=32.0
UPPER_LIMIT=34.0
TOL=0.025 # m, geometric contact tolerance, not a design tolerance

def hull(points):
    p=sorted(set(tuple(map(float,v)) for v in np.round(points,7)))
    if len(p)<3:return np.asarray(p)
    def cross(o,a,b):return (a[0]-o[0])*(b[1]-o[1])-(a[1]-o[1])*(b[0]-o[0])
    lo=[];hi=[]
    for v in p:
        while len(lo)>=2 and cross(lo[-2],lo[-1],v)<=1e-10:lo.pop()
        lo.append(v)
    for v in reversed(p):
        while len(hi)>=2 and cross(hi[-2],hi[-1],v)<=1e-10:hi.pop()
        hi.append(v)
    return np.asarray(lo[:-1]+hi[:-1])
def rect_geometry(vertices):
    """Identify an approximately vertical, constant rectangular or round body.
    Use world-space geometry, so a column rotated in plan is handled correctly.
    Do not substitute the global bounding box for a rotated/irregular section.
    """
    v=np.asarray(vertices,float)
    if v.ndim!=2 or v.shape[1]!=3 or len(v)<6 or not np.isfinite(v).all():return None
    z0,z1=float(v[:,2].min()),float(v[:,2].max())
    if z1-z0<0.05:return None
    eps=min(.005,(z1-z0)/50)
    bottom=hull(v[v[:,2]<=z0+eps,:2]);top=hull(v[v[:,2]>=z1-eps,:2])
    if len(bottom)<3 or len(bottom)!=len(top):return None
    # Constant section: each corner at the base has matching top corner.
    if max(float(np.linalg.norm(top-p,axis=1).min()) for p in bottom)>.005:return None
    # Reject intermediate verts outside/inside the outline (openings, tapered or non-prismatic).
    h=hull(v[:,:2])
    if len(h)!=len(bottom) or max(float(np.linalg.norm(h-p,axis=1).min()) for p in bottom)>.005:return None
    interior=v[(v[:,2]>z0+eps)&(v[:,2]<z1-eps),:2]
    if len(interior):
        # Interior vertices should lie on the vertical perimeter, not a constricted section.
        edges=np.roll(h,-1,axis=0)-h
        delta=interior[:,None,:]-h[None,:,:]
        dist=np.abs(delta[:,:,0]*edges[None,:,1]-delta[:,:,1]*edges[None,:,0])/np.linalg.norm(edges,axis=1)
        if np.any(dist.min(axis=1)>.005):return None
    if len(h)==4:
        edges=np.roll(h,-1,axis=0)-h;lengths=np.linalg.norm(edges,axis=1)
        if min(lengths)<.01:return None
        unit=edges/lengths[:,None]
        if max(abs(float(np.dot(unit[i],unit[(i+1)%4]))) for i in range(4))>.02:return None
        if max(abs(lengths[0]-lengths[2]),abs(lengths[1]-lengths[3]))>.005:return None
        center=h.mean(axis=0);a=edges[0]*.24;b=edges[1]*.24
        samples=np.asarray([center,center+a+b,center+a-b,center-a+b,center-a-b])
        return dict(z0=z0,z1=z1,B=float(min(lengths)),D=float(max(lengths)),samples=samples,shape="rectangular")
    if len(h)>=12:
        center=h.mean(axis=0);rad=np.linalg.norm(h-center,axis=1)
        if rad.mean()<.01 or (rad.max()-rad.min())/rad.mean()>.025:return None
        # A regular rounded/circular convex profile must be truly close to a circle.
        area=abs(float(np.dot(h[:,0]-center[0],np.roll(h[:,1]-center[1],-1))-np.dot(h[:,1]-center[1],np.roll(h[:,0]-center[0],-1))))/2
        if area/(math.pi*rad.mean()**2)<.94:return None
        d=float(2*rad.min());r=d/4
        samples=np.asarray([center,center+[r,0],center-[r,0],center+[0,r],center-[0,r]])
        return dict(z0=z0,z1=z1,B=d,D=d,samples=samples,shape="round approximation")
    return None

def ray_intervals(vertices, faces, xy):
    """Vertical line intersection with a closed triangulated solid; even-odd pairs."""
    v=np.asarray(vertices,float);f=np.asarray(faces,int)
    if not len(f):return []
    tri=v[f]; a=tri[:,0];d=tri[:,1]-a;e=tri[:,2]-a
    det=d[:,0]*e[:,1]-d[:,1]*e[:,0]
    valid=np.abs(det)>1e-12
    if not valid.any():return []
    a=a[valid];d=d[valid];e=e[valid];det=det[valid]
    x=xy[0]-a[:,0];y=xy[1]-a[:,1]
    u=(x*e[:,1]-y*e[:,0])/det;w=(d[:,0]*y-d[:,1]*x)/det
    inside=(u>=-1e-8)&(w>=-1e-8)&(u+w<=1+1e-8)
    zs=sorted((a[:,2]+u*d[:,2]+w*e[:,2])[inside])
    z=[]
    for val in zs:
        if not z or abs(float(val)-z[-1])>1e-6:z.append(float(val))
    if len(z)%2:return []
    return [(z[i],z[i+1]) for i in range(0,len(z),2) if z[i+1]-z[i]>1e-5]

def detect_supports(col,supports):
    """Return candidate horizontal blocking intervals, not confirmed restraint."""
    z0,z1=col["z0"],col["z1"];samples=col["samples"];center=samples[0];raw=[]
    for s in supports:
        v=s["verts"];lo=s["lo"];hi=s["hi"]
        if hi[2]<z0-TOL or lo[2]>z1+TOL:continue
        if np.any(samples.min(axis=0)<lo[:2]-1e-6) or np.any(samples.max(axis=0)>hi[:2]+1e-6):continue
        if np.any(center<lo[:2]) or np.any(center>hi[:2]):continue
        all_rays=[ray_intervals(v,s["faces"],p) for p in samples]
        for a,b in all_rays[0]:
            matches=[]
            for ray in all_rays[1:]:
                hit=[(x,y) for x,y in ray if abs(x-a)<TOL and abs(y-b)<TOL]
                if not hit:break
                matches.append(hit[0])
            if len(matches)!=len(samples)-1:continue
            if b<z0-TOL or a>z1+TOL:continue
            # Use conservative inner bounds for the obstruction to avoid overstating reductions.
            a=max([a]+[x for x,y in matches]);b=min([b]+[y for x,y in matches])
            if b>a:raw.append((a,b,s["id"]))
    raw.sort()
    merged=[]
    for a,b,i in raw:
        if merged and a<=merged[-1][1]+1e-6:
            prev=merged[-1];merged[-1]=(prev[0],max(prev[1],b),prev[2]+[i])
        else:merged.append((a,b,[i]))
    return merged

def clear_intervals(col,intervals):
    z0,z1=col["z0"],col["z1"]
    bottom=any(a-TOL<=z0<=b+TOL for a,b,_ in intervals)
    top=any(a-TOL<=z1<=b+TOL for a,b,_ in intervals)
    cursor=z0;gaps=[]
    for a,b,_ in intervals:
        a=min(z1,max(z0,a));b=min(z1,max(z0,b))
        if a>cursor+1e-5:gaps.append((cursor,a))
        cursor=max(cursor,b)
    if z1>cursor+1e-5:gaps.append((cursor,z1))
    # Both end interfaces must be identified, otherwise keep entire modeled height provisional.
    candidate=max((b-a for a,b in gaps),default=None) if bottom and top else None
    if candidate is not None and candidate<=.01:candidate=None
    return candidate,gaps,bottom,top

def screening(L,b,lo=LOWER_LIMIT,hi=UPPER_LIMIT):
    if L is None or b is None or not(math.isfinite(L) and math.isfinite(b)) or L<=0 or b<=0:return None,"unknown"
    r=L/(.3*b)
    return round(r,3),"above_range" if r>hi+1e-9 else ("review_range" if r>lo+1e-9 else "within_lower_limit")

def compute_column(guid,name,storey,vertices,supports):
    col=rect_geometry(vertices)
    base={"guid":guid,"member":name,"storey":storey,"geometry_status":"unknown","support_screen":"geometry_unknown","bottom_support_found":None,"top_support_found":None,"body_height_m":None,"clear_height_m":None,"B_m":None,"D_m":None,"ratio":None,"body_ratio":None,"screen":"unknown","support_guids":[],"clear_segments_m":[],"note":"Missing, inclined, non-prismatic or irregular column geometry; verify manually."}
    if col is None:return base
    h=col["z1"]-col["z0"];b=col["B"]
    intervals=detect_supports(col,supports)
    clear,gaps,bot,top=clear_intervals(col,intervals)
    ratio,screen=screening(clear,b);body_ratio,body_screen=screening(h,b)
    base.update({"geometry_status":"candidate_clear" if clear else "body_only","shape":col["shape"],"bottom_z_m":round(col["z0"],4),"top_z_m":round(col["z1"],4),"B_m":round(b,4),"D_m":round(col["D"],4),"body_height_m":round(h,4),"clear_height_m":round(clear,4) if clear is not None else None,"ratio":ratio,"body_ratio":body_ratio,"body_height_screen":body_screen,"screen":screen if clear is not None else "unknown","support_guids":sorted(set(g for _,_,gg in intervals for g in gg)),"clear_segments_m":[[round(a,4),round(b,4),round(b-a,4)] for a,b in gaps] if clear is not None else [],"bottom_support_found":bot,"top_support_found":top,"support_screen":"both_candidate_faces" if bot and top else ("bottom_not_detected" if top else ("top_not_detected" if bot else "neither_detected")),"note":"Geometry-inferred clear segments; confirm actual lateral restraint, continuity and bracing." if clear is not None else "No reliable pair of end support faces. Modeled body-height ratio is provisional, not clear height."})
    return base

def inspect_ifc(data):
    import ifcopenshell
    import ifcopenshell.geom
    import ifcopenshell.util.element
    import re
    text=data.decode("utf-8-sig",errors="strict")
    legacy=bool(re.search(r"FILE_SCHEMA\s*\(\s*\(\s*'IFC2X2_FINAL'",text,re.I))
    if legacy:text=re.sub(r"(?i)(FILE_SCHEMA\s*\(\s*\(\s*')IFC2X2_FINAL(')",r"\g<1>IFC2X3\2",text,count=1)
    model=ifcopenshell.file.from_string(text)
    settings=ifcopenshell.geom.settings()
    settings.set("use-world-coords",True)
    settings.set("convert-back-units",False) # IfcOpenShell's default metre geometry
    cols=model.by_type("IfcColumn")
    if not cols:return {"schema":model.schema,"columns":[],"warnings":["No IfcColumn entities found."]}
    support_types=("IfcSlab","IfcBeam","IfcFooting")
    supports=[];missing_supports=0
    def mesh(e):
        shape=ifcopenshell.geom.create_shape(settings,e)
        v=np.asarray(shape.geometry.verts,dtype=float).reshape(-1,3)
        f=np.asarray(shape.geometry.faces,dtype=int).reshape(-1,3)
        if not len(v) or not len(f) or not np.isfinite(v).all():raise ValueError("Missing geometry")
        return v,f
    def idof(e):return str(getattr(e,"GlobalId",None) or e.id())
    for cls in support_types:
        for e in model.by_type(cls):
            try:
                v,f=mesh(e);supports.append({"id":idof(e),"verts":v,"faces":f,"lo":v.min(axis=0),"hi":v.max(axis=0)})
            except Exception:missing_supports+=1
    results=[]
    for e in cols:
        guid=idof(e);name=str(getattr(e,"Tag",None) or getattr(e,"Name",None) or guid)
        try:
            container=ifcopenshell.util.element.get_container(e);storey=str(getattr(container,"Name","") or "")
        except Exception:storey=""
        try:
            v,_=mesh(e);row=compute_column(guid,name,storey,v,supports)
        except Exception:
            row=compute_column(guid,name,storey,[],[])
        results.append(row)
    warnings=[]
    if legacy:
        warnings.append("Legacy IFC2X2_FINAL read using IFC2X3 compatibility interpretation; all geometry and face detections provisional. Re-export IFC2X3/IFC4 and confirm results before relying on them.")
        for row in results:
            row["legacy_compatibility"]=True
            row["note"]+=" Legacy schema interpretation: provisional."
            if row["screen"]=="within_lower_limit":row["screen"]="unknown"
    if missing_supports:warnings.append(f"{missing_supports} slab/beam/footing geometries could not be processed; clear-height estimates may be incomplete.")
    return {"schema":"IFC2X2_FINAL (compatibility read)" if legacy else model.schema,"columns":results,"warnings":warnings}
