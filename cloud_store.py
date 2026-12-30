"""Private S3-compatible project storage (Cloudflare R2)."""
import hashlib, json, re, uuid
from datetime import datetime, timezone
from copy import deepcopy
from engine import manifest, fingerprint, validate_rules, is_ifc, is_excel, is_e2k

RULE_VERSION="1.0"
MAX_DOC_BYTES=200*1024*1024
def owner_prefix(email):
    return "structural-check/v1/users/"+hashlib.sha256(email.strip().lower().encode()).hexdigest()+"/"
def checked_id(value):
    if not isinstance(value,str) or not re.fullmatch(r"[0-9a-f]{32}",value): raise ValueError("Invalid project ID")
    return value
def doc_suffix(d):
    return ".e2k" if is_e2k(d) else ".ifc" if is_ifc(d) else ("."+d["format"] if is_excel(d) else ".pdf")
def doc_mime(d):
    return {"xlsx":"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet","xls":"application/vnd.ms-excel","ifc":"application/octet-stream","e2k":"text/plain"}.get(d.get("format"),"application/pdf")
class CloudStore:
    def __init__(self, config, email, client=None):
        self.owner=email.strip().lower()
        self.prefix=owner_prefix(self.owner)
        self.bucket=str(config["bucket"])
        if client is not None:
            self.client=client
            return
        from botocore.config import Config
        import boto3
        self.client=boto3.client("s3",endpoint_url=str(config["endpoint_url"]),aws_access_key_id=str(config["access_key_id"]),aws_secret_access_key=str(config["secret_access_key"]),region_name="auto",config=Config(signature_version="s3v4",retries={"max_attempts":3},connect_timeout=10,read_timeout=120))
    def _base(self, pid): return self.prefix+checked_id(pid)+"/"
    def _get(self,key,limit):
        obj=self.client.get_object(Bucket=self.bucket,Key=key)
        if int(obj.get("ContentLength",0))>limit: raise ValueError("Stored object exceeds limit")
        body=obj["Body"]
        try: data=body.read(limit+1)
        finally: body.close()
        if len(data)>limit: raise ValueError("Stored object exceeds limit")
        return data
    def _put(self,key,data,content_type,**kwargs):
        return self.client.put_object(Bucket=self.bucket,Key=key,Body=data,ContentType=content_type,**kwargs)
    def _read_record(self,pid):
        obj=json.loads(self._get(self._base(pid)+"review.json",64*1024*1024))
        if obj.get("owner")!=self.owner or obj.get("cloud_id")!=pid or obj.get("version")!=RULE_VERSION:
            raise ValueError("Invalid project or owner")
        return obj
    def get_rules(self):
        return validate_rules(json.loads(self._get("system/rules.json",2*1024*1024)))
    def install_rules(self,raw):
        validate_rules(raw)
        self._put("system/rules.json",json.dumps(raw,ensure_ascii=False).encode(),"application/json",IfNoneMatch="*")
    def get_guidance(self):
        key=self.prefix+"guidance.json"
        try:obj=self.client.get_object(Bucket=self.bucket,Key=key)
        except self.client.exceptions.NoSuchKey:return [],None
        body=obj["Body"]
        try:data=body.read(512*1024+1)
        finally:body.close()
        if len(data)>512*1024:raise ValueError("Guidance record too large")
        record=json.loads(data)
        if record.get("owner")!=self.owner or not isinstance(record.get("entries"),list):raise ValueError("Invalid guidance owner")
        return record["entries"],obj["ETag"]
    def _write_guidance(self,entries,etag):
        if len(entries)>100:raise ValueError("Maximum 100 saved guidance notes")
        kwargs={"IfMatch":etag} if etag else {"IfNoneMatch":"*"}
        data=json.dumps({"owner":self.owner,"entries":entries},ensure_ascii=False).encode()
        self._put(self.prefix+"guidance.json",data,"application/json",**kwargs)
    def add_guidance(self,rule_id,text):
        text=str(text).strip()
        if not re.fullmatch(r"R[0-9]{3,}",rule_id) or not text or len(text)>1600:raise ValueError("Invalid guidance")
        entries,etag=self.get_guidance()
        if any(e["rule_id"]==rule_id and e["text"]==text for e in entries):return
        entries.append({"id":uuid.uuid4().hex,"rule_id":rule_id,"text":text,"created":datetime.now(timezone.utc).isoformat()})
        self._write_guidance(entries,etag)
    def remove_guidance(self,guid):
        entries,etag=self.get_guidance()
        remaining=[e for e in entries if e["id"]!=guid]
        if len(remaining)!=len(entries):self._write_guidance(remaining,etag)
    def list(self):
        items=[]
        p=self.client.get_paginator("list_objects_v2")
        for page in p.paginate(Bucket=self.bucket,Prefix=self.prefix,Delimiter="/"):
            for folder in page.get("CommonPrefixes",[]):
                pid=folder["Prefix"].removeprefix(self.prefix).strip("/")
                # Failed or staged uploads lack a valid manifest; hide them.
                try:
                    data=self._read_record(pid)
                    items.append({"id":pid,"project":data.get("project") or "(Untitled)","updated":data.get("cloud_updated_at",""),"pages":sum(d["pages"] for d in data["manifest"]),"scanned":len(data["scans"])})
                except self.client.exceptions.NoSuchKey: continue
        return sorted(items,key=lambda x:x["updated"],reverse=True)
    def create(self,state,files):
        if state.get("owner")!=self.owner or manifest(files)!=state.get("manifest"): raise ValueError("Document mismatch")
        pid=uuid.uuid4().hex
        if any(len(b)>MAX_DOC_BYTES for _,_,b in files): raise ValueError("File exceeds maximum")
        for d,(_,_,b) in zip(state["manifest"],files):
            self._put(self._base(pid)+d["id"]+doc_suffix(d),b,doc_mime(d))
        result=deepcopy(state);result["cloud_id"]=pid
        return self.save(result)
    def append_architecture(self,state,files,additions):
        from engine import is_pdf, invalidate_review
        if state.get("owner")!=self.owner or manifest(files)!=state.get("manifest"):raise ValueError("Document mismatch")
        if not additions or any(k!="Architectural" or not n.lower().endswith(".pdf") or len(b)>MAX_DOC_BYTES for n,k,b in additions):raise ValueError("Invalid architectural attachment")
        result=deepcopy(state);new_manifest=manifest(files+additions)
        pid=checked_id(state.get("cloud_id"));attached=result.setdefault("cloud_attachments",{})
        for d,(_,_,b) in zip(new_manifest[len(files):],additions):
            name=d["id"]+"-"+d["sha256"]+".pdf"
            self._put(self._base(pid)+name,b,"application/pdf")
            attached[d["id"]]=name
        result["manifest"]=new_manifest
        invalidate_review(result,True)
        return self.save(result)
    def save(self,state):
        pid=checked_id(state.get("cloud_id"))
        if state.get("owner")!=self.owner: raise ValueError("Owner mismatch")
        result=deepcopy(state);result["cloud_updated_at"]=datetime.now(timezone.utc).isoformat()
        # Optimistic concurrency: never silently overwrite another browser's changes.
        key=self._base(pid)+"review.json"
        rev=result.pop("cloud_etag",None)
        # Cloudflare R2 supports conditional writes using If-Match/If-None-Match.
        kwargs={"IfMatch":rev} if rev else {"IfNoneMatch":"*"}
        response=self._put(key,json.dumps(result,ensure_ascii=False).encode(),"application/json",**kwargs)
        result["cloud_etag"]=response["ETag"]
        return result
    def open(self,pid):
        key=self._base(pid)+"review.json"
        obj=self.client.get_object(Bucket=self.bucket,Key=key)
        body=obj["Body"]
        try: raw=body.read(64*1024*1024+1)
        finally: body.close()
        if len(raw)>64*1024*1024: raise ValueError("Stored review exceeds limit")
        state=json.loads(raw)
        if state.get("owner")!=self.owner or state.get("cloud_id")!=pid or state.get("version")!=RULE_VERSION: raise ValueError("Invalid project owner")
        files=[]
        for d in state["manifest"]:
            if not re.fullmatch(r"D[0-9]{2,}",d["id"]):raise ValueError("Invalid document")
            name=state.get("cloud_attachments",{}).get(d["id"],d["id"]+doc_suffix(d))
            if name not in {d["id"]+doc_suffix(d),d["id"]+"-"+d["sha256"]+".pdf"}:raise ValueError("Invalid attachment path")
            b=self._get(self._base(pid)+name,MAX_DOC_BYTES)
            if fingerprint(b)!=d["sha256"]:raise ValueError("Stored document hash mismatch")
            files.append((d["name"],d["type"],b))
        if manifest(files)!=state["manifest"]:raise ValueError("Project manifest mismatch")
        state["cloud_etag"]=obj["ETag"]
        return state,files
