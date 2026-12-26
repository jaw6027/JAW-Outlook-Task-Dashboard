"""Dashboard persistence, import review and source history."""
from contextlib import closing
from datetime import date,datetime,timedelta,timezone
from hashlib import sha256
from pathlib import Path
from uuid import uuid4
import json
import os
import re
import sqlite3

from importers import clean, excel_date, parse_msg, workbook_rows

def now():
    return datetime.now(timezone.utc).isoformat(timespec="seconds")

def encode(o):
    return json.dumps(o,ensure_ascii=False,sort_keys=True,separators=(",",":"))

def norm(value):
    return " ".join((value or "").casefold().split()).rstrip(":")

def walk(record):
    yield record
    for item in record.get("items",[]):
        yield from walk(item)

def fingerprint(record):
    def part(r):
        return {k:r.get(k) for k in ("kind","subject","body","from","due","start","completed","status","categories")} | {
            "items":[part(n) for n in r["items"]],
            "files":[[f["name"],f.get("digest"),f.get("unavailable",False)] for f in r["files"]],
        }
    return sha256(encode(part(record)).encode()).hexdigest()

def counts(record):
    if not record:
        return {"nested":0,"files":0,"unavailable":0}
    records=list(walk(record))
    return {"nested":len(records)-1,"files":sum(len(r["files"]) for r in records),
            "unavailable":sum(f.get("unavailable",False) for r in records for f in r["files"])}

def date_tag(value,folder):
    if not value or "sunday" not in folder.lower():
        return ""
    try:
        d=date.fromisoformat(value[:10])
    except ValueError:
        return ""
    if d.day<=7 and d.weekday()==6:
        return "Planning date"
    sunday=d-timedelta(days=1)
    if d.weekday()==0 and sunday.month==d.month and sunday.day<=7:
        return "Export marker"
    return ""

class Store:
    def __init__(self, path):
        self.root=Path(path)
        self.blobs=self.root/"attachments"
        self.blobs.mkdir(parents=True,exist_ok=True)
        self.db=self.root/"dashboard.sqlite3"
        with self.connect() as db:
            db.executescript("""
                CREATE TABLE IF NOT EXISTS meta (key TEXT PRIMARY KEY, value TEXT NOT NULL);
                CREATE TABLE IF NOT EXISTS tasks (id TEXT PRIMARY KEY, info TEXT NOT NULL, record TEXT, fingerprint TEXT, edits TEXT NOT NULL DEFAULT '{}');
                CREATE TABLE IF NOT EXISTS sources (digest TEXT PRIMARY KEY, filename TEXT NOT NULL, summary TEXT NOT NULL, applied TEXT);
                CREATE TABLE IF NOT EXISTS origins (task_id TEXT NOT NULL REFERENCES tasks(id), digest TEXT NOT NULL REFERENCES sources(digest), position INTEGER NOT NULL, PRIMARY KEY(digest,position));
                CREATE TABLE IF NOT EXISTS revisions (task_id TEXT NOT NULL REFERENCES tasks(id), version INTEGER NOT NULL, digest TEXT NOT NULL, saved TEXT NOT NULL, record TEXT NOT NULL, changes TEXT NOT NULL, PRIMARY KEY(task_id,version));
                CREATE TABLE IF NOT EXISTS staged (id TEXT PRIMARY KEY, digest TEXT NOT NULL, name TEXT NOT NULL, parent TEXT NOT NULL, applied TEXT);
                CREATE TABLE IF NOT EXISTS work (id TEXT PRIMARY KEY, spec TEXT NOT NULL);
                CREATE TABLE IF NOT EXISTS outlook_links (
                    task_id TEXT PRIMARY KEY REFERENCES tasks(id),
                    link TEXT NOT NULL
                );
            """)
    def connect(self):
        db=sqlite3.connect(self.db,timeout=20)
        db.row_factory=sqlite3.Row
        db.execute("PRAGMA foreign_keys=ON")
        return db

    @staticmethod
    def apply_meta(db, key, value):
        db.execute("INSERT INTO meta(key,value) VALUES(?,?) ON CONFLICT(key) DO UPDATE SET value=excluded.value",(key,encode(value)))

    def write_blob(self, name, raw, position):
        digest=sha256(raw).hexdigest()
        p=self.blob_path(digest)
        if not p.exists():
            p.parent.mkdir(parents=True,exist_ok=True)
            tmp=p.with_name(p.name+"."+uuid4().hex+".tmp")
            tmp.write_bytes(raw)
            os.replace(tmp,p)
        return {"name":clean(name)[:350],"digest":digest,"size":len(raw),"position":position}

    def blob_path(self, digest):
        if not re.fullmatch(r"[a-f0-9]{64}",digest):
            raise ValueError("Invalid attachment identifier.")
        return self.blobs/digest[:2]/digest

    def add_reference(self,path, label):
        p=Path(path)
        rec=self.write_blob(p.name,p.read_bytes(),0)
        rec["label"]=label
        with self.connect() as db:
            row=db.execute("SELECT value FROM meta WHERE key='references'").fetchone()
            refs=json.loads(row[0]) if row else []
            if not any(x["digest"]==rec["digest"] for x in refs):
                refs.append(rec)
            self.apply_meta(db,"references",refs)

    def seed_workbook(self,path):
        sheets=workbook_rows(path)
        required=("January Plan","Outlook Index","Export Coverage")
        if not all(k in sheets for k in required):
            raise ValueError("The workbook is missing a required source tab.")
        with self.connect() as db:
            if db.execute("SELECT 1 FROM meta WHERE key='workbook'").fetchone():
                raise ValueError("A baseline workbook already exists in this database.")
            def seg(sheet, start_col, marker):
                ready=False
                for _,row in sheets[sheet]:
                    if row.get(start_col)==marker:
                        ready=True
                        continue
                    if ready:
                        yield row
            outcomes=[]
            for row in seg("January Plan","B","ID"):
                if not row.get("B") or row.get("B")=="x":
                    break
                outcomes.append({"id":row["B"],"target":excel_date(row.get("C")),"date_type":row.get("D"),"title":row.get("E")})
            reviews=[]
            for row in seg("January Plan","B","Week"):
                if row.get("B")=="Actions and dependencies":
                    break
                if row.get("B"):
                    reviews.append({"window":row["B"],"focus":row.get("C"),"main":row.get("E"),"support":row.get("H")})
            actions=[]
            ready=False
            for _,row in sheets["January Plan"]:
                if row.get("D")=="January treatment":
                    ready=True
                    continue
                if ready and row.get("B"):
                    fields=("id","window","treatment","title","owner","gate","next_step","dependency","evidence","status")
                    actions.append(dict(zip(fields,[row.get(k,"") for k in "BCDEFGHIJK"])))
            coverage=[]
            evidence=[]
            for row in seg("Export Coverage","B","Batch"):
                if isinstance(row.get("B"),int):
                    coverage.append({"batch":row["B"],"filename":row.get("C"),"raw":row.get("D",0),"unique":row.get("E",0),"duplicates":row.get("F",0),"note":row.get("G","")})
                if row.get("B")=="Measure":
                    break
            for row in seg("Export Coverage","B","Measure"):
                if row.get("B"):
                    evidence.append({"measure":row["B"],"meaning":row.get("C",""),"count":row.get("D"),"evidence":row.get("G","")})
            total=0
            for row in seg("Outlook Index","B","Task ID"):
                if not row.get("B"):
                    continue
                d=excel_date(row.get("E"))
                label=row.get("D","")
                info={"id":row["B"],"batch":row.get("C"),"folder":"Sunday Folder","subject":label,
                      "date":d,"date_type":date_tag(d,"Sunday Folder"),
                      "plans":[s.strip() for s in str(row.get("F","")).split(",") if s.strip()],
                      "treatment":row.get("G",""),"next_step":row.get("H",""),
                      "indexed_nested":row.get("I",0) or 0,"indexed_files":row.get("J",0) or 0,
                      "repeat":row.get("K",""),"private":bool(re.match(r"private\b",label,re.I))}
                db.execute("INSERT INTO tasks(id,info) VALUES(?,?)",(info["id"],encode(info)))
                total+=1
            for key,value in {"workbook":Path(path).name,"outcomes":outcomes,"reviews":reviews,"actions":actions,
                              "coverage":coverage,"evidence":evidence,"baseline":total}.items():
                self.apply_meta(db,key,value)
        self.add_reference(path,"Planning workbook")
        return total

    @staticmethod
    def pull(row):
        return {"info":json.loads(row["info"]),"record":json.loads(row["record"]) if row["record"] else None,
                "hash":row["fingerprint"],"edits":json.loads(row["edits"])}

    @staticmethod
    def changes(old,new):
        if not old:
            return ["Outlook source attached"]
        changes=[]
        for prop,label in (("subject","Subject"),("body","Notes"),("due","Outlook date"),("status","Outlook completion status"),("start","Start date"),("completed","Completion date")):
            if old.get(prop)!=new.get(prop):
                changes.append(label)
        if old.get("categories",[])!=new.get("categories",[]):
            changes.append("Outlook categories")
        if [fingerprint(x) for x in old["items"]]!=[fingerprint(x) for x in new["items"]]:
            changes.append("Embedded Outlook items")
        if [(x.get("name"),x.get("digest")) for x in old["files"]]!=[(x.get("name"),x.get("digest")) for x in new["files"]]:
            changes.append("Attachments")
        return changes or ["Other source fields"]

    def identify(self,record,existing):
        """Exact source keys first, then corroborated subject and creation date."""
        def same(x,key):
            return record.get(key) and x["record"] and x["record"].get(key)==record[key]
        fp=fingerprint(record)
        repeats=[key for key,x in existing.items() if x["hash"]==fp]
        if len(repeats)==1:
            return "repeat",repeats[0],repeats
        for field in ("search_key","entry_key"):
            hits=[key for key,x in existing.items() if same(x,field)]
            if len(hits)==1:
                return "changed",hits[0],hits
            if hits:
                return "review",None,hits
        same_subject=[key for key,x in existing.items() if norm((x["record"] or x["info"]).get("subject"))==norm(record["subject"])]
        paired=[key for key in same_subject if same(existing[key],"created")]
        if len(paired)==1:
            return "changed",paired[0],paired
        if same_subject or repeats:
            return "review",None,list(dict.fromkeys(same_subject+repeats))
        return "new",None,[]

    def attach(self,db,task_id,old,record,digest):
        fp=fingerprint(record)
        if old is None:
            raise ValueError("Missing task record.")
        if old["hash"]!=fp:
            version=db.execute("SELECT COALESCE(MAX(version),0)+1 FROM revisions WHERE task_id=?",(task_id,)).fetchone()[0]
            db.execute("INSERT INTO revisions VALUES(?,?,?,?,?,?)",
                       (task_id,version,digest,now(),encode(record),encode(self.changes(old["record"],record))))
            db.execute("UPDATE tasks SET record=?,fingerprint=? WHERE id=?",(encode(record),fp,task_id))
        db.execute("INSERT INTO origins(task_id,digest,position) VALUES(?,?,?)",
                   (task_id,digest,record["position"]))

    def new_task(self,db,record,folder,batch):
        ident=(f"{batch:02}-{record['position']:02}" if batch else "")
        if not ident or db.execute("SELECT 1 FROM tasks WHERE id=?",(ident,)).fetchone():
            ident="T-"+uuid4().hex[:10].upper()
        d=(record.get("due") or "")[:10]
        info={"id":ident,"batch":batch,"folder":folder,"subject":record["subject"] or "Untitled Outlook task",
              "date":d,"date_type":date_tag(d,folder),"plans":[],"treatment":"Inbox","next_step":"",
              "private":folder.casefold().startswith("dad"),"repeat":""}
        db.execute("INSERT INTO tasks(id,info) VALUES(?,?)",(ident,encode(info)))
        return ident,{"info":info,"record":None,"hash":None,"edits":{}}

    def seed_msg(self,path):
        p=Path(path)
        raw=p.read_bytes()
        digest=sha256(raw).hexdigest()
        parsed=parse_msg(raw,p.name,self.write_blob)
        batch=parsed["batch"]
        folder=parsed["folder"] or "Additional Outlook Tasks"
        summary={"batch":batch,"folder":folder,"raw":len(parsed["rows"]),"new":0,"changed":0,"repeat":0,
                 "excluded_envelope_attachments":parsed["envelope_files"],"unavailable":0}
        with self.connect() as db:
            if db.execute("SELECT 1 FROM sources WHERE digest=?",(digest,)).fetchone():
                return {"repeat_file":True}
            db.execute("INSERT INTO sources VALUES(?,?,?,?)",(digest,p.name,encode(summary),now()))
            existing={r["id"]:self.pull(r) for r in db.execute("SELECT * FROM tasks")}
            repeats={v:key for key,x in existing.items() for v in re.findall(r"\d{2}-\d{2}",str(x["info"].get("repeat","")))}
            for record in parsed["rows"]:
                loc=f"{batch:02}-{record['position']:02}" if batch else ""
                expected=repeats.get(loc,loc)
                if expected in existing:
                    task_id=expected
                    old=existing[task_id]
                    original=old["info"]["subject"]
                    if not old["info"].get("private") and norm(original)!=norm(record["subject"]):
                        if loc in repeats or old["record"]:
                            summary.setdefault("notes",[]).append("One workbook locator has a changed subject. The source position and history were retained.")
                        else:
                            summary.setdefault("notes",[]).append("One workbook label differs from the source subject. The original label was retained.")
                    key="repeat" if old["hash"]==fingerprint(record) or loc in repeats else "changed"
                else:
                    mode,matched,_=self.identify(record,existing)
                    if mode=="repeat":
                        task_id,old,key=matched,existing[matched],"repeat"
                    else:
                        task_id,old=self.new_task(db,record,folder,batch)
                        existing[task_id]=old
                        key="new"
                self.attach(db,task_id,old,record,digest)
                existing[task_id]["record"]=record
                existing[task_id]["hash"]=fingerprint(record)
                summary[key]+=1
                summary["unavailable"]+=counts(record)["unavailable"]
            db.execute("UPDATE sources SET summary=? WHERE digest=?",(encode(summary),digest))
        return summary

    def meta(self):
        with closing(self.connect()) as db:
            return {r["key"]:json.loads(r["value"]) for r in db.execute("SELECT * FROM meta")}

    def catalog(self):
        with closing(self.connect()) as db:
            result=[]
            for row in db.execute("SELECT * FROM tasks ORDER BY rowid"):
                t=self.pull(row)
                r=t["record"] or {}
                info=t["info"] | counts(t["record"])
                if r.get("due"):
                    info["date"]=r["due"][:10]
                    info["date_type"]=date_tag(info["date"],info["folder"])
                info.update({"has_source":bool(r),"modified":r.get("modified"),
                             "source_subject":r.get("subject",""),"source_status":r.get("status","Unrecorded"),
                             "categories":r.get("categories",[]),"edits":t["edits"]})
                result.append(info)
            return result

    def search_notes(self, query):
        terms=query.casefold().split()[:15]
        with closing(self.connect()) as db:
            result=[]
            for row in db.execute("SELECT id,record FROM tasks WHERE record IS NOT NULL"):
                record=json.loads(row["record"])
                chunks=[str(r.get(k) or "") for r in walk(record) for k in ("subject","body","from","categories")]
                chunks.extend(f["name"] for r in walk(record) for f in r["files"])
                source=" ".join(chunks).casefold()
                if all(term in source for term in terms):
                    result.append(row["id"])
            return result

    def detail(self, ident):
        with closing(self.connect()) as db:
            row=db.execute("SELECT * FROM tasks WHERE id=?",(ident,)).fetchone()
            if not row:
                raise KeyError("Task not found.")
            obj=self.pull(row)
            obj["origins"]=[dict(r) for r in db.execute(
                "SELECT s.filename,o.position,s.digest FROM origins o JOIN sources s USING(digest) "
                "WHERE o.task_id=? ORDER BY s.applied,o.position",(ident,))]
            obj["revisions"]=[{"version":r["version"],"saved":r["saved"],"changes":json.loads(r["changes"])}
                              for r in db.execute("SELECT version,saved,changes FROM revisions WHERE task_id=? ORDER BY version DESC",(ident,))]
            return obj

    def original_location(self, ident, digest, position):
        with closing(self.connect()) as db:
            row=db.execute(
                "SELECT s.filename FROM origins o JOIN sources s USING(digest) "
                "WHERE o.task_id=? AND o.digest=? AND o.position=?",(ident,digest,position)).fetchone()
        if not row:
            raise KeyError("The selected export does not contain this task.")
        return row["filename"]

    def outlook_source(self, ident):
        with closing(self.connect()) as db:
            row=db.execute(
                "SELECT t.*,o.link FROM tasks t LEFT JOIN outlook_links o ON t.id=o.task_id WHERE t.id=?",
                (ident,)).fetchone()
        if not row:
            raise KeyError("Task not found.")
        task=self.pull(row)
        return task["record"] or task["info"],json.loads(row["link"]) if row["link"] else None

    def remember_outlook(self, ident, task):
        link={k:task[k] for k in ("entry_id","store_id","subject","folder","categories")}
        with self.connect() as db:
            db.execute(
                "INSERT INTO outlook_links VALUES(?,?) ON CONFLICT(task_id) DO UPDATE SET link=excluded.link",
                (ident,encode(link)))

    def revision(self, ident,version):
        with closing(self.connect()) as db:
            row=db.execute("SELECT record FROM revisions WHERE task_id=? AND version=?",(ident,version)).fetchone()
            if not row:
                raise KeyError("Revision not found.")
            return json.loads(row[0])

    def edit_task(self, ident, data):
        status=str(data.get("status",""))
        if status not in ("","Open","In progress","Waiting","Complete","Deferred"):
            raise ValueError("Invalid planning status.")
        due=str(data.get("deadline",""))
        if due:
            date.fromisoformat(due)
        edits={"status":status,"deadline":due,"next_step":str(data.get("next_step",""))[:2000],
               "notes":str(data.get("notes",""))[:12000]}
        with self.connect() as db:
            if not db.execute("UPDATE tasks SET edits=? WHERE id=?",(encode(edits),ident)).rowcount:
                raise KeyError("Task not found.")
        return edits

    def sources(self):
        with closing(self.connect()) as db:
            return [{"filename":r["filename"],"applied":r["applied"],**json.loads(r["summary"])} for r in db.execute("SELECT filename,summary,applied FROM sources ORDER BY applied,filename")]

    def stage(self,raw,name):
        digest=sha256(raw).hexdigest()
        with self.connect() as db:
            if db.execute("SELECT 1 FROM sources WHERE digest=?",(digest,)).fetchone():
                return {"repeated_file":True,"filename":name,"candidates":[]}
            parsed=parse_msg(raw,name,self.write_blob)
            existing={r["id"]:self.pull(r) for r in db.execute("SELECT * FROM tasks")}
            candidates=[]
            for record in parsed["rows"]:
                mode,key,matches=self.identify(record,existing)
                candidate={"mode":mode,"target":key,"matches":matches,"record":record,
                           "match_hashes":{m:existing[m]["hash"] for m in matches},
                           "changes":self.changes(existing[key]["record"],record) if key and mode=="changed" else []}
                if key and mode=="changed":
                    old=existing[key]["record"] or {}
                    # Old exports must not silently roll back a richer revision.
                    if old.get("modified") and record.get("modified") and record["modified"]<old["modified"]:
                        candidate["mode"]="review"
                        candidate["changes"].append("Snapshot appears older than the stored version")
                candidates.append(candidate)
            sid=uuid4().hex
            parent={"batch":parsed["batch"],"folder":parsed["folder"],"candidates":candidates,"envelope_files":parsed["envelope_files"]}
            db.execute("INSERT INTO staged(id,digest,name,parent) VALUES(?,?,?,?)",(sid,digest,name,encode(parent)))
        return {"id":sid,"filename":name,"folder":parent["folder"],"candidates":[
            {"i":i,"subject":c["record"]["subject"],"modified":c["record"].get("modified"),"mode":c["mode"],
             "target":c["target"],"matches":c["matches"],"changes":c["changes"],**counts(c["record"])}
            for i,c in enumerate(candidates)]}

    def apply(self,sid,decisions,folder):
        with self.connect() as db:
            db.execute("BEGIN IMMEDIATE")
            staged=db.execute("SELECT * FROM staged WHERE id=?",(sid,)).fetchone()
            if not staged or staged["applied"]:
                raise ValueError("This import preview has already been applied or is unavailable.")
            parent=json.loads(staged["parent"])
            if db.execute("SELECT 1 FROM sources WHERE digest=?",(staged["digest"],)).fetchone():
                raise ValueError("This file was already imported.")
            accepted=[]
            for i,c in enumerate(parent["candidates"]):
                choice=decisions.get(str(i))
                if c["mode"]=="repeat":
                    accepted.append((c["target"],c,True))
                    continue
                if choice not in ("skip","new") and (not isinstance(choice,str) or not choice.startswith("update:")):
                    raise ValueError("Choose how to handle each candidate.")
                if choice=="skip":
                    continue
                target=None
                if choice.startswith("update:"):
                    target=choice.split(":",1)[1]
                    if target not in c["matches"]:
                        raise ValueError("Choose one of the displayed matches.")
                accepted.append((target,c,False))
            folder=(folder or parent["folder"] or "Additional Outlook Tasks").strip()[:100]
            summary={"batch":parent["batch"],"folder":folder,"raw":len(parent["candidates"]),"new":0,"changed":0,"repeat":0,
                     "skipped":len(parent["candidates"])-len(accepted),"unavailable":0,"excluded_envelope_attachments":parent["envelope_files"]}
            db.execute("INSERT INTO sources VALUES(?,?,?,?)",(staged["digest"],staged["name"],encode(summary),now()))
            for target,c,repeat in accepted:
                r=c["record"]
                if target:
                    old=self.pull(db.execute("SELECT * FROM tasks WHERE id=?",(target,)).fetchone())
                    if old["hash"]==fingerprint(r) or repeat:
                        db.execute("INSERT INTO origins VALUES(?,?,?)",(target,staged["digest"],r["position"]))
                        summary["repeat"]+=1
                        continue
                    if target in c.get("match_hashes",{}) and old["hash"]!=c["match_hashes"][target]:
                        raise ValueError("A matching task changed after this preview. Preview the file again.")
                    summary["changed"]+=1
                else:
                    same=db.execute("SELECT id FROM tasks WHERE fingerprint=?",(fingerprint(r),)).fetchall()
                    if len(same)==1:
                        db.execute("INSERT INTO origins VALUES(?,?,?)",(same[0]["id"],staged["digest"],r["position"]))
                        summary["repeat"]+=1
                        continue
                    target,old=self.new_task(db,r,folder,parent["batch"])
                    summary["new"]+=1
                self.attach(db,target,old,r,staged["digest"])
                summary["unavailable"]+=counts(r)["unavailable"]
            db.execute("UPDATE sources SET summary=? WHERE digest=?",(encode(summary),staged["digest"]))
            db.execute("UPDATE staged SET applied=? WHERE id=?",(now(),sid))
            return summary

    def blocks(self):
        with closing(self.connect()) as db:
            entries=[json.loads(r[0]) for r in db.execute("SELECT spec FROM work")]
        return sorted(entries,key=lambda block:block["start"])

    def save_block(self,spec):
        with self.connect() as db:
            db.execute("BEGIN IMMEDIATE")
            entries=[json.loads(r[0]) for r in db.execute("SELECT spec FROM work")]
            if any(spec["start"]<b["end"] and spec["end"]>b["start"] for b in entries):
                raise ValueError("This time overlaps a draft work block already in the app.")
            db.execute("INSERT INTO work VALUES(?,?)",(spec["id"],encode(spec)))
        return spec

    def remove_block(self,ident):
        with self.connect() as db:
            return bool(db.execute("DELETE FROM work WHERE id=?",(ident,)).rowcount)
