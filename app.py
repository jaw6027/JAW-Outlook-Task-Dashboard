"""Local Outlook planning dashboard. Run with Python 3.11+."""
import argparse
from contextlib import closing
from datetime import datetime,timedelta,timezone
from hashlib import sha256
from http.server import BaseHTTPRequestHandler,ThreadingHTTPServer
from pathlib import Path
from tempfile import NamedTemporaryFile
from urllib.parse import parse_qs,quote,urlsplit,unquote
from uuid import uuid4
from zipfile import ZIP_DEFLATED,ZipFile
import json
import mimetypes
import os
import re
import shutil
import sqlite3
import webbrowser

import classic_outlook
from data import Store
from original_msg import original_task

HERE=Path(__file__).resolve().parent
BUILD="2027.1.3"
QUARTER_PLAN=[]
QUARTER_ACTION_IDS=set()
PLAN_OWNER="Owner"
MAX_UPLOAD=256*1024*1024
ORIGINAL_ROUTE=r"/api/tasks/([A-Za-z0-9-]+)/original/([a-f0-9]{64})/(\d{1,8})"
CLASSIC_OPEN_ROUTE=ORIGINAL_ROUTE+r"/open"
LIVE_TASK_ROUTE=r"/api/tasks/([A-Za-z0-9-]+)/outlook-live"
SAFE_IMAGES={"image/png":b"\x89PNG\r\n\x1a\n","image/jpeg":b"\xff\xd8","image/gif":b"GIF8","image/bmp":b"BM"}
STATUS=("Open","In progress","Waiting","Complete","Deferred")

def live_summary(task):
    return {key:value for key,value in task.items() if key not in {"entry_id","store_id"}}

def category_set(task):
    return {value.strip().casefold() for value in task.get("categories",[]) if value.strip()}

def outlook_task(db, ident, request):
    action=request.get("action")
    if action not in ("open","read","find","select"):
        raise ValueError("Choose how to access the live Outlook task.")
    source,saved=db.outlook_source(ident)
    if action in ("open","read") and saved:
        live=classic_outlook.live_task(action,entry_id=saved["entry_id"],store_id=saved["store_id"])
        if live.get("missing"):
            return {"state":"offline_pst" if live.get("offline_pst") else "missing"}
        db.remember_outlook(ident,live)
        return {"state":"opened" if action=="open" else "current","task":live_summary(live)}
    if action=="read":
        return {"state":"unlinked"}
    subject=(saved or source).get("subject","").strip()
    if action in ("find","select") and isinstance(request.get("search_subject"),str):
        subject=request["search_subject"].strip()[:1024]
    if not subject:
        raise ValueError("This task has no Outlook title to search for.")
    categories=category_set(saved or source)
    if action=="select":
        ids={key:request.get(key) for key in ("entry_id","store_id")}
        if any(not isinstance(value,str) or not re.fullmatch(r"[A-Fa-f0-9]{2,4096}",value) for value in ids.values()):
            raise ValueError("Choose one of the matching Outlook tasks.")
        live=classic_outlook.live_task("open",expected_subject=subject,**ids)
        if live.get("missing"):
            return {"state":"offline_pst" if live.get("offline_pst") else "missing"}
        db.remember_outlook(ident,live)
        return {"state":"opened","task":live_summary(live)}

    matches=classic_outlook.live_task("find",subject=subject)
    candidates=matches["candidates"]
    for task in candidates:
        task["same_categories"]=category_set(task)==categories
    candidates.sort(key=lambda task:(not task["same_categories"],task["folder"].casefold(),task.get("created","")))
    exact=[task for task in candidates if task["same_categories"]]
    if action=="open" and len(exact)==1 and not matches["partial"]:
        chosen=exact[0]
        live=classic_outlook.live_task("open",entry_id=chosen["entry_id"],store_id=chosen["store_id"],
                                       expected_subject=subject)
        if live.get("missing"):
            return {"state":"offline_pst" if live.get("offline_pst") else "missing"}
        db.remember_outlook(ident,live)
        return {"state":"opened","task":live_summary(live)}
    return {"state":"choose" if candidates else "no_match","candidates":candidates,
            "partial":matches["partial"],"offline_psts":matches.get("offline_psts",0),"search_subject":subject}

def esc(value):
    return str(value).replace("\\","\\\\").replace("\r","").replace("\n","\\n").replace(";","\\;").replace(",","\\,")

def fold(line):
    chunks=[]
    current=""
    size=0
    for ch in line:
        n=len(ch.encode())
        if size+n>75:
            chunks.append(current)
            current=" "
            size=1
        current+=ch
        size+=n
    return "\r\n".join(chunks+[current])

def ics(blocks):
    lines=["BEGIN:VCALENDAR","VERSION:2.0","PRODID:-//Local Outlook Planner//Work blocks//EN",
           "CALSCALE:GREGORIAN","METHOD:PUBLISH","BEGIN:VTIMEZONE","TZID:America/Los_Angeles",
           "BEGIN:DAYLIGHT","DTSTART:20070311T020000","RRULE:FREQ=YEARLY;BYMONTH=3;BYDAY=2SU",
           "TZOFFSETFROM:-0800","TZOFFSETTO:-0700","TZNAME:PDT","END:DAYLIGHT","BEGIN:STANDARD",
           "DTSTART:20071104T020000","RRULE:FREQ=YEARLY;BYMONTH=11;BYDAY=1SU","TZOFFSETFROM:-0700",
           "TZOFFSETTO:-0800","TZNAME:PST","END:STANDARD","END:VTIMEZONE"]
    for b in blocks:
        lines += ["BEGIN:VEVENT","UID:"+b["id"]+"@local-outlook-dashboard",
                  "DTSTAMP:"+datetime.now(timezone.utc).strftime("%Y%m%dT%H%M%SZ"),
                  "DTSTART;TZID=America/Los_Angeles:"+datetime.fromisoformat(b["start"]).strftime("%Y%m%dT%H%M%S"),
                  "DTEND;TZID=America/Los_Angeles:"+datetime.fromisoformat(b["end"]).strftime("%Y%m%dT%H%M%S"),
                  "SUMMARY:"+esc(b["title"]),"DESCRIPTION:"+esc(b["note"]),
                  "CLASS:PRIVATE","TRANSP:OPAQUE","END:VEVENT"]
    return ("\r\n".join(map(fold,lines))+"\r\n").encode("utf-8")

class Handler(BaseHTTPRequestHandler):
    server_version="LocalDashboard"
    sys_version=""

    def log_message(self,*args):
        # Imported subjects and query strings never enter the request log.
        return

    def safe_host(self):
        host=self.headers.get("Host","").lower()
        return host in {"localhost","127.0.0.1",f"localhost:{self.server.server_port}",f"127.0.0.1:{self.server.server_port}"}

    def begin(self,status,kind,size,extra=None):
        self.send_response(status)
        self.send_header("Content-Type",kind)
        self.send_header("Content-Length",str(size))
        self.send_header("X-Content-Type-Options","nosniff")
        self.send_header("Referrer-Policy","no-referrer")
        self.send_header("Cache-Control","no-store")
        self.send_header("Cross-Origin-Resource-Policy","same-origin")
        self.send_header("Content-Security-Policy","default-src 'self'; object-src 'none'; frame-ancestors 'none'; base-uri 'none'; form-action 'self'")
        for key,value in (extra or {}).items():
            self.send_header(key,value)
        self.end_headers()

    def reply(self,status,obj):
        data=json.dumps(obj,ensure_ascii=False).encode()
        self.begin(status,"application/json; charset=utf-8",len(data))
        self.wfile.write(data)

    def serve_file(self,p,mime,disposition=None):
        extra={"Content-Disposition":disposition} if disposition else {}
        self.begin(200,mime,p.stat().st_size,extra)
        with p.open("rb") as f:
            shutil.copyfileobj(f,self.wfile)

    def find_export(self, filename):
        if not filename or any(c in filename for c in "/\\:") or not filename.lower().endswith(".msg"):
            return None
        for directory in self.server.source_dirs:
            path=directory/filename
            if path.is_file():
                return path
        return None

    def local_export(self, filename):
        path=self.find_export(filename)
        if path is None:
            raise KeyError("Choose the original Outlook export file for this task.")
        if path.stat().st_size>MAX_UPLOAD:
            raise ValueError("The original Outlook export exceeds the 256 MB limit.")
        return path.read_bytes()

    def extract_original(self, raw, digest, position):
        if sha256(raw).hexdigest()!=digest:
            raise ValueError("This file differs from the original export. Select the exact file shown in Export history.")
        return original_task(raw,position)

    def send_original(self, raw, digest, position):
        message,subject=self.extract_original(raw,digest,position)
        name=re.sub(r'[<>:"/\\|?*\x00-\x1f]',"_",subject).strip(" .")[:120]
        disposition="attachment; filename=Outlook_Task.msg; filename*=UTF-8''"+quote((name or "Outlook Task")+".msg",safe="")
        self.begin(200,"application/vnd.ms-outlook",len(message),{"Content-Disposition":disposition})
        self.wfile.write(message)

    def do_GET(self):
        if not self.safe_host():
            self.reply(403,{"error":"Open the dashboard using its localhost address."})
            return
        path=urlsplit(self.path)
        query=parse_qs(path.query)
        route=path.path
        db=self.server.store
        try:
            static={"/":("index.html","text/html; charset=utf-8"),"/app.js":("app.js","text/javascript; charset=utf-8"),
                    "/style.css":("style.css","text/css; charset=utf-8")}
            if route in static:
                name,mime=static[route]
                self.serve_file(HERE/"static"/name,mime)
            elif route=="/api/dashboard":
                self.reply(200,{"build":BUILD,"meta":db.meta(),"tasks":db.catalog(),"sources":db.sources(),
                                "blocks":db.blocks(),"quarter_plan":QUARTER_PLAN,"plan_owner":PLAN_OWNER})
            elif route=="/api/search":
                term=query.get("q",[""])[0].strip()[:220]
                self.reply(200,{"ids":db.search_notes(term) if term else []})
            elif re.fullmatch(r"/api/tasks/[A-Za-z0-9-]+",route):
                ident=route.rsplit("/",1)[1]
                task=db.detail(ident)
                _,linked=db.outlook_source(ident)
                task["outlook_link"]=live_summary(linked) if linked else None
                task["classic_outlook_supported"]=classic_outlook.supported()
                for origin in task["origins"]:
                    origin["available"]=bool(self.find_export(origin["filename"]))
                self.reply(200,task)
            elif re.fullmatch(r"/api/tasks/[A-Za-z0-9-]+/revision/\d+",route):
                _,_,_,ident,_,version=route.split("/")
                self.reply(200,db.revision(ident,int(version)))
            elif original:=re.fullmatch(ORIGINAL_ROUTE,route):
                ident,digest,position=original.groups()
                filename=db.original_location(ident,digest,int(position))
                self.send_original(self.local_export(filename),digest,int(position))
            elif route.startswith("/attachment/"):
                fields=route.split("/",3)
                if len(fields)!=4:
                    raise KeyError("Unknown attachment.")
                _,_,digest,encoded=fields
                name=unquote(encoded).replace("\r","").replace("\n","")
                p=db.blob_path(digest)
                if not p.is_file():
                    raise KeyError("Attachment unavailable.")
                preview=query.get("preview")==["1"]
                mime=mimetypes.guess_type(name)[0]
                if preview and mime in SAFE_IMAGES:
                    with p.open("rb") as f:
                        safe=f.read(10).startswith(SAFE_IMAGES[mime])
                    if safe:
                        self.serve_file(p,mime)
                        return
                self.serve_file(p,"application/octet-stream","attachment; filename*=UTF-8''"+quote(name or "Attachment",safe=""))
            elif route=="/calendar.ics":
                ids=set(query.get("id",[]))
                selected=[b for b in db.blocks() if not ids or b["id"] in ids]
                if not selected:
                    raise ValueError("Select a work block to export.")
                raw=ics(selected)
                self.begin(200,"text/calendar; charset=utf-8",len(raw),{"Content-Disposition":'attachment; filename="Outlook_Work_Blocks.ics"'})
                self.wfile.write(raw)
            elif route=="/backup.zip":
                with NamedTemporaryFile(suffix=".zip",delete=False) as f:
                    temporary=Path(f.name)
                snapshot=temporary.with_suffix(".sqlite3")
                try:
                    with closing(db.connect()) as source, closing(sqlite3.connect(snapshot)) as destination:
                        source.backup(destination)
                    with ZipFile(temporary,"w",ZIP_DEFLATED,compresslevel=3) as z:
                        z.write(snapshot,"data/dashboard.sqlite3")
                        for b in db.blobs.rglob("*"):
                            if b.is_file() and re.fullmatch(r"[a-f0-9]{64}",b.name):
                                z.write(b,"data/"+b.relative_to(db.root).as_posix())
                    self.serve_file(temporary,"application/zip",'attachment; filename="Outlook_Dashboard_Backup.zip"')
                finally:
                    temporary.unlink(missing_ok=True)
                    snapshot.unlink(missing_ok=True)
            else:
                self.reply(404,{"error":"Page not found."})
        except KeyError as err:
            self.reply(404,{"error":str(err.args[0])})
        except ValueError as err:
            self.reply(400,{"error":str(err)})
        except (BrokenPipeError,ConnectionResetError):
            return
        except OSError:
            self.reply(400,{"error":"The original export could not be read. Choose the source file again."})

    def do_POST(self):
        if not self.safe_host() or self.headers.get("Origin","").lower() not in {
            f"http://127.0.0.1:{self.server.server_port}",f"http://localhost:{self.server.server_port}"}:
            self.reply(403,{"error":"Open this action from the local dashboard."})
            return
        route=urlsplit(self.path).path
        db=self.server.store
        try:
            size=int(self.headers.get("Content-Length","0"))
            original=re.fullmatch(ORIGINAL_ROUTE,route)
            opening=re.fullmatch(CLASSIC_OPEN_ROUTE,route)
            content_type=self.headers.get_content_type()
            limit=MAX_UPLOAD if route=="/api/import/stage" or original or (
                opening and content_type=="application/octet-stream") else 65536
            if not 0<size<=limit:
                self.reply(413,{"error":"Select an Outlook MSG no larger than 256 MB, or enter shorter text."})
                return
            raw=self.rfile.read(size)
            if opening:
                if not classic_outlook.supported():
                    raise ValueError("Run the dashboard on a Windows computer with classic Outlook to open the task directly.")
                ident,digest,position=opening.groups()
                position=int(position)
                filename=db.original_location(ident,digest,position)
                if content_type=="application/json" and json.loads(raw)=={}:
                    raw=self.local_export(filename)
                elif content_type!="application/octet-stream":
                    raise ValueError("Choose the original Outlook MSG export.")
                message,_=self.extract_original(raw,digest,position)
                classic_outlook.launch_task(message)
                self.reply(200,{"opened":True})
                return
            if original:
                if content_type!="application/octet-stream":
                    raise ValueError("Choose the original Outlook MSG export.")
                ident,digest,position=original.groups()
                db.original_location(ident,digest,int(position))
                self.send_original(raw,digest,int(position))
                return
            if route=="/api/import/stage":
                if self.headers.get_content_type()!="application/octet-stream":
                    raise ValueError("Choose an Outlook MSG export.")
                filename=unquote(self.headers.get("X-Filename","")).replace("\\","/").split("/")[-1][:220]
                if not filename.lower().endswith(".msg"):
                    raise ValueError("Choose an Outlook MSG export.")
                self.reply(200,db.stage(raw,filename))
                return
            if self.headers.get_content_type()!="application/json":
                raise ValueError("Expected a dashboard request.")
            data=json.loads(raw)
            if not isinstance(data,dict):
                raise ValueError("Invalid dashboard request.")
            if route=="/api/import/apply":
                self.reply(200,db.apply(data["id"],data.get("decisions",{}),str(data.get("folder",""))))
            elif live:=re.fullmatch(LIVE_TASK_ROUTE,route):
                self.reply(200,outlook_task(db,live.group(1),data))
            elif re.fullmatch(r"/api/tasks/[A-Za-z0-9-]+",route):
                self.reply(200,db.edit_task(route.rsplit("/",1)[1],data))
            elif route=="/api/action-status":
                status=data.get("status")
                action=data.get("action")
                allowed=QUARTER_ACTION_IDS | {a["id"] for a in db.meta().get("actions",[])}
                if status not in STATUS or not isinstance(action,str) or action not in allowed:
                    raise ValueError("Select a valid action and status.")
                with db.connect() as c:
                    c.execute("BEGIN IMMEDIATE")
                    row=c.execute("SELECT value FROM meta WHERE key='action_status'").fetchone()
                    states=json.loads(row[0]) if row else {}
                    states[action]=status
                    db.apply_meta(c,"action_status",states)
                self.reply(200,states)
            elif route=="/api/month":
                month=data.get("month","")
                if not re.fullmatch(r"20\d\d-(?:0[1-9]|1[0-2])",month):
                    raise ValueError("Choose a valid month.")
                priorities=[str(x)[:180] for x in data.get("priorities",[])][:3]
                with db.connect() as c:
                    c.execute("BEGIN IMMEDIATE")
                    row=c.execute("SELECT value FROM meta WHERE key='month_focus'").fetchone()
                    months=json.loads(row[0]) if row else {}
                    months[month]={"priorities":priorities,"notes":str(data.get("notes",""))[:4500]}
                    db.apply_meta(c,"month_focus",months)
                self.reply(200,months[month])
            elif route=="/api/blocks":
                title=str(data.get("title","")).strip()[:180]
                start=datetime.fromisoformat(str(data.get("start","")))
                minutes=int(data.get("minutes","0"))
                if not title or not 5<=minutes<=480 or start.tzinfo or start.year not in range(2025,2100):
                    raise ValueError("Enter a title, local Pacific start time and a duration of 5–480 minutes.")
                block={"id":uuid4().hex,"title":title,"start":start.isoformat(timespec="minutes"),
                       "end":(start+timedelta(minutes=minutes)).isoformat(timespec="minutes"),
                       "note":str(data.get("note",""))[:2500],"task_id":str(data.get("task_id",""))[:50]}
                self.reply(201,db.save_block(block))
            elif route=="/api/blocks/remove":
                self.reply(200,{"removed":db.remove_block(str(data.get("id","")))})
            else:
                self.reply(404,{"error":"Action not found."})
        except (ValueError,KeyError,TypeError) as e:
            self.reply(400,{"error":str(e)[:200]})
        except (IndexError,OverflowError,RecursionError):
            self.reply(400,{"error":"That Outlook export could not be processed. Try a smaller or fresh MSG export."})
        except sqlite3.Error:
            self.reply(500,{"error":"The local database could not be updated. Your previous data was preserved."})
        except (BrokenPipeError,ConnectionResetError):
            return
        except OSError:
            self.reply(400,{"error":"The original export could not be read. Choose the source file again."})

def main():
    global QUARTER_PLAN, QUARTER_ACTION_IDS, PLAN_OWNER
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--port",type=int,default=8400)
    parser.add_argument("--data",type=Path,default=HERE/"data")
    parser.add_argument("--plan",type=Path,default=HERE/"fixtures"/"quarter_plan.demo.json",
                        help="Path to the private action plan; defaults to synthetic demo data.")
    parser.add_argument("--plan-owner",default="Owner",help="Owner name as recorded in the selected action plan.")
    parser.add_argument("--open-browser",action="store_true")
    parser.add_argument("--source-dir",type=Path,action="append",default=[],
                        help="Optional folder containing original Outlook MSG exports.")
    args=parser.parse_args()
    try:
        QUARTER_PLAN=json.loads(args.plan.read_text(encoding="utf-8-sig"))
        if not isinstance(QUARTER_PLAN,list):
            raise ValueError("expected a list of actions")
        QUARTER_ACTION_IDS={entry["id"] for entry in QUARTER_PLAN}
        if len(QUARTER_ACTION_IDS)!=len(QUARTER_PLAN):
            raise ValueError("duplicate action IDs")
    except (KeyError,ValueError,TypeError,OSError) as error:
        parser.error(f"could not load action plan: {error}")
    PLAN_OWNER=args.plan_owner
    server=ThreadingHTTPServer(("127.0.0.1",args.port),Handler)
    server.store=Store(args.data)
    server.source_dirs=[HERE/"source_exports",*args.source_dir]
    url=f"http://127.0.0.1:{server.server_port}/"
    print("Dashboard:",url,flush=True)
    if args.open_browser:
        webbrowser.open(url)
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        server.server_close()

if __name__=="__main__":
    main()
