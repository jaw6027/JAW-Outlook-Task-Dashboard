"""Read local Outlook MSG and XLSX records without executing active content."""
from datetime import datetime, timedelta, timezone
from hashlib import sha256
from pathlib import Path
from struct import unpack_from, iter_unpack
from uuid import UUID
from xml.etree import ElementTree as ET
from zipfile import ZipFile
import re

U = unpack_from
OLE = bytes.fromhex("d0cf11e0a1b11ae1")
BASE = datetime(1601, 1, 1, tzinfo=timezone.utc)
TASK_GUID = UUID("00062003-0000-0000-c000-000000000046")
PUBLIC_STRINGS_GUID = UUID("00020329-0000-0000-c000-000000000046")
SECRET = re.compile(r"(?im)^(\s*(?:password|passcode|pass|pwd)\s*[:=])[^\r\n]+")
STATUS = {0:"Not started", 1:"In progress", 2:"Complete", 3:"Waiting", 4:"Deferred"}

def clean(s):
    return SECRET.sub(r"\1 [redacted]", s.replace("\x00", ""))

def stamp(value):
    try:
        result = BASE + timedelta(microseconds=value // 10)
        return result.isoformat(timespec="seconds") if 1900 <= result.year <= 2200 else None
    except OverflowError:
        return None

class Compound:
    def __init__(self, data):
        if data[:8] != OLE:
            raise ValueError("The file is not an Outlook MSG compound document.")
        self.data = data
        self.sector_size = 1 << U("<H", data, 30)[0]
        self.mini_size = 1 << U("<H", data, 32)[0]
        if self.sector_size not in (512, 4096) or self.mini_size != 64:
            raise ValueError("Invalid compound-document sector size.")
        self.cutoff, mini_start, mini_count, difat_start, difat_count = U("<5I", data, 56)
        fat_ids = list(U("<109I", data, 76))
        if difat_count > len(data) // self.sector_size:
            raise ValueError("Invalid compound-document allocation.")
        for _ in range(difat_count):
            *extra, difat_start = U("<" + "I" * (self.sector_size // 4), self.sector(difat_start))
            fat_ids.extend(extra)
        fat = b"".join(self.sector(i) for i in fat_ids if i < 0xfffffffa)
        self.fat = U("<" + "I" * (len(fat)//4), fat)
        directory = self.standard(U("<I", data, 48)[0])
        self.entries = []
        for pos in range(0, len(directory), 128):
            row = directory[pos:pos+128]
            length, kind = U("<HB", row, 64)
            name = row[:max(0, min(length, 64)-2)].decode("utf-16le", errors="replace")
            self.entries.append((name, kind, *U("<3I", row, 68), *U("<IQ", row, 116)))
        root = self.entries[0]
        self.mini_data = self.standard(root[-2])[:self.size(root)]
        mini_raw = self.standard(mini_start)[:mini_count*self.sector_size]
        self.minifat = U("<" + "I" * (len(mini_raw)//4), mini_raw)

    def size(self, row):
        return row[-1] & 0xffffffff if self.sector_size == 512 else row[-1]

    def sector(self, i):
        start = (i + 1) * self.sector_size
        if start >= len(self.data):
            raise ValueError("Compound-document sector is out of range.")
        return self.data[start:start+self.sector_size]

    @staticmethod
    def chain(i, table):
        seen = set()
        while i < len(table):
            if i in seen:
                raise ValueError("Circular compound-document sector chain.")
            seen.add(i)
            yield i
            i = table[i]

    def standard(self, i):
        return b"".join(self.sector(n) for n in self.chain(i, self.fat))

    def stream(self, i):
        row = self.entries[i]
        start, size = row[-2], self.size(row)
        if not size:
            return b""
        if size < self.cutoff:
            data = b"".join(self.mini_data[n*64:(n+1)*64] for n in self.chain(start, self.minifat))[:size]
        else:
            data = self.standard(start)[:size]
        if len(data) != size:
            raise ValueError("A compound-document stream is incomplete.")
        return data

    def tree(self, i):
        seen = set()
        def siblings(j):
            if j >= len(self.entries):
                return
            if j in seen:
                raise ValueError("Circular compound-document directory.")
            seen.add(j)
            name, kind, left, right, *_ = self.entries[j]
            yield from siblings(left)
            if kind:
                yield name, j
            yield from siblings(right)
        return dict(siblings(self.entries[i][4]))

    def prop(self, tree, tag):
        for suffix, codec in (("001F","utf-16le"),("001E","cp1252")):
            index = tree.get("__substg1.0_" + tag + suffix)
            if index is not None:
                return clean(self.stream(index).decode(codec, errors="replace"))
        return ""

    def named(self, tree, parent):
        i = tree.get("__nameid_version1.0")
        if i is None:
            return parent
        names = self.tree(i)
        gi = names.get("__substg1.0_00020102")
        si = names.get("__substg1.0_00030102")
        ni = names.get("__substg1.0_00040102")
        if si is None:
            return parent
        gs = self.stream(gi) if gi is not None else b""
        strings = self.stream(ni) if ni is not None else b""
        result = {}
        for lid, flags, ordinal in iter_unpack("<IHH",self.stream(si)):
            guid_index = flags >> 1
            offset = (guid_index - 3) * 16
            guid = PUBLIC_STRINGS_GUID if guid_index == 2 else (
                UUID(bytes_le=gs[offset:offset+16]) if 0 <= offset <= len(gs)-16 else None)
            prop = 0x8000 + ordinal
            if not flags & 1 and guid == TASK_GUID:
                result[prop] = lid
            elif flags & 1 and guid == PUBLIC_STRINGS_GUID and lid + 4 <= len(strings):
                length = U("<I", strings, lid)[0]
                label = strings[lid+4:lid+4+length].decode("utf-16le",errors="replace").rstrip("\x00")
                if label.casefold() == "keywords":
                    result[prop] = "keywords"
        return result

    def categories(self, tree, named):
        result = {}
        for prop, meaning in named.items():
            if meaning != "keywords":
                continue
            tag = f"{prop:04X}"
            for kind, codec in (("101F","utf-16le"),("101E","cp1252")):
                prefix = "__substg1.0_" + tag + kind + "-"
                for name, index in sorted(tree.items()):
                    if name.startswith(prefix):
                        label = clean(self.stream(index).decode(codec,errors="replace")).strip()
                        if label:
                            result.setdefault(label.casefold(), label)
            label = self.prop(tree,tag).strip()
            if label:
                result.setdefault(label.casefold(),label)
        return sorted(result.values(), key=str.casefold)

    def metadata(self, tree, named, root):
        index = tree.get("__properties_version1.0")
        if index is None:
            return {}
        raw = self.stream(index)
        notes = {}
        for offset in range(32 if root else 24,len(raw)-15,16):
            tag = U("<I",raw,offset)[0]
            prop, kind = tag >> 16, tag & 65535
            key = {0x3007:"created",0x3008:"modified",0x0039:"sent",0x0E06:"received"}.get(prop)
            lid = named.get(prop)
            if lid in (0x8104,0x8105,0x810F):
                key = {0x8104:"start",0x8105:"due",0x810F:"completed"}[lid]
            if key and kind == 64:
                notes[key] = stamp(U("<Q",raw,offset+8)[0])
            if lid == 0x8101 and kind == 3:
                notes["status"] = STATUS.get(U("<I",raw,offset+8)[0], "Unknown")
        for prop, key in (("300B","search_key"),("0FFF","entry_key")):
            i = tree.get("__substg1.0_"+prop+"0102")
            if i is not None:
                raw_key = self.stream(i)
                if raw_key:
                    notes[key] = raw_key.hex()
        return {key:value for key,value in notes.items() if value}

    def message(self, index, save, parents=None, level=0):
        if level > 24:
            raise ValueError("Nested Outlook items exceed the supported depth.")
        tree = self.tree(index)
        named = self.named(tree,parents or {})
        msg = {"kind":self.prop(tree,"001A"),"subject":self.prop(tree,"0037").strip(),
               "body":self.prop(tree,"1000"),"from":self.prop(tree,"0C1A"),"items":[],"files":[]}
        msg.update(self.metadata(tree,named,index==0))
        categories = self.categories(tree,named)
        if categories:
            msg["categories"] = categories
        for name, idx in tree.items():
            if not name.startswith("__attach_version1.0_"):
                continue
            position = int(name.rsplit("#",1)[1],16)
            att = self.tree(idx)
            label = self.prop(att,"3707") or self.prop(att,"3704") or self.prop(att,"3001")
            embedded = att.get("__substg1.0_3701000D")
            by_value = att.get("__substg1.0_37010102")
            if embedded is not None:
                o = self.tree(embedded)
                if any(k.startswith("__substg1.0_001A") for k in o):
                    child = self.message(embedded,save,named,level+1)
                    child["position"] = position
                    msg["items"].append(child)
                    continue
                if "CONTENTS" in o:
                    raw = self.stream(o["CONTENTS"])
                    label = label or "Inline object"
                    if raw.startswith(b"BM"):
                        label += ".bmp"
                    msg["files"].append(save(label,raw,position))
                    continue
            if by_value is not None:
                msg["files"].append(save(label or "Attachment",self.stream(by_value),position))
            else:
                msg["files"].append({"name":label or "Embedded object","position":position,"unavailable":True})
        # Rich-text pictures can live in the body stream rather than the attachment table.
        rtf = tree.get("__substg1.0_10090102")
        if rtf is not None:
            try:
                rich = decompress_rtf(self.stream(rtf))
                if not msg["body"].strip() and rich:
                    msg["body_format"] = "rich text only"
                headers = list(re.finditer(rb"\\(?:pngblip|jpegblip)[^\r\n]{0,260}?\\bin(\d+) ",rich))
                for i, match in enumerate(headers):
                    end = match.end()+int(match.group(1))
                    raw = rich[match.end():end]
                    if raw.startswith((b"\x89PNG\r\n\x1a\n",b"\xff\xd8")) and end <= len(rich):
                        ext = ".png" if raw.startswith(b"\x89") else ".jpg"
                        if not any(f.get("digest")==sha256(raw).hexdigest() for f in msg["files"]):
                            f = save("Inline image "+str(i+1)+ext,raw,100000+i)
                            f["inline_body"] = True
                            msg["files"].append(f)
            except (ValueError, IndexError):
                msg["rich_text_warning"] = "Rich-text body could not be fully decoded."
        return msg

def decompress_rtf(data):
    if len(data)<16:
        return b""
    _,length,magic,_=U("<4I",data)
    if length>64*1024*1024:
        raise ValueError("Rich-text body is too large.")
    if magic==0x414c454d:
        return data[16:16+length]
    if magic!=0x75465a4c:
        raise ValueError("Unsupported compressed rich-text body.")
    seed=(b"{\\rtf1\\ansi\\mac\\deff0\\deftab720{\\fonttbl;}{\\f0\\fnil \\froman \\fswiss \\fmodern \\fscript \\fdecor "
          b"MS Sans SerifSymbolArialTimes New RomanCourier{\\colortbl\\red0\\green0\\blue0\r\n\\par \\pard\\plain\\f0\\fs20\\b\\i\\u\\tab\\tx")
    ring=bytearray(4096)
    ring[:len(seed)]=seed
    pos,write=16,len(seed)
    result=bytearray()
    while pos<len(data) and len(result)<length:
        bits=data[pos]
        pos+=1
        for i in range(8):
            if len(result)>=length or pos>=len(data):
                break
            if bits & (1<<i):
                a,b=data[pos],data[pos+1]
                pos+=2
                offset=(a<<4)|(b>>4)
                if offset==write:
                    return bytes(result)
                for j in range((b&15)+2):
                    v=ring[(offset+j)&4095]
                    result.append(v)
                    ring[write]=v
                    write=(write+1)&4095
            else:
                v=data[pos]
                pos+=1
                result.append(v)
                ring[write]=v
                write=(write+1)&4095
    return bytes(result)

def parse_msg(raw, filename, save):
    message=Compound(raw).message(0,save)
    match=re.search(r"Batch\s+(\d+)\s*[-–]\s*(.*?)\s*[-–]\s*\d+\s+(?:New\s+)?Items",filename,re.I)
    batch=int(match.group(1)) if match else None
    folder=match.group(2).strip() if match else None
    if message["kind"].startswith("IPM.Task"):
        message["position"]=0
        items=[message]
    else:
        items=[x for x in message["items"] if x["kind"].startswith("IPM.Task")]
    if not items:
        raise ValueError("No Outlook task items were found in this MSG.")
    return {"rows":items,"batch":batch,"folder":folder,
            "envelope_items":len(message["items"])-len(items) if items!=[message] else 0,
            "envelope_files":len(message["files"]) if items!=[message] else 0}

NS={"s":"http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
REL="{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
EXCEL_BASE=datetime(1899,12,30)

def excel_date(value):
    if isinstance(value,(int,float)) and 2 < value < 150000:
        return (EXCEL_BASE+timedelta(days=value)).date().isoformat()
    return str(value).strip() if value else ""

def workbook_rows(path):
    sheets={}
    with ZipFile(path) as z:
        shared=[]
        if "xl/sharedStrings.xml" in z.namelist():
            shared=["".join(t.text or "" for t in n.findall(".//s:t",NS)) for n in ET.fromstring(z.read("xl/sharedStrings.xml"))]
        relationships={r.attrib["Id"]:r.attrib["Target"] for r in ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))}
        for node in ET.fromstring(z.read("xl/workbook.xml")).findall("s:sheets/s:sheet",NS):
            target=relationships[node.attrib[REL]]
            name=target.lstrip("/") if target.startswith("/") else "xl/"+target
            rows=[]
            for row in ET.fromstring(z.read(name)).findall("s:sheetData/s:row",NS):
                cells={}
                for c in row:
                    col=re.match("[A-Z]+",c.attrib["r"])[0]
                    v=c.findtext("s:v",default="",namespaces=NS)
                    typ=c.attrib.get("t")
                    if typ=="s":
                        v=shared[int(v)]
                    elif typ=="inlineStr":
                        v="".join(t.text or "" for t in c.findall(".//s:t",NS))
                    elif not typ or typ=="n":
                        if v:
                            try:
                                v=float(v)
                                if v.is_integer():v=int(v)
                            except ValueError:
                                pass
                    cells[col]=clean(v) if isinstance(v,str) else v
                rows.append((int(row.attrib["r"]),cells))
            sheets[node.attrib["name"]]=rows
    return sheets
