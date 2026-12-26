"""Lift one Outlook item from an exported MSG, preserving the original streams."""
from dataclasses import dataclass, field
from struct import pack, pack_into

from importers import Compound, OLE

FREE = 0xFFFFFFFF
END = 0xFFFFFFFE
FAT = 0xFFFFFFFD
DIFAT = 0xFFFFFFFC
SECTOR = 512
MINI = 64
CUTOFF = 4096
NAME_MAP = "__nameid_version1.0"
PROPERTIES = "__properties_version1.0"


def units(length, unit):
    return (length + unit - 1) // unit


@dataclass
class Entry:
    name: str
    kind: int
    template: bytes
    content: bytes = b""
    children: list[int] = field(default_factory=list)
    start: int = END
    size: int = 0
    left: int = FREE
    right: int = FREE
    child: int = FREE
    color: int = 1

    def encode(self):
        raw = bytearray(self.template)
        pack_into("<BBIII", raw, 66, self.kind, self.color, self.left, self.right, self.child)
        pack_into("<IQ", raw, 116, self.start, self.size)
        return raw


def collect(doc, selected, root):
    original_directory = doc.standard(int.from_bytes(doc.data[48:52], "little"))
    entries = [Entry("Root Entry", 5, original_directory[:128])]
    promoted = doc.tree(selected)
    if NAME_MAP not in promoted and NAME_MAP in root:
        promoted[NAME_MAP] = root[NAME_MAP]
    if PROPERTIES not in promoted:
        raise ValueError("The selected Outlook item has no message property stream.")

    def copy(parent, tree):
        entries[parent].children = []
        for name, index in tree.items():
            row = doc.entries[index]
            kind = row[1]
            if kind not in (1, 2):
                raise ValueError("The exported item contains an unsupported storage entry.")
            template = original_directory[index * 128:(index + 1) * 128]
            content = doc.stream(index) if kind == 2 else b""
            if parent == 0 and name == PROPERTIES:
                if len(content) < 24 or (len(content) - 24) % 16:
                    raise ValueError("The embedded Outlook property stream is incomplete.")
                content = content[:24] + bytes(8) + content[24:]
            child = len(entries)
            entries.append(Entry(name, kind, template, content))
            entries[parent].children.append(child)
            if kind == 1:
                copy(child, doc.tree(index))

    copy(0, promoted)
    for entry in entries:
        if not entry.children:
            continue
        ordered = sorted(entry.children, key=lambda i: (
            len(entries[i].name.encode("utf-16le")), entries[i].name.upper()))
        deepest = len(ordered).bit_length() - 1

        def link(lo, hi, depth=0):
            if lo == hi:
                return FREE
            mid = (lo + hi) // 2
            index = ordered[mid]
            node = entries[index]
            node.left = link(lo, mid, depth + 1)
            node.right = link(mid + 1, hi, depth + 1)
            node.color = int(depth == 0 or depth < deepest)
            return index

        entry.child = link(0, len(ordered))
    return entries


def serialize(entries):
    sectors = bytearray()
    allocation = []
    mini_data = bytearray()
    mini_fat = []

    def append_chain(raw, data, table, unit):
        count = units(len(raw), unit)
        if not count:
            return END
        start = len(table)
        data.extend(raw)
        data.extend(bytes(count * unit - len(raw)))
        table.extend(range(start + 1, start + count))
        table.append(END)
        return start

    for entry in entries[1:]:
        if entry.kind != 2:
            entry.start = 0
            continue
        entry.size = len(entry.content)
        if entry.size < CUTOFF:
            entry.start = append_chain(entry.content, mini_data, mini_fat, MINI)
        else:
            entry.start = append_chain(entry.content, sectors, allocation, SECTOR)
    entries[0].size = len(mini_data)
    entries[0].start = append_chain(mini_data, sectors, allocation, SECTOR)

    mini_sectors = units(len(mini_fat), SECTOR // 4)
    mini_fat.extend([FREE] * (mini_sectors * (SECTOR // 4) - len(mini_fat)))
    mini_start = append_chain(pack(f"<{len(mini_fat)}I", *mini_fat), sectors, allocation, SECTOR)
    directory = b"".join(entry.encode() for entry in entries)
    directory_start = append_chain(directory, sectors, allocation, SECTOR)

    data_count = len(allocation)
    fat_count = difat_count = 0
    while True:
        fats = units(data_count + fat_count + difat_count, SECTOR // 4)
        difats = units(max(0, fats - 109), SECTOR // 4 - 1)
        if (fats, difats) == (fat_count, difat_count):
            break
        fat_count, difat_count = fats, difats
    fat_ids = list(range(data_count, data_count + fat_count))
    difat_ids = list(range(data_count + fat_count, data_count + fat_count + difat_count))
    allocation.extend([FAT] * fat_count + [DIFAT] * difat_count)
    allocation.extend([FREE] * (fat_count * (SECTOR // 4) - len(allocation)))
    sectors.extend(pack(f"<{len(allocation)}I", *allocation))
    capacity = SECTOR // 4 - 1
    for i in range(difat_count):
        chunk = fat_ids[109 + i * capacity:109 + (i + 1) * capacity]
        next_sector = difat_ids[i + 1] if i + 1 < difat_count else END
        sectors.extend(pack("<128I", *chunk, *([FREE] * (capacity - len(chunk))), next_sector))

    header = bytearray(SECTOR)
    header[:8] = OLE
    pack_into("<5H", header, 24, 0x003E, 3, 0xFFFE, 9, 6)
    pack_into("<9I", header, 40, 0, fat_count, directory_start, 0, CUTOFF, mini_start,
              mini_sectors, difat_ids[0] if difat_ids else END, difat_count)
    initial_fats = fat_ids[:109]
    pack_into("<109I", header, 76, *initial_fats, *([FREE] * (109 - len(initial_fats))))
    return bytes(header) + sectors


def original_task(raw, position):
    doc = Compound(raw)
    root = doc.tree(0)
    if doc.prop(root, "001A").startswith("IPM.Task"):
        if position != 0:
            raise ValueError("The original task is missing from this export.")
        return raw, doc.prop(root, "0037")
    attachment = root.get(f"__attach_version1.0_#{position:08X}")
    selected = doc.tree(attachment).get("__substg1.0_3701000D") if attachment is not None else None
    if selected is None:
        raise ValueError("The original task is missing from this export.")
    task = doc.tree(selected)
    if not doc.prop(task, "001A").startswith("IPM.Task"):
        raise ValueError("The selected item is not an Outlook task.")
    return serialize(collect(doc, selected, root)), doc.prop(task, "0037")
