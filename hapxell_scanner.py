"""Read-only last-row worker. Keep imports independent of Qt and pandas."""
import csv
import hashlib
import json
from pathlib import Path
import posixpath
import re
import sys
from xml.etree import ElementTree as ET
from zipfile import ZipFile


def _parts(book):
    sheet = ET.fromstring(book.read("xl/workbook.xml")).find("{*}sheets/{*}sheet")
    rid = next(v for k, v in sheet.attrib.items() if k.endswith("}id"))
    parts = {}
    for rel in ET.fromstring(book.read("xl/_rels/workbook.xml.rels")):
        if rel.get("TargetMode") == "External":
            continue
        path = posixpath.normpath(posixpath.join("xl", rel.get("Target"))).lstrip("/")
        if rel.get("Id") == rid:
            parts["sheet"] = path
        if rel.get("Type", "").endswith("/sharedStrings"):
            parts["strings"] = path
    return parts


def is_large(path):
    suffix = path.suffix.lower()
    if suffix in (".xlsx", ".xlsm"):
        with ZipFile(path) as book:
            parts = _parts(book)
            return sum(book.getinfo(p).file_size for p in parts.values()) >= 20 * 1024**2
    return suffix == ".csv" and path.stat().st_size >= 20 * 1024**2


def _items(stream, parent, child):
    # Detach processed elements so memory does not grow with the number of rows.
    container = None
    for event, node in ET.iterparse(stream, events=("start", "end")):
        name = node.tag.rsplit("}", 1)[-1]
        if event == "start" and name == parent:
            container = node
        elif event == "end" and container is not None:
            if name == parent:
                return
            if name == child:
                yield node
                container.remove(node)
                node.clear()


def _text_present(node):
    return any((t.text or "").strip() for t in node.iterfind("{*}t")) or any(
        (t.text or "").strip() for t in node.iterfind("{*}r/{*}t")
    )


def _present(row, blanks):
    for cell in row.iterfind("{*}c"):
        if cell.get("t") == "inlineStr":
            inline = cell.find("{*}is")
            if inline is not None and _text_present(inline):
                return True
        else:
            value = (cell.findtext("{*}v") or "").strip()
            if value and (cell.get("t") != "s" or int(value) not in blanks):
                return True
    return False


def _tail_candidate(book, part, blanks):
    # Inspect a bounded tail of ordinary Excel XML, retaining namespace declarations.
    # Non-standard structures and long blank tails use the full streaming parser.
    with book.open(part) as stream:
        head = stream.read(65536)
        root = re.search(rb"<worksheet\b[^>]*>", head)
        if not root or b"<sheetData>" not in head:
            return None
        tail = head
        while chunk := stream.read(1024 * 1024):
            if b"<!" in tail[-1:] + chunk or b"<!" in head:
                return None
            tail = tail[-1024 * 1024:] + chunk
    end = tail.rfind(b"</sheetData>")
    if end < 0 or b"<!" in tail:
        return None
    start = tail.rfind(b"<row ", 0, end)
    if start < 0:
        return None
    try:
        wrapper = ET.fromstring(root.group() + tail[start:end] + b"</worksheet>")
        if len(wrapper) == 1 and _present(wrapper[0], blanks):
            return int(wrapper[0].attrib["r"])
    except (ET.ParseError, KeyError, ValueError):
        pass
    return None


def excel_last(path, header):
    with ZipFile(path) as book:
        parts = _parts(book)
        blanks = set()
        if "strings" in parts:
            with book.open(parts["strings"]) as stream:
                blanks = {i for i, item in enumerate(_items(stream, "sst", "si"))
                          if not _text_present(item)}
        part = parts["sheet"]
        candidate = _tail_candidate(book, part, blanks)
        if candidate is not None:
            return candidate if candidate > header else None
        last = None
        number = 0
        with book.open(part) as stream:
            for row in _items(stream, "sheetData", "row"):
                number = int(row.get("r", number + 1))
                if number > header and _present(row, blanks):
                    last = number
        return last


def csv_last(path, header):
    with path.open("rb") as stream:
        bom = stream.read(4)
    utf16 = bom.startswith((b"\xff\xfe", b"\xfe\xff")) and not bom.startswith(b"\xff\xfe\x00\x00")
    for encoding in (("utf-16",) if utf16 else ("utf-8-sig", "cp949")):
        try:
            with path.open(encoding=encoding, newline="") as stream:
                delimiter = ","
                if utf16:
                    first = stream.readline()
                    stream.seek(0)
                    if first.count("\t") > first.count(","):
                        delimiter = "\t"
                last = None
                reader = csv.reader(stream, delimiter=delimiter, strict=True)
                for n, row in enumerate(reader, 1):
                    if n > header and any(value.strip() for value in row):
                        last = n
                return last
        except UnicodeError:
            if encoding != "utf-8-sig":
                raise


def main(args):
    path, header, dest = Path(args[0]), int(args[1]), Path(args[2])
    before = path.stat()
    last = (csv_last if path.suffix.lower() == ".csv" else excel_last)(path, header)
    with path.open("rb") as stream:
        digest = hashlib.file_digest(stream, "sha256").hexdigest()
    after = path.stat()
    if (before.st_ino, before.st_mtime_ns, before.st_size) != (after.st_ino, after.st_mtime_ns, after.st_size):
        raise ValueError("원본 변경")
    with dest.open("x", encoding="ascii") as stream:
        json.dump([digest, last], stream)


if __name__ == "__main__":
    main(sys.argv[1:])
