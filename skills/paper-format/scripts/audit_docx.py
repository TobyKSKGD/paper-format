#!/usr/bin/env python3
"""Read-only DOCX package inventory. Output JSON to stdout; never edit inputs."""

import argparse
import base64
import hashlib
import json
import re
import struct
import sys
import zipfile
from collections import Counter
from pathlib import Path
from xml.etree import ElementTree as ET


W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R = "http://schemas.openxmlformats.org/package/2006/relationships"
W15 = "http://schemas.microsoft.com/office/word/2012/wordml"
NS = {"w": W, "r": R, "w15": W15}
REVISION_TAGS = (
    "ins", "del", "moveFrom", "moveTo", "pPrChange", "rPrChange", "tblPrChange",
    "tblGridChange", "trPrChange", "tcPrChange", "sectPrChange", "numberingChange",
    "cellIns", "cellDel", "cellMerge",
)


def digest(data):
    return hashlib.sha256(data).hexdigest()


def local(tag):
    return tag.rsplit("}", 1)[-1]


def properties(root):
    if root is None:
        return None
    result = []
    for node in root:
        value = "".join(node.itertext())
        item = {"name": node.get("name", local(node.tag)), "value": value,
                "attributes": {local(k): v for k, v in node.attrib.items()}}
        # Base64 is only interpreted when it actually decodes to JSON; never assume
        # an opaque identifier identifies a particular person or product account.
        try:
            decoded = base64.b64decode(value, validate=True).decode("utf-8")
            item["decoded_json"] = json.loads(decoded)
        except (ValueError, UnicodeError):
            pass
        result.append(item)
    return result


HAN = r"[\u3400-\u4dbf\u4e00-\u9fff\uf900-\ufaff\U00020000-\U0002ffff]"
LATIN_DIGIT = r"[A-Za-z0-9Ａ-Ｚａ-ｚ０-９]"
GAP = r"[ \u00a0\u2000-\u200a\u202f\u3000]+"
TEXT_BREAKS = {f"{{{W}}}{tag}" for tag in (
    "tab", "br", "cr", "p", "drawing", "object", "fldChar", "sym", "pict", "ptab",
)}
TEXT_CHECKS = {
    "mixed_spacing": re.compile(
        rf"(?<={HAN}){GAP}(?={LATIN_DIGIT})|(?<={LATIN_DIGIT}){GAP}(?={HAN})"
    ),
    "markdown": re.compile(
        r"^ *(?:#{1,6} |[-*+] |```|~~~|> )|\*\*[^*\n]+\*\*|__[^_\n]+__|"
        r"`[^`\n]+`|\[[^\]\n]+\]\([^)\n]+\)|^ *\|? *:?-{3,}:? *\|",
        re.MULTILINE,
    ),
}


def paragraph_text(node):
    """Join adjacent runs without joining separate lines or nested text boxes."""
    for child in node:
        if child.tag == f"{{{W}}}t":
            yield child.text or ""
        elif child.tag in TEXT_BREAKS:
            yield "\n"
        else:
            yield from paragraph_text(child)


def review_text(parts):
    # Report locations only. A candidate can be intentional, e.g. quoted syntax.
    findings = []
    for name, root in parts.items():
        if not re.fullmatch(r"word/(document|header\d*|footer\d*|footnotes|endnotes)\.xml", name):
            continue
        for number, paragraph in enumerate(root.iter(f"{{{W}}}p"), 1):
            text = "".join(paragraph_text(paragraph))
            for kind, pattern in TEXT_CHECKS.items():
                count = sum(1 for _ in pattern.finditer(text))
                if count:
                    findings.append({"part": name, "paragraph": number, "kind": kind, "count": count})
    return findings


def read_package(path, template=None):
    path = path.resolve()
    raw = path.read_bytes()
    st = path.stat()
    report = {
        "scope": "Read-only structural inventory; cached metadata may be stale. "
                 "Does not prove complete editing history, absence of AI, hidden data, or compliance.",
        "file": {"path": str(path), "size_bytes": len(raw), "sha256": digest(raw),
                 "modified_epoch": st.st_mtime},
        "parse_errors": [],
    }
    with zipfile.ZipFile(path) as z:
        infos = z.infolist()
        names = [i.filename for i in infos]
        if "word/document.xml" not in names:
            raise ValueError("Not a DOCX: missing word/document.xml")
        roots = {}
        for name in names:
            if name.endswith((".xml", ".rels")):
                try:
                    roots[name] = ET.fromstring(z.read(name))
                except ET.ParseError as exc:
                    report["parse_errors"].append({"part": name, "error": str(exc)})
        report["properties"] = {name: properties(roots.get(name)) for name in
                                ("docProps/core.xml", "docProps/app.xml", "docProps/custom.xml")}
        report["parts"] = [{"path": i.filename, "bytes": i.file_size,
                            "zip_timestamp": list(i.date_time), "sha256": digest(z.read(i))}
                           for i in infos]
        if template is not None:
            with zipfile.ZipFile(template) as t:
                template_names = set(t.namelist())
                report["template_part_comparison"] = {
                    name: digest(z.read(name)) == digest(t.read(name))
                    for name in ("docProps/core.xml", "docProps/app.xml", "docProps/custom.xml",
                                 "word/comments.xml", "word/commentsExtended.xml", "word/people.xml")
                    if name in names and name in template_names
                }
        word_roots = {name: root for name, root in roots.items()
                      if name.startswith("word/") and name.endswith(".xml")}
        report["text_review"] = review_text(word_roots)
        anchors = set()
        for root in word_roots.values():
            for tag in ("commentRangeStart", "commentRangeEnd", "commentReference"):
                anchors.update(el.get(f"{{{W}}}id") for el in root.iter(f"{{{W}}}{tag}"))
        comments = roots.get("word/comments.xml")
        report["comments"] = []
        if comments is not None:
            for c in comments.findall("w:comment", NS):
                cid = c.get(f"{{{W}}}id")
                report["comments"].append({
                    "id": cid, "author": c.get(f"{{{W}}}author"),
                    "initials": c.get(f"{{{W}}}initials"), "date": c.get(f"{{{W}}}date"),
                    "text": "".join(t.text or "" for t in c.iter(f"{{{W}}}t")),
                    "has_word_xml_anchor_or_reference": cid in anchors,
                })
        extended = roots.get("word/commentsExtended.xml")
        report["extended_comments"] = [] if extended is None else [
            {local(k): v for k, v in el.attrib.items()} for el in extended]
        people = roots.get("word/people.xml")
        report["people"] = [] if people is None else [
            {"attributes": {local(k): v for k, v in el.attrib.items()},
             "presence": [{local(k): v for k, v in child.attrib.items()} for child in el]}
            for el in people.findall("w15:person", NS)]
        counts = Counter(local(el.tag) for root in word_roots.values() for el in root.iter()
                         if el.tag.startswith(f"{{{W}}}"))
        report["revision_element_counts"] = {tag: counts[tag] for tag in REVISION_TAGS}
        report["hidden_marker_counts"] = {tag: counts[tag] for tag in ("vanish", "webHidden")}
        settings = roots.get("word/settings.xml")
        report["settings"] = {}
        if settings is not None:
            for tag in ("trackRevisions", "documentProtection", "writeProtection", "updateFields",
                        "removePersonalInformation", "attachedTemplate", "rsidRoot", "rsid"):
                report["settings"][tag] = [{local(k): v for k, v in el.attrib.items()}
                                           for el in settings.iter(f"{{{W}}}{tag}")]
        report["external_relationships"] = []
        for name, root in roots.items():
            if name.endswith(".rels"):
                report["external_relationships"].extend(
                    {"part": name, **{local(k): v for k, v in el.attrib.items()}}
                    for el in root if el.get("TargetMode") == "External")
        document = roots.get("word/document.xml")
        report["fields"] = []
        report["bookmarks"] = []
        if document is not None:
            report["fields"] = [el.text or "" for el in document.iter(f"{{{W}}}instrText")]
            report["fields"].extend(el.get(f"{{{W}}}instr", "")
                                    for el in document.iter(f"{{{W}}}fldSimple"))
            report["bookmarks"] = [el.get(f"{{{W}}}name")
                                    for el in document.iter(f"{{{W}}}bookmarkStart")]
        report["media"] = []
        for name in names:
            if name.startswith("word/media/") and not name.endswith("/"):
                data = z.read(name)
                media = {"part": name, "bytes": len(data), "sha256": digest(data)}
                if data.startswith(b"\x89PNG\r\n\x1a\n") and len(data) >= 24:
                    media["png_dimensions"] = list(struct.unpack(">II", data[16:24]))
                report["media"].append(media)
        report["special_parts"] = [name for name in names if re.search(
            r"vbaProject|embeddings/|activeX/|thumbnail|customUI|signatures/", name, re.I)]
        report["custom_xml_parts"] = [name for name in names
                                      if name.startswith("customXml/") and name.endswith(".xml")]
    return report


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("docx", type=Path, help="DOCX to inspect without modifying it")
    parser.add_argument("--template", type=Path, help="Optional template for part-by-part comparison")
    args = parser.parse_args()
    try:
        json.dump(read_package(args.docx, args.template), sys.stdout, ensure_ascii=False, indent=2)
        print()
    except (OSError, ValueError, zipfile.BadZipFile, KeyError) as exc:
        print(f"DOCX audit failed: {exc}", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
