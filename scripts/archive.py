#!/usr/bin/env python3
"""Build a local edition of the four Tencent Docs exports using Python's standard library."""

import argparse
from collections import Counter, defaultdict
from hashlib import file_digest, sha256
from html import escape
import json
from os import link
import re
from pathlib import Path, PurePosixPath
from shutil import copyfile, copyfileobj
from tempfile import NamedTemporaryFile
from xml.etree import ElementTree as ET
from zipfile import ZipFile

ROOT = Path(__file__).resolve().parents[1]
VOLUMES = {
    "1": ("第一卷", "元素法典——Novel AI 元素魔法全收录.docx"),
    "1-5": ("第一点五卷", "元素法典第一点五卷——Novel AI 元素魔法全收录.docx"),
    "2": ("第二卷", "元素法典 第二卷——Novel AI 元素魔法全收录.docx"),
    "2-5": ("第二点五卷", "元素法典 第二点五卷——Novel AI 元素魔法全收录.docx"),
}
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
W14 = "{http://schemas.microsoft.com/office/word/2010/wordml}"
W15 = "{http://schemas.microsoft.com/office/word/2012/wordml}"
V = "{urn:schemas-microsoft-com:vml}"
VISUAL = {W + "drawing", W + "pict"}
FORMATTING = {"bold": "b", "italic": "i", "strike": "strike", "underline": "u"}


def digest(path):
    with path.open("rb") as handle:
        return file_digest(handle, "sha256").hexdigest()


def write_json(path, value):
    path.write_text(json.dumps(value, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")


def package_xml(package, name):
    return ET.fromstring(package.read(name)) if name in package.namelist() else ET.Element("absent")


def ingest(source):
    originals = ROOT / "originals"
    originals.mkdir(exist_ok=True)
    for _, name in VOLUMES.values():
        incoming, stored = source / name, originals / name
        if stored.exists():
            if digest(stored) != digest(incoming):
                raise ValueError(f"Stored original differs: {name}")
            continue
        with NamedTemporaryFile(dir=originals) as destination, incoming.open("rb") as handle:
            copyfileobj(handle, destination)
            destination.flush()
            staged = Path(destination.name)
            if digest(staged) != digest(incoming):
                raise ValueError(f"Copy failed fixity check: {name}")
            try:
                link(staged, stored)
            except FileExistsError:
                if digest(stored) != digest(staged):
                    raise ValueError(f"Stored original differs: {name}") from None


def extract(package, volume, title, name, path):
    failures = Counter()
    rels = {rel.get("Id"): rel.get("Target") for rel in package_xml(
        package, "word/_rels/document.xml.rels"
    ) if rel.get("TargetMode") != "External"}
    style_root = package_xml(package, "word/styles.xml")
    levels = {
        style.get(W + "styleId"): int(outline.get(W + "val")) + 1
        for style in style_root
        if (outline := style.find(f"{W}pPr/{W}outlineLvl")) is not None
    }
    media, media_files = {}, {}
    media_bytes = {}
    for item in package.infolist():
        if not item.filename.startswith("word/media/") or item.is_dir():
            continue
        data = package.read(item)
        media_id = sha256(data).hexdigest()
        suffix = PurePosixPath(item.filename).suffix.lower()
        filename = media_id + suffix
        media[item.filename] = filename
        media_bytes[filename] = data
        media_files[item.filename] = {"file": filename, "sha256": media_id, "bytes": len(data)}

    references = defaultdict(lambda: defaultdict(list))

    def inline(element, block, collect=True):
        result = []
        for child in element:
            tag = child.tag
            if tag == W + "t":
                result.append({"text": child.text or ""})
            elif tag in (W + "tab", W + "br", W + "cr", W + "noBreakHyphen", W + "softHyphen"):
                result.append({"text": {W + "tab": "\t", W + "noBreakHyphen": "\u2011",
                                        W + "softHyphen": "\u00ad"}.get(tag, "\n")})
            elif tag in VISUAL:
                image_refs = [n.get(R + "embed") for n in child.iter(A + "blip")]
                image_refs += [n.get(R + "id") for n in child.iter(V + "imagedata")]
                description = next((e.get("descr") or e.get("title") or "" for e in child.iter()
                                    if isinstance(e.tag, str) and e.tag.endswith("}docPr")), "")
                for rid in image_refs:
                    target = rels.get(rid, "")
                    member = target.lstrip("/") if target.startswith("/") else "word/" + target
                    if member in media:
                        result.append({"image": media[member], "alt": description, "part": member})
                    else:
                        failures["unresolvedImageReferences"] += 1
                for textbox in child.iter(W + "txbxContent"):
                    for i, paragraph in enumerate(textbox.iter(W + "p")):
                        if i:
                            result.append({"text": "\n"})
                        offset = sum(len(item.get("text", "")) for item in result)
                        for item in inline(paragraph, block, collect):
                            if "marker" in item:
                                item["offset"] += offset
                            result.append(item)
                if not image_refs:
                    failures["drawingsWithoutImageReference"] += 1
            elif tag in (W + "commentRangeStart", W + "commentRangeEnd", W + "commentReference"):
                if collect:
                    category = {W + "commentRangeStart": "start", W + "commentRangeEnd": "end", W + "commentReference": "reference"}[tag]
                    comment = child.get(W + "id")
                    offset = sum(len(item.get("text", "")) for item in result)
                    result.append({"marker": comment, "role": category, "offset": offset})
            elif tag not in (W + "pPr", W + "rPr", W + "del"):
                contents = inline(child, block, collect)
                offset = sum(len(item.get("text", "")) for item in result)
                for item in contents:
                    if "marker" in item:
                        item["offset"] += offset
                if tag == W + "r":
                    props = child.find(W + "rPr")
                    if props is not None:
                        marks = [mark for mark, word in FORMATTING.items()
                                 if (prop := props.find(W + word)) is not None
                                 and prop.get(W + "val") not in ("0", "false", "none", "off")]
                        if marks:
                            for item in contents:
                                if "text" in item:
                                    item["marks"] = marks
                result.extend(contents)
        return result

    def block_record(element, block, collect=True):
        if element.tag == W + "tbl":
            return {"id": block, "type": "table", "rows": [
                [[block_record(p, f"{block}-r{ri}-c{ci}-p{pi}", collect)
                  for pi, p in enumerate(cell, 1) if p.tag in (W + "p", W + "tbl")]
                 for ci, cell in enumerate(row.findall(W + "tc"), 1)]
                for ri, row in enumerate(element.findall(W + "tr"), 1)
            ]}
        if element.tag != W + "p":
            failures["unhandledBodyElements"] += 1
            return {"type": "unhandled", "id": block, "xml": ET.tostring(element, encoding="unicode")}
        spans = inline(element, block, collect)
        for span in spans:
            if "marker" in span:
                references[span["marker"]][span["role"]].append({"block": block, "offset": span["offset"]})
        text = "".join(s.get("text", "") for s in spans)
        style = element.find(f"{W}pPr/{W}pStyle")
        direct_outline = element.find(f"{W}pPr/{W}outlineLvl")
        level = int(direct_outline.get(W + "val")) + 1 if direct_outline is not None else (
            levels.get(style.get(W + "val")) if style is not None else None)
        record = {"id": block, "type": "paragraph", "text": text, "spans": spans}
        if level and level <= 6 and text.strip():
            record.update(type="heading", level=level)
        if collect and re.match(r"^\s*编者注\s*[0-9]*\s*[:：]", text):
            record["editorNote"] = True
        return record

    body = package_xml(package, "word/document.xml").find(W + "body")
    blocks = [block_record(element, f"p{i:04}") for i, element in enumerate(body, 1)
              if element.tag != W + "sectPr"]
    comments_xml = package_xml(package, "word/comments.xml")
    extended = {element.get(W15 + "paraId"): element.attrib for element in
                package_xml(package, "word/commentsExtended.xml")}
    comment_ids = {paragraph.get(W14 + "paraId"): comment.get(W + "id") for comment in comments_xml
                   for paragraph in comment.findall(W + "p") if paragraph.get(W14 + "paraId")}
    comments = []
    for comment in comments_xml:
        comment_id = comment.get(W + "id")
        paragraphs = comment.findall(W + "p")
        info = next((extended[pid] for p in reversed(paragraphs)
                     if (pid := p.get(W14 + "paraId")) in extended), {})
        comments.append({
            "id": comment_id, "author": comment.get(W + "author"), "date": comment.get(W + "date"),
            "repliesTo": comment_ids.get(info.get(W15 + "paraIdParent")),
            "resolved": info.get(W15 + "done") == "1",
            "locations": dict(references.get(comment_id, {})),
            "blocks": [block_record(paragraph, f"note-{comment_id}-p{i}", False)
                       for i, paragraph in enumerate(paragraphs, 1)],
        })
    headers = {
        item: ["".join(el.text or "" for el in p.iter(W + "t"))
               for p in package_xml(package, item).iter(W + "p")]
        for item in package.namelist() if item.startswith(("word/header", "word/footer")) and item.endswith(".xml")
    }
    manifest = {"volume": volume, "title": title, "filename": name, "bytes": path.stat().st_size,
                "sha256": digest(path), "edition": "20221120",
                "bodyBlocks": len(blocks), "headings": sum(b["type"] == "heading" for b in blocks),
                "mediaMembers": len(media_files), "comments": len(comments),
                "editorNoteMarkers": sum(block.get("editorNote", False) for block in blocks),
                "stats": dict(failures)}
    return {"schema": 1, "source": manifest, "blocks": blocks, "comments": comments,
            "runningText": headers, "media": media_files}, media_bytes


def layout(title, content, navigation="", notes=""):
    return f"""<!doctype html>
<html lang="zh-CN"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width">
<meta name="robots" content="noindex,nofollow"><title>{escape(title)}</title>
<link rel="stylesheet" href="edition.css"></head>
<body><header><a href="index.html">元素法典 · 中文转录</a></header>
<div class="layout"><nav aria-label="卷目与章节">{navigation}</nav>
<main><h1>{escape(title)}</h1>{content}</main>{notes}</div></body></html>
"""


def render_block(block):
    block_id = escape(block["id"], quote=True)
    if block["type"] == "table":
        rows = "".join("<tr>" + "".join("<td>" + "".join(map(render_block, cell)) + "</td>"
                                       for cell in row) + "</tr>" for row in block["rows"])
        return f'<div class="table"><table id="{block_id}">{rows}</table></div>'
    if "spans" not in block:
        return ""
    if not block["spans"]:
        return f'<p id="{block_id}" hidden></p>'
    chunks = []
    for span in block["spans"]:
        if "text" in span:
            value = escape(span["text"])
            for mark, tag in (("bold", "strong"), ("italic", "em"), ("strike", "s"), ("underline", "u")):
                if mark in span.get("marks", []):
                    value = f"<{tag}>{value}</{tag}>"
            chunks.append(value)
        elif "image" in span:
            image = span["image"]
            if Path(image).suffix in {".png", ".jpg", ".jpeg", ".gif", ".webp", ".bmp", ".avif"}:
                chunks.append(f'<img loading="lazy" src="media/{image}" alt="{escape(span["alt"], quote=True)}">')
            else:
                chunks.append(f'<a href="media/{image}">原始插图文件</a>')
        elif span["role"] == "reference":
            key = escape(span["marker"], quote=True)
            chunks.append(f'<sup><a href="#note-{key}">〔批注 {key}〕</a></sup>')
    tag = "h" + str(min(block["level"] + 1, 6)) if block["type"] == "heading" else "p"
    return f'<{tag} id="{block_id}">{"".join(chunks)}</{tag}>'


def volume_nav(edition):
    options = []
    for volume, (title, _) in VOLUMES.items():
        current = volume == edition["source"]["volume"]
        entries = []
        if current:
            for block in edition["blocks"]:
                if block["type"] == "heading":
                    label = escape(block["text"].strip())
                    entries.append(f'<li class="level-{block["level"]}"><a href="#{block["id"]}">{label}</a></li>')
        active = ' aria-current="page"' if current else ""
        options.append(f'<li><a href="volume-{volume}.html"{active}>{title}</a>'
                       + (f'<ol>{"".join(entries)}</ol>' if entries else "") + '</li>')
    return "<ol>" + "".join(options) + "</ol>"


def volume_notes(comments, blocks):
    entries = []
    for note in comments:
        key = escape(note["id"], quote=True)
        author = escape(note["author"] or "未署名")
        date = escape(note["date"] or "")
        links = note["locations"].get("reference", []) or note["locations"].get("start", [])
        anchor = f'<a href="#{links[0]["block"]}">原文位置</a>' if links else ""
        reply = f'<a href="#note-{escape(note["repliesTo"], quote=True)}">回复</a>' if note["repliesTo"] else ""
        entries.append(f'<section id="note-{key}"><h3>批注 {key} · {author}</h3><small>{date} {anchor} {reply}</small>'
                       + "".join(map(render_block, note["blocks"])) + "</section>")
    notes = ""
    if entries:
        notes = '<details open><summary>Word 批注</summary>' + "".join(entries) + "</details>"
    chapter = "卷首"
    markers = []
    for block in blocks:
        if block["type"] == "heading":
            chapter = block["text"].strip()
        if block.get("editorNote"):
            markers.append(f'<li><a href="#{block["id"]}">{escape(chapter)} · {block["id"]}</a></li>')
    if markers:
        notes += '<details><summary>文内编者注</summary><ul>' + "".join(markers) + "</ul></details>"
    return '<aside aria-label="原件批注">' + notes + "</aside>" if notes else ""


def without_word_comments(block):
    if "spans" in block:
        block["spans"] = [span for span in block["spans"] if "marker" not in span]
    for row in block.get("rows", []):
        for cell in row:
            for child in cell:
                without_word_comments(child)


def build(originals, out, *, include_word_comments=True):
    editions = []
    for volume, (title, filename) in VOLUMES.items():
        path = originals / filename
        with ZipFile(path) as package:
            if not package.getinfo("word/document.xml"):
                raise ValueError(f"Missing main content: {filename}")
            edition, media = extract(package, volume, title, filename, path)
        if edition["source"]["stats"].get("unresolvedImageReferences"):
            raise ValueError(f"Cannot resolve all inline images in {filename}")
        if not include_word_comments:
            edition["comments"] = []
            for block in edition["blocks"]:
                without_word_comments(block)
        editions.append((edition, media))
    out.mkdir(parents=True, exist_ok=True)
    (out / "media").mkdir(exist_ok=True)
    for edition, media in editions:
        source = edition["source"]
        volume = source["volume"]
        for filename, data in media.items():
            (out / "media" / filename).write_bytes(data)
        write_json(out / f"volume-{volume}.json", edition)
        paragraphs = "\n".join(map(render_block, edition["blocks"]))
        (out / f"volume-{volume}.html").write_text(layout(
            source["title"], '<p class="edition">20221120 · 中文转录 · 段号与 DOCX 顺序对应</p>' + paragraphs,
            volume_nav(edition), volume_notes(edition["comments"], edition["blocks"])), encoding="utf-8")
    links = "".join(f'<li><a href="volume-{v}.html">{title}</a></li>' for v, (title, _) in VOLUMES.items())
    label = "本地校勘版" if include_word_comments else "公开阅读版"
    attribution = "<p>四卷中文 DOCX 转录 · " + label + " · 底本署名：元素法典制作委员会</p>"
    (out / "index.html").write_text(layout("元素法典", attribution + "<ul>" + links + "</ul>"), encoding="utf-8")
    copyfile(ROOT / "scripts/edition.css", out / "edition.css")
    return [edition["source"] for edition, _ in editions]


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--source", type=Path, help="Import byte-identical local originals before building")
    parser.add_argument("--originals", type=Path, default=ROOT / "originals")
    parser.add_argument("--check", action="store_true", help="Compare a fresh extraction to the tracked manifest")
    args = parser.parse_args()
    if args.source:
        if args.originals != ROOT / "originals":
            parser.error("--source imports into originals/; omit --originals")
        ingest(args.source)
    results = build(args.originals, ROOT / "local")
    manifest = ROOT / "docs/originals.json"
    if args.check:
        if results != json.loads(manifest.read_text(encoding="utf-8")):
            raise SystemExit("Originals or extraction differ from the tracked manifest")
    else:
        write_json(ROOT / "local/manifest.json", results)
    print(json.dumps(results, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
