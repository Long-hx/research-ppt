"""Read slide text in presentation order, with opt-in speaker notes. No writes."""
import argparse
import json
import posixpath
import sys
import zipfile
from pathlib import Path
from urllib.parse import unquote, urlsplit
from xml.etree import ElementTree as ET

MAX_PART = 32 * 1024 * 1024


def local(name):
    return name.rsplit("}", 1)[-1]


def xml(archive, name):
    part = archive.getinfo(name)
    if part.file_size > MAX_PART:
        raise ValueError(f"XML 部件过大，未读取 {name}")
    raw = archive.read(part)
    if b"<!DOCTYPE" in raw.replace(b"\0", b""):
        raise ValueError(f"不支持含 DTD 的部件 {name}")
    return ET.fromstring(raw)


def relationships(archive, part):
    folder, label = posixpath.split(part)
    path = posixpath.join(folder, "_rels", label + ".rels")
    if path not in archive.NameToInfo:
        return {}
    result = {}
    for rel in xml(archive, path):
        target = urlsplit(rel.get("Target", ""))
        if rel.get("TargetMode", "").lower() == "external" or target.scheme or target.netloc:
            continue
        path = posixpath.normpath(posixpath.join(folder, unquote(target.path))).lstrip("/")
        if path == ".." or path.startswith("../"):
            raise ValueError("发现异常包内路径")
        result[rel.attrib["Id"]] = (rel.attrib["Type"].rsplit("/", 1)[-1], path)
    return result


def text_blocks(doc, notes=False):
    """One entry per drawing paragraph. Skip notes-page furniture."""
    excluded = {"dt", "sldNum", "ftr", "hdr", "sldImg"} if notes else set()
    blocks = []
    for element in doc.iter():
        if local(element.tag) not in {"sp", "cxnSp", "tc"}:
            continue
        if any(ph.get("type") in excluded for ph in element.findall(".//{*}ph")):
            continue
        for p in element.findall("./{*}txBody/{*}p"):
            text = "".join(
                "\n" if local(node.tag) == "br" else (node.text or "")
                for node in p.iter() if local(node.tag) in {"t", "br"}
            ).strip()
            if text:
                blocks.append(text)
    return blocks


def selected_pages(spec, total):
    if spec is None:
        return set(range(1, total + 1))
    result = set()
    for item in spec.split(","):
        pair = item.strip().split("-", 1)
        start, end = int(pair[0]), int(pair[-1])
        if not 1 <= start <= end <= total:
            raise ValueError(f"页码范围应在 1 到 {total} 之间")
        result.update(range(start, end + 1))
    return result


def inspect(archive, with_notes=False, pages=None):
    pres = "ppt/presentation.xml"
    ids = xml(archive, pres).findall("./{*}sldIdLst/{*}sldId")
    if not ids:
        raise ValueError("未发现幻灯片列表")
    links = relationships(archive, pres)
    requested = selected_pages(pages, len(ids))
    rows = []
    for number, entry in enumerate(ids, 1):
        if number not in requested:
            continue
        rid = next((v for k, v in entry.attrib.items() if k.endswith("}id")), None)
        if rid not in links or links[rid][0] != "slide":
            raise ValueError(f"第 {number} 页引用缺失")
        part = links[rid][1]
        slide = xml(archive, part)
        blocks = text_blocks(slide)
        row = {
            "page": number,
            "hidden": slide.get("show", "1").lower() in ("0", "false", "off"),
            "text": blocks,
            "embedded_images": sum(
                any(k.endswith("}embed") for k in blip.attrib)
                for blip in slide.iter() if local(blip.tag) == "blip"
            ),
            "tables": len(slide.findall(".//{*}tbl")),
            "charts": len(slide.findall(".//{*}chart")),
        }
        if with_notes:
            target = next((dst for typ, dst in relationships(archive, part).values()
                           if typ == "notesSlide"), None)
            row["notes"] = text_blocks(xml(archive, target), notes=True) if target else []
        rows.append(row)
    return {"total_pages": len(ids), "pages": rows}


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("pptx", type=Path)
    parser.add_argument("--notes", action="store_true", help="第二轮读取演讲者备注")
    parser.add_argument("--pages", help="原始页码，如 2,4-6")
    args = parser.parse_args()
    try:
        with zipfile.ZipFile(args.pptx) as archive:
            result = inspect(archive, args.notes, args.pages)
    except (OSError, KeyError, ValueError, ET.ParseError, zipfile.BadZipFile,
            RuntimeError, NotImplementedError) as exc:
        parser.error(f"无法读取所选内容 {exc}")
    sys.stdout.buffer.write((json.dumps(result, ensure_ascii=False, indent=2) + "\n").encode("utf-8"))


if __name__ == "__main__":
    main()
