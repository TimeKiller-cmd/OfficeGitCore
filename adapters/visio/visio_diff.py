"""Read-only semantic diff adapter for Visio (.vsdx) diagrams."""

from __future__ import annotations

import argparse
import json
import posixpath
import sys
from pathlib import Path
from zipfile import ZipFile

from lxml import etree

VISIO_NS = "http://schemas.microsoft.com/office/visio/2012/main"
REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"


def _local(tag: str) -> str:
    return tag.rsplit("}", 1)[-1] if "}" in tag else tag


def _parse_xml(zf: ZipFile, member: str) -> etree._Element:
    parser = etree.XMLParser(resolve_entities=False, no_network=True)
    return etree.fromstring(zf.read(member), parser=parser)


def _load_vsdx(path: str | Path) -> dict[str, dict]:
    pages: dict[str, dict] = {}
    with ZipFile(path, "r") as zf:
        names = set(zf.namelist())
        if "visio/pages/pages.xml" not in names:
            return pages
        pages_xml = _parse_xml(zf, "visio/pages/pages.xml")
        rels_map: dict[str, str] = {}
        if "visio/pages/_rels/pages.xml.rels" in names:
            rels_xml = _parse_xml(zf, "visio/pages/_rels/pages.xml.rels")
            for rel in rels_xml:
                if _local(rel.tag) == "Relationship":
                    rid = rel.get("Id")
                    target = rel.get("Target", "")
                    if rid and target:
                        resolved = posixpath.normpath(posixpath.join("visio/pages", target))
                        rels_map[rid] = resolved

        for idx, page_el in enumerate(pages_xml, start=1):
            if _local(page_el.tag) != "Page":
                continue
            page_name = page_el.get("Name") or page_el.get("NameU") or f"Page-{idx}"
            rel_el = next((c for c in page_el if _local(c.tag) == "Rel"), None)
            rid = rel_el.get(f"{{{REL_NS}}}id") if rel_el is not None else None
            member = rels_map.get(rid or "")
            if not member or member not in names:
                continue
            page_xml = _parse_xml(zf, member)
            shapes: dict[str, dict] = {}
            for el in page_xml.iter():
                if _local(el.tag) != "Shape":
                    continue
                sid = el.get("ID")
                if not sid:
                    continue
                text_el = next((c for c in el if _local(c.tag) == "Text"), None)
                text = "".join(text_el.itertext()).strip() if text_el is not None else ""
                cells = {}
                for c in el:
                    if _local(c.tag) == "Cell" and c.get("N") in ("PinX", "PinY", "Width", "Height"):
                        cells[c.get("N")] = c.get("V", "")
                shapes[sid] = {
                    "name": el.get("Name") or el.get("NameU") or f"Shape-{sid}",
                    "text": text,
                    "pin_x": cells.get("PinX", ""),
                    "pin_y": cells.get("PinY", ""),
                }
            connects: dict[str, dict] = {}
            for el in page_xml.iter():
                if _local(el.tag) != "Connect":
                    continue
                from_sheet = el.get("FromSheet")
                from_cell = el.get("FromCell", "")
                to_sheet = el.get("ToSheet")
                if not from_sheet or not to_sheet:
                    continue
                edge = connects.setdefault(from_sheet, {"begin": None, "end": None})
                if "Begin" in from_cell:
                    edge["begin"] = to_sheet
                elif "End" in from_cell:
                    edge["end"] = to_sheet
            pages[page_name] = {"shapes": shapes, "connects": connects}
    return pages


def diff_visio(before_path: str | Path, after_path: str | Path) -> dict:
    before = _load_vsdx(before_path)
    after = _load_vsdx(after_path)
    changes: list[dict] = []

    for page_name in sorted(set(before) | set(after)):
        if page_name not in after:
            changes.append({"type": "page_deleted", "page": page_name, "confidence": "high", "evidence": "pages.xml"})
            continue
        if page_name not in before:
            changes.append({"type": "page_added", "page": page_name, "confidence": "high", "evidence": "pages.xml"})
            continue
        b_shapes = before[page_name]["shapes"]
        a_shapes = after[page_name]["shapes"]
        for sid in sorted(set(b_shapes) | set(a_shapes)):
            if sid not in a_shapes:
                changes.append({"type": "shape_deleted", "page": page_name, "shape_id": sid, "before": b_shapes[sid]["text"], "confidence": "high", "evidence": "shape_id"})
                continue
            if sid not in b_shapes:
                changes.append({"type": "shape_added", "page": page_name, "shape_id": sid, "after": a_shapes[sid]["text"], "confidence": "high", "evidence": "shape_id"})
                continue
            bs, as_ = b_shapes[sid], a_shapes[sid]
            if bs["text"] != as_["text"]:
                changes.append({
                    "type": "text_change",
                    "page": page_name,
                    "shape_id": sid,
                    "before": bs["text"],
                    "after": as_["text"],
                    "confidence": "high",
                    "evidence": "shape_text",
                })
            if (bs["pin_x"], bs["pin_y"]) != (as_["pin_x"], as_["pin_y"]):
                changes.append({
                    "type": "layout_move",
                    "page": page_name,
                    "shape_id": sid,
                    "before": {"pin_x": bs["pin_x"], "pin_y": bs["pin_y"]},
                    "after": {"pin_x": as_["pin_x"], "pin_y": as_["pin_y"]},
                    "confidence": "high",
                    "evidence": "pin_xy",
                })

        b_conn = before[page_name]["connects"]
        a_conn = after[page_name]["connects"]
        for cid in sorted(set(b_conn) | set(a_conn)):
            if b_conn.get(cid) != a_conn.get(cid):
                changes.append({
                    "type": "topology_change",
                    "page": page_name,
                    "connector_id": cid,
                    "before": b_conn.get(cid),
                    "after": a_conn.get(cid),
                    "confidence": "high",
                    "evidence": "connects",
                })

    return {
        "format": "vsdx",
        "changed": bool(changes),
        "changes": changes,
        "unsupported": ["shapesheet_formulas", "layers", "masters"],
    }


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Semantic diff adapter for Visio VSDX")
    parser.add_argument("before")
    parser.add_argument("after")
    parser.add_argument("--json", action="store_true")
    args = parser.parse_args(argv)
    result = diff_visio(args.before, args.after)
    if args.json:
        sys.stdout.write(json.dumps(result, ensure_ascii=False) + "\n")
    else:
        print(f"changed={result['changed']} changes={len(result['changes'])}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
