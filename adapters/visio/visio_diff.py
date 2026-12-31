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
ENDPOINTS = {"BeginX": "begin", "BeginY": "begin", "EndX": "end", "EndY": "end"}


def _local(tag: str) -> str:
    return tag.rsplit("}", 1)[-1] if "}" in tag else tag


def _parse_xml(zf: ZipFile, member: str) -> etree._Element:
    parser = etree.XMLParser(resolve_entities=False, no_network=True)
    return etree.fromstring(zf.read(member), parser=parser)


def _read_connectors(page_xml):
    glue = {}
    for el in page_xml.iter():
        if _local(el.tag) != "Connect":
            continue
        source = el.get("FromSheet")
        side = ENDPOINTS.get(el.get("FromCell"))
        target = el.get("ToSheet")
        if source and side and target:
            glue.setdefault(source, {}).setdefault(side, set()).add(
                (target, el.get("ToCell", ""), el.get("ToPart", "")))

    return glue


def _connector_state(endpoint_cells, glue, connector_id):
    cells = endpoint_cells.get(connector_id, {})
    state = {}
    for side in ("begin", "end"):
        ports = glue.get(connector_id, {}).get(side, ())
        targets = {port[0] for port in ports}
        state[side] = next(iter(targets)) if len(targets) == 1 else None
        if ports:
            state[f"{side}_glue"] = [
                {"to_sheet": target, "to_cell": cell, "to_part": part}
                for target, cell, part in sorted(ports)
            ]
        else:
            x, y = (cells.get(side.title() + axis) for axis in ("X", "Y"))
            if x is not None or y is not None:
                state[f"{side}_position"] = {"x": x, "y": y}
    return state


def _glue_state(state):
    return {key: value for key, value in (state or {}).items() if key.endswith("_glue")}


def _free_geometry(state):
    return {key: value for key, value in (state or {}).items() if key.endswith("_position")}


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
            endpoint_cells: dict[str, dict] = {}
            for el in page_xml.iter():
                if _local(el.tag) != "Shape":
                    continue
                sid = el.get("ID")
                if not sid:
                    continue
                text_el = next((c for c in el if _local(c.tag) == "Text"), None)
                text = "".join(text_el.itertext()).strip() if text_el is not None else ""
                cells = {cell.get("N"): cell.get("V") for cell in el
                         if _local(cell.tag) == "Cell"}
                endpoints = {name: cells[name] for name in ENDPOINTS if name in cells}
                if endpoints:
                    endpoint_cells[sid] = endpoints
                shapes[sid] = {
                    "name": el.get("Name") or el.get("NameU") or f"Shape-{sid}",
                    "text": text,
                    "pin_x": cells.get("PinX") or "",
                    "pin_y": cells.get("PinY") or "",
                }
            pages[page_name] = {
                "shapes": shapes,
                "endpoint_cells": endpoint_cells,
                "glue": _read_connectors(page_xml),
            }
    return pages


def diff_visio(before_path: str | Path, after_path: str | Path) -> dict:
    """Compare page shapes and connector endpoints without resolving masters.

    A connector is evidenced by local endpoint cells or a Begin/End glue row.
    Topology changes retain begin/end target IDs; glue adds the destination
    cell and part, while a free endpoint uses the stored coordinates.
    """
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

        old_page, new_page = before[page_name], after[page_name]
        b_glue, a_glue = old_page["glue"], new_page["glue"]
        for cid in sorted(set(b_glue) | set(a_glue)):
            b_conn = (_connector_state(old_page["endpoint_cells"], b_glue, cid)
                      if cid in old_page["shapes"] else None)
            a_conn = (_connector_state(new_page["endpoint_cells"], a_glue, cid)
                      if cid in new_page["shapes"] else None)
            if _glue_state(b_conn) != _glue_state(a_conn):
                changes.append({
                    "type": "topology_change",
                    "page": page_name,
                    "connector_id": cid,
                    "before": b_conn,
                    "after": a_conn,
                    "confidence": "high",
                    "evidence": "connector_endpoints",
                })
            if (b_conn is not None and a_conn is not None
                    and _free_geometry(b_conn) != _free_geometry(a_conn)):
                changes.append({
                    "type": "connector_geometry_change",
                    "page": page_name,
                    "connector_id": cid,
                    "before": _free_geometry(b_conn),
                    "after": _free_geometry(a_conn),
                    "confidence": "high",
                    "evidence": "free_endpoint_cells",
                })

    return {
        "format": "vsdx",
        "changed": bool(changes),
        "changes": changes,
        "unsupported": ["shapesheet_formulas", "layers", "masters", "connector_routing"],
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
