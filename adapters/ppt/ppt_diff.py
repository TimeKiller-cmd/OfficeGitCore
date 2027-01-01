"""Read-only semantic diff adapter for PowerPoint (.pptx) decks."""

from __future__ import annotations

import argparse
import hashlib
import json
import sys
from pathlib import Path

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.shapes.picture import Picture


def _sha8(text: str) -> str:
    return hashlib.sha256(text.encode("utf-8")).hexdigest()[:8]


def _iter_shapes(shapes, group_path=()):
    for shape in shapes:
        yield shape, group_path
        if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
            child_path = (*group_path, {"shape_id": str(shape.shape_id), "shape_name": shape.name})
            yield from _iter_shapes(shape.shapes, child_path)


def _extract_slide(slide, index: int) -> dict:
    title = ""
    if slide.shapes.title is not None and slide.shapes.title.has_text_frame:
        title = slide.shapes.title.text_frame.text.strip()
    shapes = {}
    tables = {}
    table_paths = {}
    images = {}
    for sh, group_path in _iter_shapes(slide.shapes):
        sid = str(sh.shape_id)
        if isinstance(sh, Picture) and sh._pic.blip_rId is not None:
            images[sid] = {
                "digest": hashlib.sha256(sh.image.blob).hexdigest()[:16],
                "group_path": list(group_path),
            }
        if sh.has_text_frame:
            shapes[sid] = {"name": sh.name, "text": sh.text_frame.text,
                           "group_path": list(group_path)}
        if sh.has_table:
            tables[sid] = [
                [cell.text for cell in row.cells] for row in sh.table.rows
            ]
            table_paths[sid] = list(group_path)
    notes = ""
    if slide.has_notes_slide and slide.notes_slide.notes_text_frame is not None:
        notes = slide.notes_slide.notes_text_frame.text.strip()
    fingerprint = _sha8(json.dumps({"title": title, "shapes": shapes, "tables": tables, "notes": notes}, sort_keys=True, ensure_ascii=False))
    return {
        "index": index,
        "slide_id": int(slide.slide_id),
        "title": title,
        "shapes": shapes,
        "tables": tables,
        "table_paths": table_paths,
        "images": images,
        "notes": notes,
        "fingerprint": fingerprint,
    }


def _load_deck(path: str | Path) -> list[dict]:
    prs = Presentation(str(path))
    return [_extract_slide(slide, idx) for idx, slide in enumerate(prs.slides, start=1)]


def diff_presentations(before_path: str | Path, after_path: str | Path) -> dict:
    """Compare slide content by slide-wide shape ID, including nested groups.

    Group membership itself is not compared.
    """
    before = _load_deck(before_path)
    after = _load_deck(after_path)
    before_by_id = {s["slide_id"]: s for s in before}
    after_by_id = {s["slide_id"]: s for s in after}

    changes: list[dict] = []

    for sid, b in before_by_id.items():
        if sid not in after_by_id:
            changes.append({
                "type": "slide_deleted",
                "slide_id": sid,
                "before_index": b["index"],
                "title": b["title"],
                "confidence": "high",
                "evidence": "slide_id",
            })

    for sid, a in after_by_id.items():
        if sid not in before_by_id:
            changes.append({
                "type": "slide_added",
                "slide_id": sid,
                "after_index": a["index"],
                "title": a["title"],
                "confidence": "high",
                "evidence": "slide_id",
            })
            continue
        b = before_by_id[sid]
        if b["index"] != a["index"]:
            changes.append({
                "type": "slide_moved",
                "slide_id": sid,
                "before_index": b["index"],
                "after_index": a["index"],
                "title": a["title"],
                "confidence": "high",
                "evidence": "slide_id",
            })
        if b["notes"] != a["notes"]:
            changes.append({
                "type": "notes_change",
                "slide_id": sid,
                "slide_index": a["index"],
                "before": b["notes"],
                "after": a["notes"],
                "confidence": "high",
                "evidence": "notes_text_frame",
            })
        all_shape_ids = sorted(set(b["shapes"]) | set(a["shapes"]))
        for sh_id in all_shape_ids:
            b_sh = b["shapes"].get(sh_id)
            a_sh = a["shapes"].get(sh_id)
            if b_sh is None:
                changes.append({
                    "type": "shape_added",
                    "slide_id": sid,
                    "slide_index": a["index"],
                    "shape_id": sh_id,
                    **({"group_path": a_sh["group_path"]} if a_sh["group_path"] else {}),
                    "after": a_sh["text"],
                    "confidence": "high",
                    "evidence": "shape_id",
                })
            elif a_sh is None:
                changes.append({
                    "type": "shape_deleted",
                    "slide_id": sid,
                    "slide_index": a["index"],
                    "shape_id": sh_id,
                    **({"group_path": b_sh["group_path"]} if b_sh["group_path"] else {}),
                    "before": b_sh["text"],
                    "confidence": "high",
                    "evidence": "shape_id",
                })
            elif b_sh["text"] != a_sh["text"]:
                changes.append({
                    "type": "text_change",
                    "slide_id": sid,
                    "slide_index": a["index"],
                    "shape_id": sh_id,
                    "shape_name": a_sh["name"],
                    **({"group_path": a_sh["group_path"]} if a_sh["group_path"] else {}),
                    "before": b_sh["text"],
                    "after": a_sh["text"],
                    "confidence": "high",
                    "evidence": "shape_text",
                })
        all_table_ids = sorted(set(b["tables"]) | set(a["tables"]))
        for tbl_id in all_table_ids:
            if b["tables"].get(tbl_id) != a["tables"].get(tbl_id):
                changes.append({
                    "type": "table_change",
                    "slide_id": sid,
                    "slide_index": a["index"],
                    "shape_id": tbl_id,
                    **({"group_path": a["table_paths"].get(tbl_id, b["table_paths"].get(tbl_id, []))}
                       if a["table_paths"].get(tbl_id, b["table_paths"].get(tbl_id, [])) else {}),
                    "before": b["tables"].get(tbl_id),
                    "after": a["tables"].get(tbl_id),
                    "confidence": "high",
                    "evidence": "table_cells",
                })

        for shape_id in sorted(b["images"].keys() | a["images"].keys()):
            before_image = b["images"].get(shape_id)
            after_image = a["images"].get(shape_id)
            before_digest = before_image["digest"] if before_image else None
            after_digest = after_image["digest"] if after_image else None
            if before_digest == after_digest:
                continue
            if before_digest is None:
                change_type = "image_added"
            elif after_digest is None:
                change_type = "image_deleted"
            else:
                change_type = "image_changed"
            group_path = (after_image or before_image)["group_path"]
            changes.append({
                "type": change_type,
                "slide_id": sid,
                "slide_index": a["index"],
                "shape_id": shape_id,
                **({"group_path": group_path} if group_path else {}),
                "before": before_digest,
                "after": after_digest,
                "confidence": "high",
                "evidence": "image_sha256_prefix",
            })

    return {
        "format": "pptx",
        "changed": bool(changes),
        "changes": changes,
        "unsupported": ["animations", "master_layouts", "audio_video_streams", "group_structure"],
    }


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Semantic diff adapter for PPTX")
    parser.add_argument("before")
    parser.add_argument("after")
    parser.add_argument("--json", action="store_true")
    args = parser.parse_args(argv)
    result = diff_presentations(args.before, args.after)
    if args.json:
        sys.stdout.write(json.dumps(result, ensure_ascii=False) + "\n")
    else:
        print(f"changed={result['changed']} changes={len(result['changes'])}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
