"""Read-only semantic comparison of DOCX document body content."""

import argparse
from collections import Counter
from difflib import SequenceMatcher
from hashlib import sha256
from itertools import zip_longest
import json
import posixpath
import sys
from urllib.parse import unquote, urlsplit
from xml.etree import ElementTree as ET
from zipfile import BadZipFile, ZipFile

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
WP = "{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}"
REL = "{http://schemas.openxmlformats.org/package/2006/relationships}Relationship"
PARA_ID = "{http://schemas.microsoft.com/office/word/2010/wordml}paraId"
VML_IMAGE = "{urn:schemas-microsoft-com:vml}imagedata"
UNSUPPORTED = (
    "formatting_styles", "footnotes_endnotes", "headers_footers", "tracked_changes",
    "zotero_fields", "omml_equations", "comments", "nested_tables_content_controls",
    "table_merge_layout", "image_layout_and_links", "paragraph_order", "other_embedded_objects",
)
EXCLUDED = {W + name for name in ("del", "ins", "moveFrom", "moveTo", "txbxContent", "sdt")}
WHITESPACE = {W + "tab": "\t", W + "br": "\n", W + "cr": "\n"}


def visible_nodes(node):
    stack = [node]
    while stack:
        child = stack.pop()
        if child.tag not in EXCLUDED:
            yield child
            stack.extend(reversed(child))


def paragraph_text(node):
    return "".join((item.text or "") if item.tag == W + "t" else WHITESPACE.get(item.tag, "")
                   for item in visible_nodes(node))


def relationships(package, part=""):
    parent, name = posixpath.split(part)
    rels = posixpath.join(parent, "_rels", name + ".rels")
    if rels not in package.namelist():
        return []
    return list(ET.fromstring(package.read(rels)).iter(REL))


def target_part(part, relationship):
    if relationship.get("TargetMode", "Internal") != "Internal":
        return None
    target = urlsplit(relationship.get("Target", ""))
    if target.scheme or target.netloc or not target.path:
        return None
    path = unquote(target.path)
    if "\\" in path:
        return None
    path = posixpath.normpath(posixpath.join(posixpath.dirname(part), path)).lstrip("/")
    return path if path != ".." and not path.startswith("../") else None


def image_entries(package, part, body):
    image_type = R[1:-1] + "/image"
    targets = {rel.get("Id"): target_part(part, rel) for rel in relationships(package, part)
               if rel.get("Type") == image_type}
    names = set(package.namelist())
    digests = {}
    images = []
    unresolved = False
    for container in visible_nodes(body):
        if container.tag not in (W + "drawing", W + "pict"):
            continue
        properties = next(container.iter(WP + "docPr"), None)
        drawing_id = None if properties is None else properties.get("id")
        for node in visible_nodes(container):
            if node.tag == A + "blip":
                ref = node.get(R + "embed")
            elif node.tag == VML_IMAGE:
                ref = node.get(R + "id")
            else:
                continue
            if not ref:
                continue
            media = targets.get(ref)
            if media not in names:
                unresolved = True
                continue
            if media not in digests:
                with package.open(media) as stream:
                    digests[media] = sha256_stream(stream)
            images.append((drawing_id, digests[media]))
    return images, unresolved


def sha256_stream(stream):
    digest = sha256()
    for chunk in iter(lambda: stream.read(65536), b""):
        digest.update(chunk)
    return digest.hexdigest()


def read_document(path):
    with ZipFile(path) as package:
        document_type = R[1:-1] + "/officeDocument"
        part = next((target for rel in relationships(package) if rel.get("Type") == document_type
                     if (target := target_part("", rel))), "word/document.xml")
        root = ET.fromstring(package.read(part))
        body = root.find(W + "body")
        if body is None:
            raise ValueError("Missing Word document body or unsupported OOXML namespace")
        paragraphs = [(node.get(PARA_ID), paragraph_text(node)) for node in body.findall(W + "p")]
        tables = [tuple(
            tuple("\n".join(paragraph_text(para) for para in cell.findall(W + "p"))
                  for cell in row.findall(W + "tc"))
            for row in table.findall(W + "tr")
        ) for table in body.findall(W + "tbl")]
        images, unresolved = image_entries(package, part, body)
        return paragraphs, tables, images, unresolved


def pairs(before, after):
    """Anchor equal values, then positionally pair items within replacement spans."""
    for _, first, last, start, end in SequenceMatcher(None, before, after, autojunk=False).get_opcodes():
        yield from zip_longest(range(first, last), range(start, end))


def align(before, after):
    """Match unique shared identifiers first, even if their order changes."""
    old_counts = Counter(key for key, _ in before)
    new_counts = Counter(key for key, _ in after)
    shared = {key for key, count in old_counts.items() if key and count == new_counts[key] == 1}
    new_by_id = {key: index for index, (key, _) in enumerate(after) if key in shared}
    old_rest = [index for index, (key, _) in enumerate(before) if key not in shared]
    new_rest = [index for index, (key, _) in enumerate(after) if key not in shared]
    aligned = [(index, new_by_id[key]) for index, (key, _) in enumerate(before) if key in shared]
    aligned.extend(
        (None if old is None else old_rest[old], None if new is None else new_rest[new])
        for old, new in pairs([before[index][1] for index in old_rest],
                              [after[index][1] for index in new_rest])
    )
    return sorted(aligned, key=lambda pair: (pair[0] is None, *pair))


def location(before, after):
    return {"before": None if before is None else before + 1,
            "after": None if after is None else after + 1}


def sequence_changes(kind, before, after, evidence):
    for old, new in align(before, after):
        previous = None if old is None else before[old][1]
        current = None if new is None else after[new][1]
        if kind == "image" and old is not None and new is not None and previous != current:
            old_id, new_id = before[old][0], after[new][0]
            if old_id and new_id and old_id != new_id:
                yield dict(type="image_deleted", position=location(old, None),
                           before=previous, after=None, evidence=evidence)
                yield dict(type="image_added", position=location(None, new),
                           before=None, after=current, evidence=evidence)
                continue
        if previous != current:
            action = "added" if old is None else "deleted" if new is None else "changed"
            yield dict(type=f"{kind}_{action}", position=location(old, new),
                       before=previous, after=current, evidence=evidence)


def table_changes(old_tables, new_tables):
    for old_table, new_table in pairs(old_tables, new_tables):
        before = () if old_table is None else old_tables[old_table]
        after = () if new_table is None else new_tables[new_table]
        for old_row, new_row in pairs(before, after):
            position = {"table": location(old_table, new_table), "row": location(old_row, new_row)}
            if old_row is None or new_row is None:
                action = "added" if old_row is None else "deleted"
                yield dict(type=f"table_row_{action}", position=position,
                           before=None if old_row is None else list(before[old_row]),
                           after=None if new_row is None else list(after[new_row]), evidence="table_cells")
                continue
            for column, (previous, current) in enumerate(zip_longest(before[old_row], after[new_row]), 1):
                if previous != current:
                    yield dict(type="table_cell_changed", position={**position, "column": column},
                               before=previous, after=current, evidence="table_cells")


def diff_documents(before_path, after_path):
    old_paras, old_tables, old_images, old_unresolved = read_document(before_path)
    new_paras, new_tables, new_images, new_unresolved = read_document(after_path)
    changes = [*sequence_changes("paragraph", old_paras, new_paras, "paragraph_text"),
               *table_changes(old_tables, new_tables),
               *sequence_changes("image", old_images, new_images, "image_sha256")]
    unsupported = list(UNSUPPORTED)
    if old_unresolved or new_unresolved:
        unsupported.append("unresolved_image_relationships")
    return dict(format="word", changed=bool(changes), changes=changes, unsupported=unsupported)


def main(argv=None):
    parser = argparse.ArgumentParser(description="Semantic diff adapter for DOCX")
    parser.add_argument("paths", nargs="*")
    parser.add_argument("--before")
    parser.add_argument("--after")
    parser.add_argument("--json", action="store_true")
    args = parser.parse_args(argv)
    if args.before is None and args.after is None and len(args.paths) == 2:
        before, after = args.paths
    elif not args.paths and args.before is not None and args.after is not None:
        before, after = args.before, args.after
    else:
        parser.error("supply BEFORE AFTER or --before BEFORE --after AFTER")
    try:
        result = diff_documents(before, after)
    except (OSError, ValueError, KeyError, RuntimeError, BadZipFile, ET.ParseError) as error:
        parser.exit(1, f"Word adapter: {error}\n")
    if args.json:
        sys.stdout.buffer.write((json.dumps(result, ensure_ascii=False) + "\n").encode("utf-8"))
    else:
        print(f"changed={result['changed']} changes={len(result['changes'])}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
