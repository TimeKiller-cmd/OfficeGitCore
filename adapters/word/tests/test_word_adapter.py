import json
from hashlib import sha256
from pathlib import Path
import subprocess
import sys
from tempfile import TemporaryDirectory
import unittest
from zipfile import ZipFile

import word_diff as adapter


def paragraph(text, key=None):
    attr = f' w14:paraId="{key}"' if key else ""
    return f"<w:p{attr}><w:r><w:t>{text}</w:t></w:r></w:p>"


def table(*rows):
    return "<w:tbl>" + "".join(
        "<w:tr>" + "".join(f"<w:tc>{paragraph(cell)}</w:tc>" for cell in row) + "</w:tr>"
        for row in rows
    ) + "</w:tbl>"


def image(key, ref):
    return (f'<w:p><w:r><w:drawing><wp:inline><wp:docPr id="{key}"/>'
            f'<a:blip r:embed="{ref}"/></wp:inline></w:drawing></w:r></w:p>')


class WordAdapterTest(unittest.TestCase):
    def setUp(self):
        temporary = TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        self.root = Path(temporary.name)

    def doc(self, name, body, media=None, *, extra=None):
        path = self.root / (name + ".docx")
        namespaces = {"w": adapter.W, "w14": adapter.PARA_ID.split("}")[0] + "}",
                      "wp": adapter.WP, "a": adapter.A, "r": adapter.R,
                      "m": "{http://schemas.openxmlformats.org/officeDocument/2006/math}"}
        declarations = " ".join(f'xmlns:{key}="{value[1:-1]}"' for key, value in namespaces.items())
        with ZipFile(path, "w") as package:
            package.writestr("word/document.xml", f"<w:document {declarations}><w:body>{body}</w:body></w:document>")
            if media:
                relationships = []
                for ref, (filename, payload) in media.items():
                    relationships.append(f'<Relationship Id="{ref}" Type="{adapter.R[1:-1]}/image" '
                                         f'Target="media/{filename}"/>')
                    package.writestr(f"word/media/{filename}", payload)
                namespace = adapter.REL.split("}")[0][1:]
                package.writestr("word/_rels/document.xml.rels",
                                 f'<Relationships xmlns="{namespace}">'+ "".join(relationships) + "</Relationships>")
            for name, payload in (extra or {}).items():
                package.writestr(name, payload)
        return path

    def test_paragraph_identity_precedes_order(self):
        before = self.doc("before", paragraph("old", "A") + paragraph("same", "B"))
        after = self.doc("after", paragraph("same", "B") + paragraph("新文本", "A"))
        change, = adapter.diff_documents(before, after)["changes"]
        self.assertEqual((change["type"], change["before"], change["after"]),
                         ("paragraph_changed", "old", "新文本"))
        self.assertEqual(change["position"], {"before": 1, "after": 2})

    def test_paragraph_fallback_preserves_unchanged_anchors(self):
        before = self.doc("before", paragraph("delete") + paragraph("anchor"))
        after = self.doc("after", paragraph("anchor") + paragraph("insert"))
        changes = adapter.diff_documents(before, after)["changes"]
        self.assertEqual([item["type"] for item in changes], ["paragraph_deleted", "paragraph_added"])

    def test_table_cells_and_rows(self):
        before = self.doc("before", table(("old", "same"), ("anchor",), ("deleted",)))
        after = self.doc("after", table(("new", "same"), ("inserted",), ("anchor",)))
        cell, added, deleted = adapter.diff_documents(before, after)["changes"]
        self.assertEqual((cell["type"], cell["before"], cell["after"]), ("table_cell_changed", "old", "new"))
        self.assertEqual(cell["position"]["column"], 1)
        self.assertEqual((added["type"], added["after"]), ("table_row_added", ["inserted"]))
        self.assertEqual((deleted["type"], deleted["before"]), ("table_row_deleted", ["deleted"]))

    def test_image_changes_and_relationship_renames(self):
        before = self.doc("before", image(1, "a") + image(2, "b") + image(3, "c"),
                          {"a": ("a.png", b"old"), "b": ("b.png", b"same"), "c": ("c.png", b"gone")})
        after = self.doc("after", image(4, "d") + image(2, "e") + image(1, "f"),
                         {"d": ("d.png", b"insert"), "e": ("e.png", b"same"), "f": ("f.png", b"new")})
        changed, deleted, added = [item for item in adapter.diff_documents(before, after)["changes"]
                                   if item["type"].startswith("image_")]
        self.assertEqual((changed["type"], changed["before"], changed["after"]),
                         ("image_changed", sha256(b"old").hexdigest(), sha256(b"new").hexdigest()))
        self.assertEqual(deleted["type"], "image_deleted")
        self.assertEqual(added["type"], "image_added")

    def test_formula_comments_and_zotero_cli(self):
        def body(formula, key):
            return (f'<w:p><m:oMath><m:r><m:t>{formula}</m:t></m:r></m:oMath>'
                    f'<w:r><w:instrText> ADDIN ZOTERO_ITEM {key} </w:instrText></w:r>'
                    '<w:r><w:commentReference w:id="1"/><w:t>可见引用</w:t></w:r></w:p>')

        before = self.doc("before", body("x", "key1"), extra={"word/comments.xml": "<comments>one</comments>"})
        after = self.doc("after", body("y", "key2"), extra={"word/comments.xml": "<comments>two</comments>"})
        output = subprocess.run([sys.executable, "-B", "-W", "error", adapter.__file__, "--before", str(before),
                                 "--after", str(after), "--json"], check=True, capture_output=True)
        result = json.loads(output.stdout)
        self.assertEqual(result["format"], "word")
        self.assertEqual(result["changes"], [])
        self.assertTrue({"omml_equations", "comments", "zotero_fields"} <= set(result["unsupported"]))

    def test_dangling_media_is_reported(self):
        document = self.doc("document", image(1, "unknown"))
        result = adapter.diff_documents(document, document)
        self.assertEqual(result["changes"], [])
        self.assertIn("unresolved_image_relationships", result["unsupported"])
