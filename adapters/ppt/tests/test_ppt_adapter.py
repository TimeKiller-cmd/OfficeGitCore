"""Unit tests for the OfficeGit PowerPoint semantic diff adapter."""

import json
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

from pptx import Presentation
from pptx.util import Inches

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import ppt_diff  # noqa: E402


class PptAdapterTest(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.root = Path(self.tmp.name)

    def _make_deck(self, path: Path) -> Presentation:
        prs = Presentation()
        s1 = prs.slides.add_slide(prs.slide_layouts[1])
        s1.shapes.title.text = "Slide One"
        s1.placeholders[1].text = "Body 1"
        s1.notes_slide.notes_text_frame.text = "Note 1"
        s2 = prs.slides.add_slide(prs.slide_layouts[1])
        s2.shapes.title.text = "Slide Two"
        s2.placeholders[1].text = "Body 2"
        tbl = s2.shapes.add_table(2, 2, Inches(1), Inches(3), Inches(4), Inches(1.5)).table
        tbl.cell(0, 0).text = "Param"
        tbl.cell(0, 1).text = "Val"
        tbl.cell(1, 0).text = "Gain"
        tbl.cell(1, 1).text = "10"
        prs.save(path)
        return prs

    def test_slide_reorder_text_notes_and_table_diff(self):
        before = self.root / "before.pptx"
        after = self.root / "after.pptx"
        self._make_deck(before)

        prs = Presentation(before)
        # Reorder slide 2 before slide 1 via sldIdLst
        sld_ids = prs.slides._sldIdLst
        sld_ids.insert(0, sld_ids[1])
        # Edit text, notes, and table cell
        prs.slides[0].shapes.tables if False else None
        for sh in prs.slides[0].shapes:
            if sh.has_table:
                sh.table.cell(1, 1).text = "20"
        prs.slides[1].placeholders[1].text = "Body 1 updated"
        prs.slides[1].notes_slide.notes_text_frame.text = "Note 1 updated"
        prs.save(after)

        before_bytes = before.read_bytes()
        after_bytes = after.read_bytes()
        res = ppt_diff.diff_presentations(before, after)
        kinds = {c["type"] for c in res["changes"]}
        self.assertTrue(res["changed"])
        self.assertIn("slide_moved", kinds)
        self.assertIn("text_change", kinds)
        self.assertIn("notes_change", kinds)
        self.assertIn("table_change", kinds)
        self.assertEqual(before.read_bytes(), before_bytes)
        self.assertEqual(after.read_bytes(), after_bytes)

    def test_cli_json_output(self):
        before = self.root / "a.pptx"
        after = self.root / "b.pptx"
        self._make_deck(before)
        self._make_deck(after)
        proc = subprocess.run(
            [sys.executable, "-B", str(Path(ppt_diff.__file__)), str(before), str(after), "--json"],
            capture_output=True, text=True, check=True,
        )
        payload = json.loads(proc.stdout)
        self.assertEqual(payload["format"], "pptx")
        self.assertIsInstance(payload["changes"], list)
        self.assertIsInstance(payload["unsupported"], list)
        self.assertIn("group_structure", payload["unsupported"])

    def test_cli_json_preserves_nested_group_path(self):
        before = self.root / "before.pptx"
        after = self.root / "after.pptx"
        prs = Presentation()
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        outer = slide.shapes.add_group_shape()
        inner = outer.shapes.add_group_shape()
        text = inner.shapes.add_textbox(Inches(1), Inches(1), Inches(2), Inches(1))
        text.text = "OLD"
        prs.save(before)
        text.text = "NEW"
        prs.save(after)

        proc = subprocess.run(
            [sys.executable, "-B", str(Path(ppt_diff.__file__)), str(before), str(after), "--json"],
            capture_output=True, text=True, check=True,
        )
        payload = json.loads(proc.stdout)
        change, = payload["changes"]
        self.assertEqual(change["type"], "text_change")
        self.assertEqual(change["slide_id"], slide.slide_id)
        self.assertEqual(change["shape_id"], str(text.shape_id))
        self.assertEqual(change["group_path"], [
            {"shape_id": str(outer.shape_id), "shape_name": outer.name},
            {"shape_id": str(inner.shape_id), "shape_name": inner.name},
        ])
        self.assertEqual((change["before"], change["after"]), ("OLD", "NEW"))
        self.assertIn("group_structure", payload["unsupported"])

    def test_nested_group_text_change_preserves_slide_and_shape_id(self):
        before = self.root / "before.pptx"
        after = self.root / "after.pptx"
        prs = self._make_deck(before)
        slide = prs.slides[0]
        group = slide.shapes.add_group_shape()
        inner = group.shapes.add_group_shape()
        label = inner.shapes.add_textbox(Inches(1), Inches(2), Inches(2), Inches(1))
        label.text = "Before"
        prs.save(before)
        label.text = "After"
        prs.save(after)

        result = ppt_diff.diff_presentations(before, after)
        self.assertTrue(result["changed"])
        self.assertEqual(len(result["changes"]), 1)
        change = result["changes"][0]
        self.assertEqual((change["type"], change["slide_id"], change["shape_id"]),
                         ("text_change", slide.slide_id, str(label.shape_id)))
        self.assertEqual((change["before"], change["after"]), ("Before", "After"))
        self.assertEqual(change["group_path"], [
            {"shape_id": str(group.shape_id), "shape_name": group.name},
            {"shape_id": str(inner.shape_id), "shape_name": inner.name},
        ])
        self.assertEqual(ppt_diff.diff_presentations(before, before)["changes"], [])

    def test_group_path_uses_sibling_identity_and_top_level_stays_empty(self):
        before = self.root / "before.pptx"
        after = self.root / "after.pptx"
        prs = Presentation()
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        groups = [slide.shapes.add_group_shape() for _ in range(2)]
        labels = []
        for group, value in zip(groups, ("Same", "Same")):
            label = group.shapes.add_textbox(Inches(1), Inches(2), Inches(2), Inches(1))
            label.text = value
            labels.append(label)
        top = slide.shapes.add_textbox(Inches(1), Inches(4), Inches(2), Inches(1))
        top.text = "Top"
        prs.save(before)
        labels[1].text = "Changed"
        top.text = "Top changed"
        prs.save(after)

        changes = ppt_diff.diff_presentations(before, after)["changes"]
        nested = next(change for change in changes if change["shape_id"] == str(labels[1].shape_id))
        top_level = next(change for change in changes if change["shape_id"] == str(top.shape_id))
        self.assertEqual(nested["group_path"], [{"shape_id": str(groups[1].shape_id),
                                                   "shape_name": groups[1].name}])
        self.assertNotIn("group_path", top_level)


if __name__ == "__main__":
    unittest.main()
