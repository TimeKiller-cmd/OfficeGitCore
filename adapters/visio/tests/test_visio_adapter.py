"""Unit tests for the OfficeGit Visio semantic diff adapter."""

import json
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path
from zipfile import ZIP_DEFLATED, ZipFile

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import visio_diff  # noqa: E402

NS = "http://schemas.microsoft.com/office/visio/2012/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG_R = "http://schemas.openxmlformats.org/package/2006/relationships"


def _write_vsdx(path: Path, *, text_a: str = "Laser", pin_x_a: str = "2.0", end_target: str = "2") -> None:
    pages_xml = (
        f'<?xml version="1.0" encoding="utf-8"?>'
        f'<Pages xmlns="{NS}" xmlns:r="{R_NS}">'
        f'<Page ID="0" Name="Main"><Rel r:id="rId1"/></Page></Pages>'
    )
    rels_xml = (
        f'<?xml version="1.0" encoding="utf-8"?>'
        f'<Relationships xmlns="{PKG_R}">'
        f'<Relationship Id="rId1" Type="http://schemas.microsoft.com/visio/2010/relationships/page" Target="page1.xml"/>'
        f'</Relationships>'
    )
    page1_xml = (
        f'<?xml version="1.0" encoding="utf-8"?>'
        f'<PageContents xmlns="{NS}">'
        f'<Shapes>'
        f'<Shape ID="1" Name="NodeA"><Cell N="PinX" V="{pin_x_a}"/><Cell N="PinY" V="3.0"/><Text>{text_a}</Text></Shape>'
        f'<Shape ID="2" Name="NodeB"><Cell N="PinX" V="5.0"/><Cell N="PinY" V="3.0"/><Text>Detector</Text></Shape>'
        f'<Shape ID="3" Name="NodeC"><Cell N="PinX" V="8.0"/><Cell N="PinY" V="3.0"/><Text>FPGA</Text></Shape>'
        f'<Shape ID="10" Name="Link1"><Text/></Shape>'
        f'</Shapes>'
        f'<Connects>'
        f'<Connect FromSheet="10" FromCell="BeginX" ToSheet="1" ToCell="PinX"/>'
        f'<Connect FromSheet="10" FromCell="EndX" ToSheet="{end_target}" ToCell="PinX"/>'
        f'</Connects>'
        f'</PageContents>'
    )
    with ZipFile(path, "w", ZIP_DEFLATED) as zf:
        zf.writestr("visio/pages/pages.xml", pages_xml)
        zf.writestr("visio/pages/_rels/pages.xml.rels", rels_xml)
        zf.writestr("visio/pages/page1.xml", page1_xml)


class VisioAdapterTest(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.root = Path(self.tmp.name)

    def test_distinguishes_layout_move_text_change_and_topology_change(self):
        base = self.root / "base.vsdx"
        moved = self.root / "moved.vsdx"
        edited = self.root / "edited.vsdx"
        rewired = self.root / "rewired.vsdx"

        _write_vsdx(base)
        _write_vsdx(moved, pin_x_a="4.5")
        _write_vsdx(edited, text_a="532 nm Laser")
        _write_vsdx(rewired, end_target="3")

        r_move = visio_diff.diff_visio(base, moved)
        self.assertEqual([c["type"] for c in r_move["changes"]], ["layout_move"])

        r_text = visio_diff.diff_visio(base, edited)
        self.assertEqual([c["type"] for c in r_text["changes"]], ["text_change"])

        r_topo = visio_diff.diff_visio(base, rewired)
        self.assertEqual([c["type"] for c in r_topo["changes"]], ["topology_change"])

    def test_cli_json_output(self):
        a = self.root / "a.vsdx"
        b = self.root / "b.vsdx"
        _write_vsdx(a)
        _write_vsdx(b, end_target="3")
        proc = subprocess.run(
            [sys.executable, "-B", str(Path(visio_diff.__file__)), str(a), str(b), "--json"],
            capture_output=True, text=True, check=True,
        )
        payload = json.loads(proc.stdout)
        self.assertEqual(payload["format"], "vsdx")
        self.assertEqual(payload["changes"][0]["type"], "topology_change")


if __name__ == "__main__":
    unittest.main()
