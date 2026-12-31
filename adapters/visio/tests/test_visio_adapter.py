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


def _write_vsdx(path: Path, *, text_a: str = "Laser", pin_x_a: str = "2.0",
                end_target: str = "2", end_port: str = "PinX", end_part: str = "3",
                has_connector: bool = True, glue_begin: bool = True, glue_end: bool = True,
                end_x: str = "5.0", end_y: str = "3.0", ordinary_line: bool = False,
                reverse_glue: bool = False) -> None:
    connector = (
        '<Shape ID="10" Name="Link1"><Text/>'
        '<Cell N="BeginX" V="2.0"/><Cell N="BeginY" V="3.0"/>'
        f'<Cell N="EndX" V="{end_x}"/><Cell N="EndY" V="{end_y}"/>'
        f'<Cell N="OneD" V="1"/>'
        f'<Cell N="Type" V="{"Line" if ordinary_line else "Shape"}"/>'
        '</Shape>'
    ) if has_connector else ""
    glue = []
    if has_connector and glue_begin:
        glue.append('<Connect FromSheet="10" FromCell="BeginX" ToSheet="1" ToCell="PinX" ToPart="3"/>')
    if has_connector and glue_end:
        glue.append(f'<Connect FromSheet="10" FromCell="EndX" ToSheet="{end_target}" '
                    f'ToCell="{end_port}" ToPart="{end_part}"/>')
    if reverse_glue:
        glue.reverse()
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
        f'{connector}'
        f'</Shapes>'
        f'<Connects>'
        f'{"".join(glue)}'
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
        self.assertEqual((r_topo["changes"][0]["before"]["end"],
                          r_topo["changes"][0]["after"]["end"]), ("2", "3"))

    def test_port_change_on_same_target_and_glue_order_independence(self):
        before = self.root / "before.vsdx"
        after = self.root / "after.vsdx"
        _write_vsdx(before, end_port="Connections.X1", end_part="100")
        _write_vsdx(after, end_port="Connections.X1", end_part="100", reverse_glue=True)
        self.assertEqual(visio_diff.diff_visio(before, after)["changes"], [])
        for cell, part in (("Connections.X2", "100"), ("Connections.X1", "101")):
            with self.subTest(cell=cell, part=part):
                _write_vsdx(after, end_port=cell, end_part=part)
                change, = visio_diff.diff_visio(before, after)["changes"]
                self.assertEqual((change["type"], change["connector_id"]), ("topology_change", "10"))
                self.assertEqual(change["before"]["end"], change["after"]["end"])
                self.assertEqual(change["after"]["end_glue"],
                                 [{"to_sheet": "2", "to_cell": cell, "to_part": part}])

    def test_unproven_unglued_shape_is_not_misclassified_when_added_or_deleted(self):
        before = self.root / "before.vsdx"
        after = self.root / "after.vsdx"
        _write_vsdx(before, has_connector=False)
        _write_vsdx(after, glue_begin=False, glue_end=False)
        added = visio_diff.diff_visio(before, after)["changes"]
        deleted = visio_diff.diff_visio(after, before)["changes"]
        self.assertEqual([change["type"] for change in added], ["shape_added"])
        self.assertEqual([change["type"] for change in deleted], ["shape_deleted"])

    def test_distinguishes_ungluing_from_deletion_and_tracks_free_endpoint(self):
        before = self.root / "before.vsdx"
        after = self.root / "after.vsdx"
        _write_vsdx(before)
        _write_vsdx(after, end_x="8.0")
        self.assertEqual(visio_diff.diff_visio(before, after)["changes"], [])

        _write_vsdx(after, glue_begin=False, glue_end=False)
        change, = (item for item in visio_diff.diff_visio(before, after)["changes"]
                   if item["type"] == "topology_change")
        self.assertEqual(change["type"], "topology_change")
        self.assertEqual((change["before"]["begin"], change["before"]["end"]), ("1", "2"))
        self.assertEqual((change["after"]["begin"], change["after"]["end"]), (None, None))

        _write_vsdx(before, glue_end=False)
        _write_vsdx(after, glue_end=False, end_x="8.0")
        geometry, = visio_diff.diff_visio(before, after)["changes"]
        self.assertEqual(geometry["type"], "connector_geometry_change")
        self.assertEqual(geometry["before"]["end_position"], {"x": "5.0", "y": "3.0"})
        self.assertEqual(geometry["after"]["end_position"], {"x": "8.0", "y": "3.0"})

    def test_free_endpoint_geometry_never_changes_topology(self):
        before = self.root / "before.vsdx"
        after = self.root / "after.vsdx"
        _write_vsdx(before, glue_begin=False, glue_end=False)
        for changes in (("5.0", "7.0"), ("8.0", "3.0")):
            with self.subTest(end=changes):
                _write_vsdx(after, glue_begin=False, glue_end=False,
                            end_x=changes[0], end_y=changes[1])
                self.assertEqual(visio_diff.diff_visio(before, after)["changes"], [])
        _write_vsdx(before, glue_begin=True, glue_end=False)
        for changes in (("5.0", "7.0"), ("8.0", "3.0")):
            with self.subTest(proven_connector_end=changes):
                _write_vsdx(after, glue_begin=True, glue_end=False,
                            end_x=changes[0], end_y=changes[1])
                change, = visio_diff.diff_visio(before, after)["changes"]
                self.assertEqual(change["type"], "connector_geometry_change")
                self.assertEqual(change["connector_id"], "10")
                self.assertEqual(change["before"], {"end_position": {"x": "5.0", "y": "3.0"}})
                self.assertEqual(change["after"], {
                    "end_position": {"x": changes[0], "y": changes[1]}})

    def test_unproven_ordinary_line_is_only_a_shape_not_a_connector(self):
        before = self.root / "before.vsdx"
        after = self.root / "after.vsdx"
        _write_vsdx(before, has_connector=False)
        _write_vsdx(after, glue_begin=False, glue_end=False, ordinary_line=True)
        changes = visio_diff.diff_visio(before, after)["changes"]
        self.assertEqual([change["type"] for change in changes], ["shape_added"])

    def test_proven_connector_retains_ports_and_detach_state_without_geometry_noise(self):
        before = self.root / "before.vsdx"
        after = self.root / "after.vsdx"
        _write_vsdx(before, end_port="Connections.X1", end_part="100")
        _write_vsdx(after, end_port="Connections.X2", end_part="101", end_x="9.0")
        change, = visio_diff.diff_visio(before, after)["changes"]
        self.assertEqual(change["type"], "topology_change")
        self.assertEqual(change["before"]["begin_glue"],
                         [{"to_sheet": "1", "to_cell": "PinX", "to_part": "3"}])
        self.assertEqual(change["after"]["end_glue"],
                         [{"to_sheet": "2", "to_cell": "Connections.X2", "to_part": "101"}])
        _write_vsdx(after, glue_begin=False, glue_end=False, end_x="9.0")
        detached, = (item for item in visio_diff.diff_visio(before, after)["changes"]
                     if item["type"] == "topology_change")
        self.assertEqual(detached["before"]["begin"], "1")
        self.assertIsNone(detached["after"]["begin"])
        self.assertEqual(detached["after"]["end_position"], {"x": "9.0", "y": "3.0"})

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
        topology = payload["changes"][0]
        self.assertEqual(topology["connector_id"], "10")
        self.assertEqual(topology["before"]["end_glue"],
                         [{"to_sheet": "2", "to_cell": "PinX", "to_part": "3"}])
        self.assertEqual(topology["after"]["end_glue"],
                         [{"to_sheet": "3", "to_cell": "PinX", "to_part": "3"}])
        self.assertTrue({"shapesheet_formulas", "layers", "masters", "connector_routing"}
                        <= set(payload["unsupported"]))


if __name__ == "__main__":
    unittest.main()
