#[path = "../src/json.rs"]
mod json;
use json::{J, obj, parse, s};
use std::{
    fs,
    path::PathBuf,
    process::Command,
    time::{SystemTime, UNIX_EPOCH},
};

struct Workspace(PathBuf);
impl Workspace {
    fn new() -> Self {
        let root = std::env::temp_dir().join(format!(
            "officegit-test-{}-{}",
            std::process::id(),
            SystemTime::now()
                .duration_since(UNIX_EPOCH)
                .unwrap()
                .as_nanos()
        ));
        fs::create_dir(&root).unwrap();
        Self(root)
    }
    fn call(&self, args: &[&str], code: i32) -> J {
        self.call_with_python(args, code, None)
    }
    fn call_with_python(&self, args: &[&str], code: i32, python: Option<&str>) -> J {
        let response = self.response(args, code, python);
        assert_eq!(response.get("warnings"), Some(&J::Arr(vec![])));
        response
            .get(if code == 0 { "data" } else { "error" })
            .unwrap()
            .clone()
    }
    fn response(&self, args: &[&str], code: i32, python: Option<&str>) -> J {
        let mut command = Command::new(env!("CARGO_BIN_EXE_officegit"));
        command
            .args(args)
            .arg("--workspace")
            .arg(&self.0)
            .arg("--json");
        if let Some(python) = python {
            command.env("OFFICEGIT_PYTHON", python);
        }
        let result = command.output().unwrap();
        let stdout = String::from_utf8(result.stdout).unwrap();
        assert_eq!(
            result.status.code(),
            Some(code),
            "{args:?}: {stdout} {}",
            String::from_utf8_lossy(&result.stderr)
        );
        let response = parse(&stdout).unwrap();
        assert_eq!(response.get("v").and_then(J::uint), Some(1));
        assert!(!value(&response, "requestId").is_empty());
        assert_eq!(response.get("ok"), Some(&J::Bool(code == 0)));
        response
    }
}
impl Drop for Workspace {
    fn drop(&mut self) {
        let _ = fs::remove_dir_all(&self.0);
    }
}
fn value<'a>(object: &'a J, key: &str) -> &'a str {
    object.get(key).and_then(J::str).unwrap()
}

#[test]
fn help_prints_usage_without_running_commands() {
    for flag in ["--help", "-h", "help"] {
        let output = Command::new(env!("CARGO_BIN_EXE_officegit"))
            .arg(flag)
            .output()
            .unwrap();
        assert_eq!(output.status.code(), Some(0));
        let stdout = String::from_utf8(output.stdout).unwrap();
        assert!(stdout.contains("Usage: officegit <command>"));
        for command in [
            "init", "add", "list", "status", "commit", "log", "diff", "branch", "export",
            "restore", "remote", "serve",
        ] {
            assert!(
                stdout
                    .lines()
                    .any(|line| line.split_whitespace().next() == Some(command))
            );
        }
    }
    for flag in ["--help", "-h"] {
        for command in ["commit", "diff", "serve"] {
            let output = Command::new(env!("CARGO_BIN_EXE_officegit"))
                .args([command, flag])
                .output()
                .unwrap();
            assert_eq!(output.status.code(), Some(0));
            let stdout = String::from_utf8(output.stdout).unwrap();
            assert!(stdout.contains(&format!("Usage: officegit {command}")));
            assert!(stdout.contains("Example:"));
            if command == "diff" {
                assert!(stdout.contains("--from <rev> --to <rev>"));
            }
            if command == "commit" {
                assert!(stdout.contains("--allow-corrupt"));
            }
        }
    }
}

#[test]
fn failed_adapter_diff_preserves_original_history_and_snapshots() {
    let ws = Workspace::new();
    let python = std::env::var("OFFICEGIT_PYTHON").unwrap_or_else(|_| "python".into());
    let file = "invalid.pptx";
    let path = ws.0.join(file);
    let first_bytes = b"invalid first package";
    fs::write(&path, first_bytes).unwrap();
    ws.call(&["init"], 0);
    let document = ws.call(&["add", file], 0);
    let first = commit_corrupt(&ws, file, "first");
    fs::write(&path, b"invalid second package").unwrap();
    let second = commit_corrupt(&ws, file, "second");
    let document_id = value(&document, "documentId");
    let history_path =
        ws.0.join(".officegit/revisions")
            .join(format!("{document_id}.json"));
    let history = fs::read(&history_path).unwrap();
    let current = fs::read(&path).unwrap();
    let error = ws.call_with_python(
        &[
            "diff",
            file,
            "--from",
            value(&first, "rev_id"),
            "--to",
            value(&second, "rev_id"),
        ],
        9,
        Some(&python),
    );
    assert_eq!(value(&error, "code"), "ADAPTER_ERROR");
    assert_eq!(fs::read(&history_path).unwrap(), history);
    assert_eq!(fs::read(&path).unwrap(), current);
    let objects = ws.0.join(".officegit/objects");
    assert_eq!(
        fs::read(objects.join(value(&first, "digest_sha256"))).unwrap(),
        first_bytes
    );
    assert_eq!(
        fs::read(objects.join(value(&second, "digest_sha256"))).unwrap(),
        current
    );
}

#[test]
fn missing_or_corrupt_history_never_starts_a_new_chain() {
    let ws = Workspace::new();
    let file = "history.bin";
    let original = ws.0.join(file);
    fs::write(&original, b"first").unwrap();
    ws.call(&["init"], 0);
    let doc = ws.call(&["add", file], 0);
    assert_eq!(ws.call(&["log", file], 0).get("head"), Some(&J::Null));
    let first = ws.call(&["commit", file, "-m", "first"], 0);
    assert_eq!(first.get("parent"), Some(&J::Null));
    let second = ws.call(&["commit", file, "-m", "second"], 0);
    let index =
        ws.0.join(".officegit/revisions")
            .join(format!("{}.json", value(&doc, "documentId")));
    let intact = fs::read(&index).unwrap();
    let displaced = index.with_extension("backup");
    fs::rename(&index, &displaced).unwrap();
    fs::write(&original, b"unsnapshotted change").unwrap();
    let object_dir = ws.0.join(".officegit/objects");
    let snapshot_count = fs::read_dir(&object_dir).unwrap().count();

    let reject_history = || {
        for args in [
            vec!["log", file],
            vec!["commit", file, "-m", "must not fork"],
            vec![
                "commit",
                file,
                "-m",
                "must not fork",
                "--expected-head",
                "null",
            ],
        ] {
            assert_eq!(value(&ws.call(&args, 8), "code"), "INTEGRITY");
        }
        assert_eq!(fs::read_dir(&object_dir).unwrap().count(), snapshot_count);
        assert_eq!(fs::read(&original).unwrap(), b"unsnapshotted change");
    };
    reject_history();
    assert!(!index.exists());
    for damaged in [b"{".as_slice(), b"[]"] {
        fs::write(&index, damaged).unwrap();
        reject_history();
        assert_eq!(fs::read(&index).unwrap(), damaged);
    }
    let J::Obj(mut truncated) = parse(std::str::from_utf8(&intact).unwrap()).unwrap() else {
        panic!("Expected checksummed history index");
    };
    truncated.insert("revisions".into(), J::Arr(vec![first]));
    let truncated = J::Obj(truncated).to_string();
    fs::write(&index, &truncated).unwrap();
    reject_history();
    assert_eq!(fs::read_to_string(&index).unwrap(), truncated);
    fs::write(&index, &intact).unwrap();
    assert_eq!(
        value(&ws.call(&["log", file], 0), "head"),
        value(&second, "rev_id")
    );
    let third = ws.call(&["commit", file, "-m", "third"], 0);
    assert_eq!(value(&third, "parent"), value(&second, "rev_id"));
}

#[test]
fn legacy_nonempty_index_keeps_its_head_after_commit() {
    let ws = Workspace::new();
    let file = "legacy.bin";
    fs::write(ws.0.join(file), b"legacy fixture").unwrap();
    ws.call(&["init"], 0);
    let doc = ws.call(&["add", file], 0);
    let first = ws.call(&["commit", file, "-m", "first"], 0);
    let rev = value(&first, "rev_id");
    let index =
        ws.0.join(".officegit/revisions")
            .join(format!("{}.json", value(&doc, "documentId")));
    fs::write(index, J::Arr(vec![first.clone()]).to_string()).unwrap();
    assert_eq!(value(&ws.call(&["log", file], 0), "head"), rev);
    let second = ws.call(&["commit", file, "-m", "second", "--expected-head", rev], 0);
    assert_eq!(value(&second, "parent"), rev);
    assert_eq!(
        ws.call(&["log", file], 0).get("revisions"),
        Some(&J::Arr(vec![first, second]))
    );
}

#[test]
fn moved_original_keeps_history_export_and_restore_preview() {
    let ws = Workspace::new();
    let parked = ws.0.join("moved");
    let file = "original/实验.bin";
    let original = ws.0.join(file);
    fs::create_dir(original.parent().unwrap()).unwrap();
    fs::write(&original, b"committed bytes").unwrap();
    ws.call(&["init"], 0);
    let doc = ws.call(&["add", file], 0);
    let first = ws.call(&["commit", file, "-m", "first"], 0);
    let rev = value(&first, "rev_id");
    fs::write(&original, b"newer bytes").unwrap();
    fs::rename(original.parent().unwrap(), &parked).unwrap();

    let log = ws.call(&["log", file], 0);
    assert_eq!(value(&log, "documentId"), value(&doc, "documentId"));
    assert_eq!(value(&log, "head"), rev);
    let export = ["export", file, "--rev", rev, "--out", "export.bin"];
    let lock = ws.0.join(".officegit/write.lock");
    fs::write(&lock, b"synthetic lock").unwrap();
    assert_eq!(value(&ws.call(&export, 5), "code"), "UNSAFE");
    assert!(!ws.0.join("export.bin").exists());
    fs::remove_file(lock).unwrap();
    ws.call(&export, 0);
    ws.call(&export, 5);
    ws.call(
        &[
            "export",
            file,
            "--rev",
            rev,
            "--out",
            ".officegit/unused.bin",
        ],
        2,
    );
    ws.call(
        &[
            "export",
            "moved/实验.bin",
            "--rev",
            rev,
            "--out",
            "unbound.bin",
        ],
        2,
    );
    assert_eq!(
        fs::read(ws.0.join("export.bin")).unwrap(),
        b"committed bytes"
    );

    let preview = ws.call(&["restore", file, "--rev", rev], 0);
    let binding = preview.get("binding").unwrap();
    assert_eq!(value(binding, "documentId"), value(&doc, "documentId"));
    assert_eq!(binding.get("expectedDigest"), Some(&J::Null));
    assert_eq!(
        value(binding, "targetDigest"),
        value(&first, "digest_sha256")
    );
    let apply = [
        "restore",
        file,
        "--rev",
        rev,
        "--apply",
        value(&preview, "previewId"),
        "--assume-closed",
    ];
    assert_eq!(value(&ws.call(&apply, 5), "code"), "UNSAFE");
    assert!(!original.exists());
    fs::create_dir(original.parent().unwrap()).unwrap();
    fs::write(&original, b"replacement at old path").unwrap();
    assert_eq!(value(&ws.call(&apply, 5), "code"), "UNSAFE");
    assert_eq!(fs::read(&original).unwrap(), b"replacement at old path");
    assert_eq!(fs::read(parked.join("实验.bin")).unwrap(), b"newer bytes");
}

#[test]
fn lifecycle_and_refusal_paths() {
    let ws = Workspace::new();
    let file = "实验.xlsx";
    let original = b"PK\x05\x06\0\0\0\0\0\0\0\0\0\0\0\0\0\0\0\0\x01\0a";
    let updated = b"PK\x05\x06\0\0\0\0\0\0\0\0\0\0\0\0\0\0\0\0\x01\0b";
    let path = ws.0.join(file);
    fs::write(&path, original).unwrap();
    ws.call(&["init"], 0);
    assert_eq!(
        value(&ws.call(&["status", file], 0), "diskState"),
        "untracked"
    );
    let doc = ws.call(&["add", file], 0);
    ws.call(&["add", "./实验.xlsx"], 2);
    fs::write(ws.0.join("copy.xlsx"), original).unwrap();
    assert_ne!(
        value(&ws.call(&["add", "copy.xlsx"], 0), "documentId"),
        value(&doc, "documentId")
    );
    let state = ws.call(&["status", file], 0);
    assert_eq!(value(&state, "diskState"), "clean");
    assert_eq!(value(&state, "memoryState"), "unknown");
    assert_eq!(state.get("canOverwrite"), Some(&J::Bool(false)));
    let first = ws.call(
        &[
            "commit",
            file,
            "-m",
            "初版 \"测试\" 🐉",
            "--expected-head",
            "null",
        ],
        0,
    );
    let first_id = value(&first, "rev_id");
    fs::write(&path, updated).unwrap();
    assert_eq!(
        value(&ws.call(&["status", file], 0), "diskState"),
        "modified"
    );
    let second = ws.call(
        &[
            "commit",
            file,
            "-m",
            "更新",
            "--expected-head",
            first_id,
            "--author",
            "测试者",
        ],
        0,
    );
    assert_eq!(value(&second, "parent"), first_id);
    assert_eq!(value(&second, "author"), "测试者");
    assert_eq!(
        value(
            &ws.call(
                &["commit", file, "-m", "stale", "--expected-head", first_id],
                4
            ),
            "code"
        ),
        "STALE_HEAD"
    );
    let history = ws.call(&["log", file], 0);
    assert_eq!(value(&history, "head"), value(&second, "rev_id"));
    assert_eq!(
        history.get("revisions"),
        Some(&J::Arr(vec![first.clone(), second]))
    );
    let export = ["export", file, "--rev", first_id, "--out", "export.xlsx"];
    ws.call(&export, 0);
    ws.call(&export, 5);
    assert_eq!(fs::read(ws.0.join("export.xlsx")).unwrap(), original);
    let preview_args = ["restore", file, "--rev", first_id];
    let stale_preview = ws.call(&preview_args, 0);
    let stale_id = value(&stale_preview, "previewId");
    assert_eq!(fs::read(&path).unwrap(), updated);
    ws.call(
        &["restore", file, "--rev", first_id, "--apply", stale_id],
        5,
    );
    assert_eq!(fs::read(&path).unwrap(), updated);
    fs::write(&path, b"independent edit").unwrap();
    ws.call(
        &[
            "restore",
            file,
            "--rev",
            first_id,
            "--apply",
            stale_id,
            "--assume-closed",
        ],
        5,
    );
    assert_eq!(fs::read(&path).unwrap(), b"independent edit");
    let preview = ws.call(&preview_args, 0);
    let preview_id = value(&preview, "previewId");
    let apply = [
        "restore",
        file,
        "--rev",
        first_id,
        "--apply",
        preview_id,
        "--assume-closed",
    ];
    let restored = ws.call(&apply, 0);
    let backup =
        ws.0.join(".officegit/objects")
            .join(value(&restored, "backupDigest"));
    assert_eq!(fs::read(backup).unwrap(), b"independent edit");
    assert_eq!(fs::read(&path).unwrap(), original);
    ws.call(&apply, 5);
    let object =
        ws.0.join(".officegit/objects")
            .join(value(&first, "digest_sha256"));
    fs::write(object, b"corrupt snapshot").unwrap();
    ws.call(
        &["export", file, "--rev", first_id, "--out", "corrupt.xlsx"],
        8,
    );
    assert!(!ws.0.join("corrupt.xlsx").exists());
}

#[test]
fn json_and_version() {
    let raw = r#"{"test":[1,-2.5e+4,null,true,"\ud83d\udc09","\u0000"]}"#;
    let parsed = parse(raw).unwrap();
    assert_eq!(parse(&parsed.to_string()), Some(parsed));
    assert_eq!(
        json::obj([("size", json::n(42))])
            .get("size")
            .and_then(J::uint),
        Some(42)
    );
    for invalid in ["[1,]", "01", r#""\ud800""#, r#"{"a":1,"a":2}"#] {
        assert!(parse(invalid).is_none());
    }
    let result = Command::new(env!("CARGO_BIN_EXE_officegit"))
        .arg("--version")
        .output()
        .unwrap();
    assert!(result.status.success());
    assert_eq!(
        String::from_utf8(result.stdout).unwrap().trim(),
        concat!("officegit ", env!("CARGO_PKG_VERSION"))
    );
}

#[test]
fn semantic_diff_preserves_group_connector_and_unsupported_contracts() {
    let ws = Workspace::new();
    let python = std::env::var_os("OFFICEGIT_PYTHON").unwrap_or_else(|| "python".into());
    let fixtures = r#"
import sys
from pathlib import Path
from pptx import Presentation
from pptx.util import Inches
from zipfile import ZipFile, ZIP_DEFLATED

root = Path(sys.argv[1])
def presentation(path, text):
    deck = Presentation()
    slide = deck.slides.add_slide(deck.slide_layouts[6])
    outer = slide.shapes.add_group_shape()
    inner = outer.shapes.add_group_shape()
    shape = inner.shapes.add_textbox(Inches(1), Inches(1), Inches(2), Inches(1))
    shape.text = text
    deck.save(path)
    return slide.slide_id, outer.shape_id, inner.shape_id, shape.shape_id, outer.name, inner.name

ppt_ids = presentation(root / "ppt-before.pptx", "OLD")
presentation(root / "ppt-after.pptx", "NEW")
ns = "http://schemas.microsoft.com/office/visio/2012/main"
rel_ns = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
pkg_ns = "http://schemas.openxmlformats.org/package/2006/relationships"
def diagram(path, port, part, begin_y, end_y, ordinary):
    pages = f'<Pages xmlns="{ns}" xmlns:r="{rel_ns}"><Page ID="0" Name="Main"><Rel r:id="rId1"/></Page></Pages>'
    rels = f'<Relationships xmlns="{pkg_ns}"><Relationship Id="rId1" Type="http://schemas.microsoft.com/visio/2010/relationships/page" Target="page1.xml"/></Relationships>'
    line = '' if ordinary == "absent" else f'<Shape ID="90" Name="Line"><Cell N="BeginX" V="2"/><Cell N="BeginY" V="{begin_y}"/><Cell N="EndX" V="8"/><Cell N="EndY" V="{end_y}"/><Cell N="OneD" V="1"/><Cell N="Type" V="Line"/></Shape>'
    glue = '' if ordinary or not port else f'<Connect FromSheet="90" FromCell="EndX" ToSheet="32" ToCell="{port}" ToPart="{part}"/>'
    page = f'<PageContents xmlns="{ns}"><Shapes><Shape ID="31" Name="NodeA"/><Shape ID="32" Name="NodeB"/>{line}</Shapes><Connects>{glue}</Connects></PageContents>'
    with ZipFile(path, "w", ZIP_DEFLATED) as package:
        package.writestr("visio/pages/pages.xml", pages)
        package.writestr("visio/pages/_rels/pages.xml.rels", rels)
        package.writestr("visio/pages/page1.xml", page)

diagram(root / "visio-before.vsdx", "Connections.X1", "100", "4", "6", False)
diagram(root / "visio-after.vsdx", "Connections.X2", "101", "5", "7", False)
diagram(root / "line-before.vsdx", None, None, "4", "6", "absent")
diagram(root / "line-after.vsdx", None, None, "4", "6", True)
print("|".join(map(str, ppt_ids)))
"#;
    let generated = Command::new(&python)
        .args(["-B", "-c", fixtures])
        .arg(&ws.0)
        .output()
        .unwrap();
    assert!(
        generated.status.success(),
        "fixture generation failed: {}",
        String::from_utf8_lossy(&generated.stderr)
    );
    let generated_ids = String::from_utf8(generated.stdout).unwrap();
    let ids: Vec<&str> = generated_ids.trim().split('|').collect();
    assert_eq!(ids.len(), 6);
    ws.call(&["init"], 0);

    let compare = |file: &str, before_name: &str, after_name: &str| {
        fs::copy(ws.0.join(before_name), ws.0.join(file)).unwrap();
        ws.call(&["add", file], 0);
        let first = ws.call(&["commit", file, "-m", "before"], 0);
        let first_id = value(&first, "rev_id").to_owned();
        fs::copy(ws.0.join(after_name), ws.0.join(file)).unwrap();
        let second = ws.call(
            &["commit", file, "-m", "after", "--expected-head", &first_id],
            0,
        );
        let second_id = value(&second, "rev_id").to_owned();
        ws.call(&["diff", file, "--from", &first_id, "--to", &second_id], 0)
    };
    let ppt = compare("deck.pptx", "ppt-before.pptx", "ppt-after.pptx");
    assert_eq!(ppt.get("format").and_then(J::str), Some("pptx"));
    let ppt_changes = match ppt.get("changes") {
        Some(J::Arr(changes)) => changes,
        other => panic!("missing PPT changes: {other:?}"),
    };
    let text_change = ppt_changes
        .iter()
        .find(|change| change.get("type").and_then(J::str) == Some("text_change"))
        .unwrap();
    assert_eq!(
        text_change.get("slide_id").and_then(J::uint),
        ids[0].parse().ok()
    );
    assert_eq!(text_change.get("shape_id").and_then(J::str), Some(ids[3]));
    assert_eq!(text_change.get("before").and_then(J::str), Some("OLD"));
    assert_eq!(text_change.get("after").and_then(J::str), Some("NEW"));
    let group_path = match text_change.get("group_path") {
        Some(J::Arr(path)) => path,
        other => panic!("missing PPT group_path: {other:?}"),
    };
    assert_eq!(group_path.len(), 2);
    assert_eq!(group_path[0].get("shape_id").and_then(J::str), Some(ids[1]));
    assert_eq!(
        group_path[0].get("shape_name").and_then(J::str),
        Some(ids[4])
    );
    assert_eq!(group_path[1].get("shape_id").and_then(J::str), Some(ids[2]));
    assert_eq!(
        group_path[1].get("shape_name").and_then(J::str),
        Some(ids[5])
    );
    let ppt_unsupported = match ppt.get("unsupported") {
        Some(J::Arr(items)) => items,
        other => panic!("missing PPT unsupported: {other:?}"),
    };
    assert!(
        ppt_unsupported
            .iter()
            .any(|item| item.str() == Some("group_structure"))
    );

    let visio = compare("diagram.vsdx", "visio-before.vsdx", "visio-after.vsdx");
    assert_eq!(visio.get("format").and_then(J::str), Some("vsdx"));
    let visio_changes = match visio.get("changes") {
        Some(J::Arr(changes)) => changes,
        other => panic!("missing Visio changes: {other:?}"),
    };
    let topology = visio_changes
        .iter()
        .find(|change| change.get("type").and_then(J::str) == Some("topology_change"))
        .unwrap();
    assert_eq!(topology.get("connector_id").and_then(J::str), Some("90"));
    assert_eq!(
        topology.get("before").unwrap().get("end").and_then(J::str),
        Some("32")
    );
    assert_eq!(
        topology.get("after").unwrap().get("end").and_then(J::str),
        Some("32")
    );
    assert_eq!(
        topology.get("before").unwrap().get("end_glue").unwrap(),
        &J::Arr(vec![obj([
            ("to_sheet", s("32")),
            ("to_cell", s("Connections.X1")),
            ("to_part", s("100")),
        ])])
    );
    assert_eq!(
        topology.get("after").unwrap().get("end_glue").unwrap(),
        &J::Arr(vec![obj([
            ("to_sheet", s("32")),
            ("to_cell", s("Connections.X2")),
            ("to_part", s("101")),
        ])])
    );
    let geometry = visio_changes
        .iter()
        .find(|change| change.get("type").and_then(J::str) == Some("connector_geometry_change"))
        .unwrap();
    assert_eq!(geometry.get("connector_id").and_then(J::str), Some("90"));
    assert_eq!(
        geometry
            .get("before")
            .unwrap()
            .get("begin_position")
            .unwrap()
            .get("y")
            .and_then(J::str),
        Some("4")
    );
    assert_eq!(
        geometry
            .get("after")
            .unwrap()
            .get("begin_position")
            .unwrap()
            .get("y")
            .and_then(J::str),
        Some("5")
    );
    let visio_unsupported = match visio.get("unsupported") {
        Some(J::Arr(items)) => items,
        other => panic!("missing Visio unsupported: {other:?}"),
    };
    assert!(
        visio_unsupported
            .iter()
            .any(|item| item.str() == Some("connector_routing"))
    );

    let line = compare("ordinary.vsdx", "line-before.vsdx", "line-after.vsdx");
    let line_changes = match line.get("changes") {
        Some(J::Arr(changes)) => changes,
        other => panic!("missing ordinary line changes: {other:?}"),
    };
    assert_eq!(line_changes.len(), 1);
    assert_eq!(
        line_changes[0].get("type").and_then(J::str),
        Some("shape_added")
    );
}

#[test]
fn core_diff_preserves_adapter_changes_and_unsupported() {
    let ws = Workspace::new();
    let python = std::env::var_os("OFFICEGIT_PYTHON").unwrap_or_else(|| "python".into());
    let generate = r#"
import sys
from zipfile import ZIP_DEFLATED, ZipFile
ns = "http://schemas.microsoft.com/office/visio/2012/main"
rns = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
pkg = "http://schemas.openxmlformats.org/package/2006/relationships"
pages = f'<Pages xmlns="{ns}" xmlns:r="{rns}"><Page ID="0" Name="Main"><Rel r:id="rId1"/></Page></Pages>'
rels = f'<Relationships xmlns="{pkg}"><Relationship Id="rId1" Type="http://schemas.microsoft.com/visio/2010/relationships/page" Target="page1.xml"/></Relationships>'
page = f'<PageContents xmlns="{ns}"><Shapes><Shape ID="1" Name="Node"><Text>{sys.argv[2]}</Text></Shape><Shape ID="10" Name="Line"><Cell N="BeginX" V="2"/><Cell N="BeginY" V="3"/><Cell N="EndX" V="{sys.argv[3]}"/><Cell N="EndY" V="3"/></Shape></Shapes><Connects><Connect FromSheet="10" FromCell="EndX" ToSheet="1" ToCell="{sys.argv[4]}" ToPart="3"/></Connects></PageContents>'
with ZipFile(sys.argv[1], 'w', ZIP_DEFLATED) as archive:
    archive.writestr('visio/pages/pages.xml', pages)
    archive.writestr('visio/pages/_rels/pages.xml.rels', rels)
    archive.writestr('visio/pages/page1.xml', page)
"#;
    let file = "connected.vsdx";
    let path = ws.0.join(file);
    let create = |text: &str, end_x: &str, port: &str| {
        let output = Command::new(&python)
            .args(["-B", "-c", generate])
            .arg(&path)
            .arg(text)
            .arg(end_x)
            .arg(port)
            .output()
            .unwrap();
        assert!(
            output.status.success(),
            "{}",
            String::from_utf8_lossy(&output.stderr)
        );
    };
    create("Before", "5", "Connections.X1");
    ws.call(&["init"], 0);
    ws.call(&["add", file], 0);
    let first = ws.call(&["commit", file, "-m", "before"], 0);
    let first_id = value(&first, "rev_id").to_owned();
    create("After", "8", "Connections.X2");
    let second = ws.call(&["commit", file, "-m", "after"], 0);
    let second_id = value(&second, "rev_id").to_owned();
    let diff = ws.call_with_python(
        &["diff", file, "--from", &first_id, "--to", &second_id],
        0,
        Some(python.to_str().unwrap()),
    );
    let changes = match diff.get("changes") {
        Some(J::Arr(changes)) => changes,
        _ => panic!("Expected semantic changes"),
    };
    assert!(
        changes
            .iter()
            .any(|change| { change.get("type").and_then(J::str) == Some("text_change") })
    );
    let topology = changes
        .iter()
        .find(|change| change.get("type").and_then(J::str) == Some("topology_change"))
        .unwrap();
    assert_eq!(topology.get("connector_id").and_then(J::str), Some("10"));
    assert_eq!(
        topology.get("before").unwrap().get("end").and_then(J::str),
        Some("1")
    );
    assert_eq!(
        topology.get("after").unwrap().get("end").and_then(J::str),
        Some("1")
    );
    assert_eq!(
        diff.get("unsupported").unwrap(),
        &J::Arr(vec![
            s("shapesheet_formulas"),
            s("layers"),
            s("masters"),
            s("connector_routing"),
        ])
    );
}

#[cfg(windows)]
#[test]
fn restore_refuses_open_writer() {
    use std::os::windows::fs::OpenOptionsExt;
    let ws = Workspace::new();
    let path = ws.0.join("busy.bin");
    fs::write(&path, b"first").unwrap();
    ws.call(&["init"], 0);
    ws.call(&["add", "busy.bin"], 0);
    let commit = ws.call(&["commit", "busy.bin", "-m", "first"], 0);
    let rev = value(&commit, "rev_id");
    fs::write(&path, b"second").unwrap();
    let preview = ws.call(&["restore", "busy.bin", "--rev", rev], 0);
    let writer = fs::OpenOptions::new()
        .write(true)
        .share_mode(7)
        .open(&path)
        .unwrap();
    ws.call(
        &[
            "restore",
            "busy.bin",
            "--rev",
            rev,
            "--apply",
            value(&preview, "previewId"),
            "--assume-closed",
        ],
        5,
    );
    drop(writer);
    assert_eq!(fs::read(path).unwrap(), b"second");
}

fn commit_corrupt(ws: &Workspace, file: &str, message: &str) -> J {
    let response = ws.response(&["commit", file, "-m", message, "--allow-corrupt"], 0, None);
    assert_eq!(
        response.get("warnings"),
        Some(&J::Arr(vec![s(
            "CORRUPT_ARCHIVE: committed raw bytes; semantic diff may fail"
        )]))
    );
    response.get("data").unwrap().clone()
}

fn truncated_xlsx(ws: &Workspace) -> (&'static str, Vec<u8>, J) {
    let file = "truncated.xlsx";
    let zip = b"PK\x05\x06\0\0\0\0\0\0\0\0\0\0\0\0\0\0\0\0\x01\0a";
    let path = ws.0.join(file);
    fs::write(&path, zip).unwrap();
    ws.call(&["init"], 0);
    ws.call(&["add", file], 0);
    let first = ws.call(&["commit", file, "-m", "complete"], 0);
    let truncated = zip[..zip.len() - 1].to_vec();
    fs::write(&path, &truncated).unwrap();
    (file, truncated, first)
}

#[test]
fn commit_rejects_truncated_xlsx_without_writing_snapshot() {
    let ws = Workspace::new();
    let (file, _, first) = truncated_xlsx(&ws);
    let error = ws.call(&["commit", file, "-m", "truncated"], 8);
    assert_eq!(value(&error, "code"), "INTEGRITY");
    assert!(value(&error, "message").contains("--allow-corrupt"));
    let log = ws.call(&["log", file], 0);
    assert_eq!(value(&log, "head"), value(&first, "rev_id"));
    assert_eq!(log.get("revisions"), Some(&J::Arr(vec![first])));
    assert_eq!(
        fs::read_dir(ws.0.join(".officegit/objects"))
            .unwrap()
            .count(),
        1
    );
}

#[test]
fn commit_allows_and_exports_truncated_xlsx_with_warning() {
    let ws = Workspace::new();
    let (file, truncated, first) = truncated_xlsx(&ws);
    let forced = commit_corrupt(&ws, file, "truncated");
    let rev = value(&forced, "rev_id");
    assert_eq!(value(&forced, "parent"), value(&first, "rev_id"));
    assert_eq!(value(&ws.call(&["log", file], 0), "head"), rev);
    ws.call(&["export", file, "--rev", rev, "--out", "export.xlsx"], 0);
    assert_eq!(fs::read(ws.0.join("export.xlsx")).unwrap(), truncated);
}

#[cfg(windows)]
#[test]
fn restore_retries_same_preview_after_sharing_violation() {
    use std::os::windows::fs::OpenOptionsExt;

    let ws = Workspace::new();
    let file = "busy.bin";
    let path = ws.0.join(file);
    let target = b"target\0\xff";
    let original = b"original\0\xfe";
    fs::write(&path, target).unwrap();
    ws.call(&["init"], 0);
    ws.call(&["add", file], 0);
    let commit = ws.call(&["commit", file, "-m", "first"], 0);
    let rev = value(&commit, "rev_id");
    fs::write(&path, original).unwrap();
    let preview = ws.call(&["restore", file, "--rev", rev], 0);
    let apply = [
        "restore",
        file,
        "--rev",
        rev,
        "--apply",
        value(&preview, "previewId"),
        "--assume-closed",
    ];
    let reader = fs::OpenOptions::new()
        .read(true)
        .share_mode(1)
        .open(&path)
        .unwrap();
    let error = ws.call(&apply, 5);
    assert_eq!(value(&error, "code"), "UNSAFE");
    assert!(value(&error, "message").contains("Replacement refused:"));
    assert_eq!(fs::read(&path).unwrap(), original);
    drop(reader);
    ws.call(&apply, 0);
    assert_eq!(fs::read(&path).unwrap(), target);
    ws.call(&apply, 5);
}
