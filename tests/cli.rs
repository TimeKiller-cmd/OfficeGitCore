#[path = "../src/json.rs"]
mod json;
use json::{J, parse};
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
        let result = Command::new(env!("CARGO_BIN_EXE_officegit"))
            .args(args)
            .arg("--workspace")
            .arg(&self.0)
            .arg("--json")
            .output()
            .unwrap();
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
        assert_eq!(response.get("warnings"), Some(&J::Arr(vec![])));
        response
            .get(if code == 0 { "data" } else { "error" })
            .unwrap()
            .clone()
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
fn lifecycle_and_refusal_paths() {
    let ws = Workspace::new();
    let file = "实验.xlsx";
    let original = b"PK\x03\x04\x00\xff original fixture";
    let updated = b"PK\x03\x04\x00\xfd updated fixture";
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

#[cfg(windows)]
#[test]
fn restore_refuses_open_writer() {
    use std::os::windows::fs::OpenOptionsExt;
    let ws = Workspace::new();
    let path = ws.0.join("busy.xlsx");
    fs::write(&path, b"first").unwrap();
    ws.call(&["init"], 0);
    ws.call(&["add", "busy.xlsx"], 0);
    let commit = ws.call(&["commit", "busy.xlsx", "-m", "first"], 0);
    let rev = value(&commit, "rev_id");
    fs::write(&path, b"second").unwrap();
    let preview = ws.call(&["restore", "busy.xlsx", "--rev", rev], 0);
    let writer = fs::OpenOptions::new()
        .write(true)
        .share_mode(7)
        .open(&path)
        .unwrap();
    ws.call(
        &[
            "restore",
            "busy.xlsx",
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
