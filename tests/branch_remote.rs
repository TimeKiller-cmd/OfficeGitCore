#[path = "../src/json.rs"]
mod json;

use json::{J, n, obj, parse, s};
use std::{
    fs,
    path::{Path, PathBuf},
    process::Command,
    sync::atomic::{AtomicUsize, Ordering},
};

struct Workspace(PathBuf);

impl Workspace {
    fn new() -> Self {
        static NEXT: AtomicUsize = AtomicUsize::new(0);
        let parent = std::env::temp_dir();
        let root = parent.join(format!(
            "officegit-branch-{}-{}-{}",
            std::process::id(),
            std::time::SystemTime::now()
                .duration_since(std::time::UNIX_EPOCH)
                .unwrap()
                .as_nanos(),
            NEXT.fetch_add(1, Ordering::Relaxed)
        ));
        fs::create_dir(&root).unwrap();
        Self(root)
    }

    fn call(&self, code: i32, args: &[&str]) -> J {
        let output = Command::new(env!("CARGO_BIN_EXE_officegit"))
            .args(args)
            .arg("--workspace")
            .arg(&self.0)
            .arg("--json")
            .output()
            .unwrap();
        let stdout = String::from_utf8(output.stdout).unwrap();
        assert_eq!(
            output.status.code(),
            Some(code),
            "{args:?}: {stdout} {}",
            String::from_utf8_lossy(&output.stderr)
        );
        let response = parse(&stdout).unwrap();
        assert_eq!(response.get("v").and_then(J::uint), Some(1));
        assert_eq!(response.get("ok"), Some(&J::Bool(code == 0)));
        assert!(!text(&response, "requestId").is_empty());
        response
            .get(if code == 0 { "data" } else { "error" })
            .unwrap()
            .clone()
    }

    fn write(&self, value: &str) {
        fs::write(self.0.join("doc.txt"), value).unwrap();
    }

    fn read(&self) -> String {
        fs::read_to_string(self.0.join("doc.txt")).unwrap()
    }

    fn meta(&self, kind: &str, name: &str) -> PathBuf {
        self.0.join(".officegit").join(kind).join(name)
    }
}

impl Drop for Workspace {
    fn drop(&mut self) {
        fs::remove_dir_all(&self.0).unwrap();
    }
}

fn text<'a>(object: &'a J, key: &str) -> &'a str {
    object.get(key).and_then(J::str).unwrap()
}

fn items<'a>(object: &'a J, key: &str) -> &'a [J] {
    let Some(J::Arr(items)) = object.get(key) else {
        panic!("missing {key}")
    };
    items
}

fn copy_tree(from: &Path, to: &Path) {
    fs::create_dir(to).unwrap();
    for entry in fs::read_dir(from).unwrap() {
        let entry = entry.unwrap();
        let path = to.join(entry.file_name());
        if entry.file_type().unwrap().is_dir() {
            copy_tree(&entry.path(), &path);
        } else {
            fs::copy(entry.path(), path).unwrap();
        }
    }
}

#[test]
fn branches_fork_switch_and_delete_without_losing_history() {
    let workspace = Workspace::new();
    workspace.call(0, &["init"]);
    assert!(items(&workspace.call(0, &["list"]), "documents").is_empty());
    workspace.write("initial");
    let document = workspace.call(0, &["add", "doc.txt"]);
    let doc_id = text(&document, "documentId");
    let initial = workspace.call(0, &["branch", "list", "doc.txt"]);
    assert_eq!(text(&initial, "currentBranch"), "main");
    assert_eq!(
        items(&initial, "branches"),
        &[obj([("name", s("main")), ("head", J::Null)])]
    );
    let status = workspace.call(0, &["status", "doc.txt"]);
    assert_eq!(status.get("remoteUrl"), Some(&J::Null));
    assert_eq!(text(&status, "branch"), "main");
    workspace.call(0, &["branch", "create", "doc.txt", "--name", "unborn"]);
    workspace.call(0, &["branch", "switch", "doc.txt", "--name", "unborn"]);
    workspace.call(0, &["branch", "switch", "doc.txt", "--name", "main"]);
    let first = workspace.call(
        0,
        &[
            "commit",
            "doc.txt",
            "-m",
            "first",
            "--expected-head",
            "null",
        ],
    );
    assert_eq!(text(&first, "branch"), "main");
    let first_id = text(&first, "rev_id");
    for name in ["main", "../bad", "feature name"] {
        workspace.call(2, &["branch", "create", "doc.txt", "--name", name]);
    }
    workspace.call(0, &["branch", "create", "doc.txt", "--name", "feature"]);
    workspace.write("main change");
    let main = workspace.call(0, &["commit", "doc.txt", "-m", "main change"]);
    let main_id = text(&main, "rev_id");
    let switch = ["branch", "switch", "doc.txt", "--name", "feature"];
    workspace.call(5, &switch);
    assert_eq!(workspace.read(), "main change");
    workspace.write("dirty");
    let mut confirmed = switch.to_vec();
    confirmed.push("--assume-closed");
    workspace.call(4, &confirmed);
    assert_eq!(workspace.read(), "dirty");
    let status = workspace.call(0, &["status", "doc.txt"]);
    assert_eq!(text(&status, "branch"), "main");
    assert_eq!(text(&status, "head"), main_id);
    workspace.write("main change");
    workspace.call(0, &confirmed);
    assert_eq!(workspace.read(), "initial");
    assert_eq!(
        fs::read(workspace.meta("objects", text(&main, "digest_sha256"))).unwrap(),
        b"main change"
    );
    workspace.write("feature change");
    workspace.call(
        4,
        &[
            "commit",
            "doc.txt",
            "-m",
            "stale",
            "--expected-head",
            main_id,
        ],
    );
    let feature = workspace.call(
        0,
        &[
            "commit",
            "doc.txt",
            "-m",
            "feature change",
            "--expected-head",
            first_id,
        ],
    );
    assert_eq!(text(&feature, "branch"), "feature");
    assert_eq!(text(&feature, "parent"), first_id);
    let data = workspace.call(0, &["list"]);
    let listed = &items(&data, "documents")[0];
    assert_eq!(text(listed, "documentId"), doc_id);
    assert_eq!(text(listed, "path"), text(&document, "path"));
    assert_eq!(text(listed, "head"), text(&feature, "rev_id"));
    assert_eq!(text(listed, "branch"), "feature");
    assert_eq!(text(listed, "diskState"), "clean");
    for name in ["main", "feature", "unknown"] {
        workspace.call(2, &["branch", "delete", "doc.txt", "--name", name]);
    }
    workspace.call(
        0,
        &[
            "branch",
            "switch",
            "doc.txt",
            "--name",
            "unborn",
            "--assume-closed",
        ],
    );
    assert_eq!(workspace.read(), "initial");
    workspace.call(
        0,
        &[
            "branch",
            "switch",
            "doc.txt",
            "--name",
            "main",
            "--assume-closed",
        ],
    );
    assert_eq!(workspace.read(), "main change");
    let data = workspace.call(0, &["branch", "delete", "doc.txt", "--name", "feature"]);
    assert!(
        !items(&data, "branches")
            .iter()
            .any(|entry| text(entry, "name") == "feature")
    );
    assert_eq!(
        items(&workspace.call(0, &["log", "doc.txt"]), "revisions").len(),
        3
    );
    fs::remove_file(workspace.0.join("doc.txt")).unwrap();
    assert_eq!(
        text(
            &items(&workspace.call(0, &["list"]), "documents")[0],
            "diskState"
        ),
        "missing"
    );
    workspace.call(
        5,
        &confirmed
            .iter()
            .map(|arg| if *arg == "feature" { "unborn" } else { *arg })
            .collect::<Vec<_>>(),
    );
}

#[test]
fn legacy_linear_history_without_branch_metadata_defaults_to_main() {
    let workspace = Workspace::new();
    workspace.call(0, &["init"]);
    workspace.write("legacy");
    let doc = workspace.call(0, &["add", "doc.txt"]);
    let filename = format!("{}.json", text(&doc, "documentId"));
    let mut revision = workspace.call(0, &["commit", "doc.txt", "-m", "legacy"]);
    let J::Obj(fields) = &mut revision else {
        unreachable!()
    };
    fields.remove("branch");
    fs::write(
        workspace.meta("revisions", &filename),
        J::Arr(vec![revision.clone()]).to_string(),
    )
    .unwrap();
    fs::remove_file(workspace.meta("branches", &filename)).unwrap();
    let status = workspace.call(0, &["status", "doc.txt"]);
    assert_eq!(text(&status, "branch"), "main");
    assert_eq!(status.get("head"), revision.get("rev_id"));
    let next = workspace.call(0, &["commit", "doc.txt", "-m", "new"]);
    assert_eq!(next.get("parent"), revision.get("rev_id"));
    assert!(workspace.meta("branches", &filename).is_file());
}

#[test]
fn directory_sync_transfers_valid_revisions_and_never_overwrites_disk() {
    let source = Workspace::new();
    let receiver = Workspace::new();
    let remote = Workspace::new();
    source.call(0, &["init"]);
    source.write("base");
    let doc = source.call(0, &["add", "doc.txt"]);
    let doc_id = text(&doc, "documentId");
    let filename = format!("{doc_id}.json");
    let base = source.call(0, &["commit", "doc.txt", "-m", "base"]);
    source.call(2, &["remote", "push", "doc.txt"]);
    source.call(
        2,
        &[
            "remote",
            "set",
            "doc.txt",
            "--url",
            "https://example.invalid",
        ],
    );
    source.call(2, &["remote", "set", "doc.txt", "--url", "."]);
    let data = source.call(
        0,
        &[
            "remote",
            "set",
            "doc.txt",
            "--url",
            remote.0.to_str().unwrap(),
        ],
    );
    assert_eq!(
        data.get("remoteUrl"),
        source.call(0, &["status", "doc.txt"]).get("remoteUrl")
    );
    source.call(2, &["remote", "pull", "doc.txt"]);
    copy_tree(&source.0.join(".officegit"), &receiver.0.join(".officegit"));
    let mut registry =
        parse(&fs::read_to_string(receiver.meta("", "registry.json")).unwrap()).unwrap();
    let J::Arr(entries) = &mut registry else {
        unreachable!()
    };
    let J::Obj(fields) = &mut entries[0] else {
        unreachable!()
    };
    fields.insert(
        "path".into(),
        s(fs::canonicalize(&receiver.0)
            .unwrap()
            .join("doc.txt")
            .to_str()
            .unwrap()),
    );
    fs::write(receiver.meta("", "registry.json"), registry.to_string()).unwrap();
    receiver.write("uncommitted local edits");
    source.call(0, &["branch", "create", "doc.txt", "--name", "feature"]);
    source.call(0, &["branch", "switch", "doc.txt", "--name", "feature"]);
    source.write("new remote version");
    let revision = source.call(0, &["commit", "doc.txt", "-m", "remote"]);
    let revision_id = text(&revision, "rev_id");
    let digest = text(&revision, "digest_sha256");
    let store = remote.0.join(".officegit-sync");
    let manifest = store.join("revisions").join(&filename);
    let object = store.join("objects").join(digest);
    let first_push = source.call(0, &["remote", "push", "doc.txt"]);
    assert_eq!(first_push.get("revisionsTransferred"), Some(&n(2)));
    assert_eq!(
        source
            .call(0, &["remote", "push", "doc.txt"])
            .get("revisionsTransferred"),
        Some(&n(0))
    );
    let metadata = parse(&fs::read_to_string(&manifest).unwrap()).unwrap();
    assert_eq!(
        text(metadata.get("refs").unwrap(), "currentBranch"),
        "feature"
    );
    receiver.call(4, &["remote", "push", "doc.txt"]);
    fs::write(store.join("write.lock"), "busy").unwrap();
    receiver.call(5, &["remote", "pull", "doc.txt"]);
    fs::remove_file(store.join("write.lock")).unwrap();
    let before = fs::read(receiver.meta("revisions", &filename)).unwrap();
    fs::write(&object, "broken").unwrap();
    receiver.call(8, &["remote", "pull", "doc.txt"]);
    assert_eq!(
        fs::read(receiver.meta("revisions", &filename)).unwrap(),
        before
    );
    fs::write(&object, "new remote version").unwrap();
    let pulled = receiver.call(0, &["remote", "pull", "doc.txt"]);
    assert_eq!(pulled.get("revisionsTransferred"), Some(&n(1)));
    assert_eq!(
        receiver
            .call(0, &["remote", "pull", "doc.txt"])
            .get("revisionsTransferred"),
        Some(&n(0))
    );
    assert_eq!(receiver.read(), "uncommitted local edits");
    let status = receiver.call(0, &["status", "doc.txt"]);
    assert_eq!(status.get("head"), base.get("rev_id"));
    assert_eq!(text(&status, "diskState"), "modified");
    receiver.call(
        0,
        &[
            "export",
            "doc.txt",
            "--rev",
            revision_id,
            "--out",
            "pulled.txt",
        ],
    );
    assert_eq!(
        fs::read_to_string(receiver.0.join("pulled.txt")).unwrap(),
        "new remote version"
    );
    let before = fs::read(&manifest).unwrap();
    source.write("next");
    let next = source.call(0, &["commit", "doc.txt", "-m", "next"]);
    fs::write(
        source.meta("objects", text(&next, "digest_sha256")),
        "tampered",
    )
    .unwrap();
    source.call(8, &["remote", "push", "doc.txt"]);
    assert_eq!(fs::read(manifest).unwrap(), before);
}
