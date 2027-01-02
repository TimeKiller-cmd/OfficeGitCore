#[path = "../src/json.rs"]
mod json;

use json::{J, n, obj, parse, s};
use std::{
    fs,
    io::{BufRead, BufReader, Read, Write},
    net::TcpStream,
    path::PathBuf,
    process::{Child, Command, Stdio},
    time::{Duration, SystemTime, UNIX_EPOCH},
};

struct Workspace(PathBuf);
impl Drop for Workspace {
    fn drop(&mut self) {
        let _ = fs::remove_dir_all(&self.0);
    }
}

struct Server(Child);
impl Drop for Server {
    fn drop(&mut self) {
        let _ = self.0.kill();
        let _ = self.0.wait();
    }
}

fn request(
    authority: &str,
    method: &str,
    target: &str,
    token: Option<&str>,
    body: &str,
) -> (u16, String) {
    let mut stream = TcpStream::connect(authority).unwrap();
    stream
        .set_read_timeout(Some(Duration::from_secs(15)))
        .unwrap();
    let auth = token.map_or(String::new(), |token| {
        format!("x-officegit-token: {token}\r\n")
    });
    write!(
        stream,
        "{method} {target} HTTP/1.1\r\nHost: {authority}\r\n{auth}Content-Length: {}\r\n\r\n{body}",
        body.len()
    )
    .unwrap();
    let mut response = String::new();
    stream.read_to_string(&mut response).unwrap();
    let (headers, body) = response.split_once("\r\n\r\n").unwrap();
    assert!(headers.contains("\r\nCache-Control: no-store\r\n"));
    (
        headers.split_whitespace().nth(1).unwrap().parse().unwrap(),
        body.into(),
    )
}

fn data(response: (u16, String)) -> J {
    assert_eq!(response.0, 200, "{}", response.1);
    let value = parse(&response.1).unwrap();
    assert_eq!(value.get("v").and_then(J::uint), n(1).uint());
    assert_eq!(value.get("ok"), Some(&J::Bool(true)));
    value.get("data").unwrap().clone()
}

#[test]
fn serve_workspace_over_tcp() {
    let root = Workspace(std::env::temp_dir().join(format!(
            "officegit-serve-{}-{}",
            std::process::id(),
            SystemTime::now()
                .duration_since(UNIX_EPOCH)
                .unwrap()
                .as_nanos()
        )));
    fs::create_dir(&root.0).unwrap();
    let ui = root.0.join("ui");
    fs::create_dir(&ui).unwrap();
    fs::write(ui.join("index.html"), "<h1>OfficeGit</h1>").unwrap();
    fs::write(ui.join("styles.css"), "body {}").unwrap();
    fs::write(ui.join("app.js"), "void 0;").unwrap();
    let doc = root.0.join("draft + notes.txt");
    fs::write(&doc, "one\ntwo\n").unwrap();
    let exe = env!("CARGO_BIN_EXE_officegit");
    assert!(
        Command::new(exe)
            .args(["init", "--workspace"])
            .arg(&root.0)
            .output()
            .unwrap()
            .status
            .success()
    );
    let mut server = Server(
        Command::new(exe)
            .args(["serve", "--port", "0", "--workspace"])
            .arg(&root.0)
            .arg("--ui-dir")
            .arg(&ui)
            .stdout(Stdio::piped())
            .spawn()
            .unwrap(),
    );
    let reader = BufReader::new(server.0.stdout.take().unwrap());
    let (send, receive) = std::sync::mpsc::channel();
    std::thread::spawn(move || {
        let _ = send.send(reader.lines().next().transpose());
    });
    let ready = receive
        .recv_timeout(Duration::from_secs(15))
        .expect("server readiness timed out")
        .unwrap()
        .expect("server exited before readiness");
    let ready = parse(&ready).unwrap();
    assert_eq!(ready.get("ready"), Some(&J::Bool(true)));
    let authority = ready
        .get("url")
        .and_then(J::str)
        .unwrap()
        .strip_prefix("http://")
        .unwrap();
    let address: std::net::SocketAddr = authority.parse().unwrap();
    assert_eq!(address.ip(), std::net::Ipv4Addr::LOCALHOST);
    assert_ne!(address.port(), 0);
    let token = ready.get("token").and_then(J::str).unwrap();
    assert_eq!(token.len(), 64);
    assert!(token.bytes().all(|byte| byte.is_ascii_hexdigit()));
    let get = |target: &str| request(authority, "GET", target, None, "");
    let post = |target: &str, body: &str| request(authority, "POST", target, Some(token), body);
    let (status, health) = get("/api/health");
    assert_eq!(status, 200);
    let health = parse(&health).unwrap();
    assert_eq!(health.get("ok"), Some(&J::Bool(true)));
    assert_eq!(health.get("token"), ready.get("token"));
    assert_eq!(health.get("workspace"), ready.get("workspace"));
    assert_eq!(get("/"), (200, "<h1>OfficeGit</h1>".into()));
    assert_eq!(get("/styles.css"), (200, "body {}".into()));
    assert_eq!(get("/app.js"), (200, "void 0;".into()));
    assert_eq!(get("/../draft%20%2B%20notes.txt").0, 400);
    assert_eq!(get("/%2e%2e%2fdraft%20%2B%20notes.txt").0, 400);
    let add = obj([("path", s("draft + notes.txt"))]).to_string();
    assert_eq!(request(authority, "POST", "/api/add", None, &add).0, 403);
    assert_eq!(
        request(authority, "POST", "/api/add", Some("wrong"), &add).0,
        403
    );
    let path = "path=draft+%2B+notes.txt";
    assert_eq!(
        data(get(&format!("/api/status?{path}")))
            .get("diskState")
            .and_then(J::str),
        Some("untracked")
    );
    let added = data(post("/api/add", &add));
    assert!(added.get("documentId").and_then(J::str).is_some());
    let documents = data(get("/api/documents"));
    assert!(matches!(documents.get("documents"), Some(J::Arr(items)) if items.len() == 1));
    let commit = data(post(
        "/api/commit",
        r#"{"path":"draft + notes.txt","message":"first","author":"tester","expectedHead":null}"#,
    ));
    assert_eq!(commit.get("author").and_then(J::str), Some("tester"));
    let log = format!("/api/log?{path}");
    let history = data(get(&log));
    assert_eq!(history.get("head"), commit.get("rev_id"));
    let diff = format!("/api/working-diff?{path}");
    assert_eq!(data(get(&diff)).get("changed"), Some(&J::Bool(false)));
    fs::write(&doc, "one\nthree\n").unwrap();
    let changes = data(get(&diff));
    assert_eq!(changes.get("changed"), Some(&J::Bool(true)));
    assert_eq!(changes.get("format").and_then(J::str), Some("text"));
    assert!(matches!(changes.get("changes"), Some(J::Arr(items)) if !items.is_empty()));
    assert_eq!(data(get(&log)), history);
    assert_eq!(fs::read_to_string(doc).unwrap(), "one\nthree\n");
}

#[test]
fn word_diff_compares_commits_and_working_copy() {
    let root = Workspace(std::env::temp_dir().join(format!(
        "officegit-word-{}-{}",
        std::process::id(),
        SystemTime::now().duration_since(UNIX_EPOCH).unwrap().as_nanos()
    )));
    fs::create_dir(&root.0).unwrap();
    let ui = root.0.join("ui");
    fs::create_dir(&ui).unwrap();
    let python = std::env::var_os("OFFICEGIT_PYTHON").unwrap_or_else(|| "python".into());
    let fixtures = r#"
from zipfile import ZipFile
for path, text in [('Draft.DOCX', 'first'), ('next.docx', '第二版 🐉')]:
    with ZipFile(path, 'w') as package:
        package.writestr('word/document.xml', f'''<w:document
          xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
          xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml">
          <w:body><w:p w14:paraId="12345678"><w:r><w:t>{text}</w:t></w:r></w:p></w:body>
        </w:document>''')
"#;
    let generated = Command::new(python)
        .current_dir(&root.0)
        .args(["-B", "-X", "utf8", "-c", fixtures])
        .output()
        .unwrap();
    assert!(generated.status.success(), "{:?}", generated);

    let exe = env!("CARGO_BIN_EXE_officegit");
    let cli = |args: &[&str]| {
        let output = Command::new(exe)
            .args(args)
            .arg("--workspace")
            .arg(&root.0)
            .arg("--json")
            .output()
            .unwrap();
        assert!(output.status.success(), "{:?}", output);
        data((200, String::from_utf8(output.stdout).unwrap()))
    };
    cli(&["init"]);
    cli(&["add", "Draft.DOCX"]);
    let first = cli(&["commit", "Draft.DOCX", "-m", "first"]);
    fs::copy(root.0.join("next.docx"), root.0.join("Draft.DOCX")).unwrap();

    let mut server = Server(
        Command::new(exe)
            .args(["serve", "--port", "0", "--workspace"])
            .arg(&root.0)
            .arg("--ui-dir")
            .arg(&ui)
            .stdout(Stdio::piped())
            .spawn()
            .unwrap(),
    );
    let reader = BufReader::new(server.0.stdout.take().unwrap());
    let (send, receive) = std::sync::mpsc::channel();
    std::thread::spawn(move || {
        let _ = send.send(reader.lines().next().transpose());
    });
    let ready = parse(&receive.recv_timeout(Duration::from_secs(15)).unwrap().unwrap().unwrap()).unwrap();
    let authority = ready.get("url").and_then(J::str).unwrap().strip_prefix("http://").unwrap();
    let working = data(request(authority, "GET", "/api/working-diff?path=Draft.DOCX", None, ""));
    assert_eq!(working.get("changed"), Some(&J::Bool(true)));
    let second = cli(&["commit", "Draft.DOCX", "-m", "second"]);
    let historical = cli(&[
        "diff", "Draft.DOCX", "--from", first.get("rev_id").and_then(J::str).unwrap(),
        "--to", second.get("rev_id").and_then(J::str).unwrap(),
    ]);
    for result in [working, historical] {
        assert_eq!(result.get("format").and_then(J::str), Some("word"));
        assert!(matches!(result.get("unsupported"), Some(J::Arr(values)) if values.contains(&s("omml_equations"))));
        let Some(J::Arr(changes)) = result.get("changes") else { panic!("missing changes") };
        assert_eq!(changes.len(), 1);
        assert_eq!(changes[0].get("type").and_then(J::str), Some("paragraph_changed"));
        assert_eq!(changes[0].get("before").and_then(J::str), Some("first"));
        assert_eq!(changes[0].get("after").and_then(J::str), Some("第二版 🐉"));
    }
}
