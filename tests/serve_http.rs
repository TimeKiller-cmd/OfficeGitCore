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
