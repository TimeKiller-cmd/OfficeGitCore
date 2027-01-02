use crate::{
    Error, Result,
    json::{J, n, obj, parse, s},
    store::{array, field, read_json, read_shared, token},
};
use std::{
    collections::BTreeMap,
    env, fs,
    io::{self, Read, Write},
    net::{Ipv4Addr, TcpListener, TcpStream},
    path::PathBuf,
    process::{Command, Stdio},
    time::Duration,
};

pub fn run(args: &[String]) -> Result<()> {
    let mut options = BTreeMap::new();
    for pair in args.chunks(2) {
        let [key, value] = pair else {
            return Err(Error::args("Missing serve option value"));
        };
        if !matches!(key.as_str(), "--workspace" | "--port" | "--ui-dir")
            || value.is_empty()
            || value.starts_with("--")
            || options.insert(key.as_str(), value.as_str()).is_some()
        {
            return Err(Error::args(format!("Invalid serve option: {key}")));
        }
    }
    let workspace = crate::canonical(
        options
            .get("--workspace")
            .ok_or_else(|| Error::args("Missing --workspace"))?
            .as_ref(),
    )?;
    if !workspace.is_dir() {
        return Err(Error::args("Workspace must be a directory"));
    }
    let port = options
        .get("--port")
        .unwrap_or(&"18430")
        .parse::<u16>()
        .map_err(|_| Error::args("Invalid port"))?;
    let exe = env::current_exe()?;
    if !workspace.join(".officegit").join("registry.json").is_file() {
        let _ = Command::new(&exe)
            .args(["init", "--workspace"])
            .arg(&workspace)
            .arg("--json")
            .stdin(Stdio::null())
            .output();
    }
    let ui = match options.get("--ui-dir") {
        Some(value) => Some(PathBuf::from(value)),
        None => [exe.with_file_name("ui"), env::current_dir()?.join("ui")]
            .into_iter()
            .find(|dir| dir.join("index.html").is_file()),
    }
    .map(fs::canonicalize)
    .transpose()?;
    let listener = TcpListener::bind((Ipv4Addr::LOCALHOST, port))?;
    let authority = listener.local_addr()?.to_string();
    let server = Server {
        exe,
        workspace,
        ui,
        token: session_token()?,
        authority,
    };
    {
        let mut stdout = io::stdout().lock();
        writeln!(
            stdout,
            "{}",
            obj([
                ("ready", J::Bool(true)),
                ("url", s(format!("http://{}", server.authority))),
                ("token", s(&server.token)),
                ("workspace", s(crate::utf8(&server.workspace)?))
            ])
        )?;
        stdout.flush()?;
    }
    for connection in listener.incoming() {
        let mut stream = connection?;
        let timeout = Some(Duration::from_secs(3));
        stream.set_read_timeout(timeout)?;
        stream.set_write_timeout(timeout)?;
        let response = Request::read(&mut stream)
            .and_then(|request| server.handle(request))
            .unwrap_or_else(|response| response);
        let _ = response.write(&mut stream);
    }
    Ok(())
}

fn session_token() -> io::Result<String> {
    let mut bytes = [0u8; 32];
    #[cfg(unix)]
    fs::File::open("/dev/urandom")?.read_exact(&mut bytes)?;
    #[cfg(windows)]
    {
        #[link(name = "bcrypt")]
        unsafe extern "system" {
            fn BCryptGenRandom(
                algorithm: *mut std::ffi::c_void,
                buffer: *mut u8,
                size: u32,
                flags: u32,
            ) -> i32;
        }
        let status = unsafe {
            BCryptGenRandom(
                std::ptr::null_mut(),
                bytes.as_mut_ptr(),
                bytes.len() as u32,
                2,
            )
        };
        if status < 0 {
            return Err(io::Error::other("Cannot generate session token"));
        }
    }
    Ok(bytes.iter().map(|byte| format!("{byte:02x}")).collect())
}

type Http<T> = std::result::Result<T, Response>;
struct Request {
    method: String,
    target: String,
    headers: BTreeMap<String, String>,
    body: Vec<u8>,
}
impl Request {
    fn read(stream: &mut TcpStream) -> Http<Self> {
        const HEADER_LIMIT: usize = 16 * 1024;
        const BODY_LIMIT: usize = 256 * 1024;
        let bad = || Response::error(400, "Malformed HTTP request");
        let deadline = std::time::Instant::now() + Duration::from_secs(3);
        let mut buffer = Vec::new();
        let mut chunk = [0; 4096];
        let end = loop {
            if let Some(index) = buffer.windows(4).position(|bytes| bytes == b"\r\n\r\n") {
                if index > HEADER_LIMIT {
                    return Err(Response::error(413, "Headers too large"));
                }
                break index;
            }
            if buffer.len() > HEADER_LIMIT + 3 {
                return Err(Response::error(413, "Headers too large"));
            }
            let remaining = deadline.saturating_duration_since(std::time::Instant::now());
            if remaining.is_zero() {
                return Err(bad());
            }
            stream
                .set_read_timeout(Some(remaining))
                .map_err(|_| bad())?;
            let count = stream.read(&mut chunk).map_err(|_| bad())?;
            if count == 0 {
                return Err(bad());
            }
            buffer.extend_from_slice(&chunk[..count]);
        };
        let mut lines = std::str::from_utf8(&buffer[..end])
            .map_err(|_| bad())?
            .split("\r\n");
        let parts: Vec<_> = lines.next().ok_or_else(bad)?.split(' ').collect();
        let [method, target, "HTTP/1.1" | "HTTP/1.0"] = parts.as_slice() else {
            return Err(bad());
        };
        if !target.starts_with('/')
            || target.contains('#')
            || target.bytes().any(|byte| byte.is_ascii_control())
        {
            return Err(bad());
        }
        let mut headers = BTreeMap::new();
        for line in lines {
            let (name, value) = line.split_once(':').ok_or_else(bad)?;
            if name.is_empty()
                || !name
                    .bytes()
                    .all(|byte| byte.is_ascii_alphanumeric() || byte == b'-')
                || headers
                    .insert(name.to_ascii_lowercase(), value.trim().to_owned())
                    .is_some()
            {
                return Err(bad());
            }
        }
        if headers.contains_key("transfer-encoding") {
            return Err(bad());
        }
        let length: usize = headers
            .get("content-length")
            .map_or("0", String::as_str)
            .parse()
            .map_err(|_| bad())?;
        if length > BODY_LIMIT {
            return Err(Response::error(413, "Body too large"));
        }
        let method = (*method).into();
        let target = (*target).into();
        let mut body = buffer.split_off(end + 4);
        body.truncate(length);
        while body.len() < length {
            let remaining = deadline.saturating_duration_since(std::time::Instant::now());
            if remaining.is_zero() {
                return Err(bad());
            }
            stream
                .set_read_timeout(Some(remaining))
                .map_err(|_| bad())?;
            let limit = chunk.len().min(length - body.len());
            let count = stream.read(&mut chunk[..limit]).map_err(|_| bad())?;
            if count == 0 {
                return Err(bad());
            }
            body.extend_from_slice(&chunk[..count]);
        }
        Ok(Self {
            method,
            target,
            headers,
            body,
        })
    }
}

struct Response(u16, &'static str, Vec<u8>);
impl Response {
    fn json(status: u16, value: J) -> Self {
        Self(
            status,
            "application/json; charset=utf-8",
            value.to_string().into_bytes(),
        )
    }
    fn error(status: u16, message: impl Into<String>) -> Self {
        Self::json(
            status,
            obj([
                ("v", n(1)),
                ("ok", J::Bool(false)),
                ("error", obj([("message", s(message))])),
            ]),
        )
    }
    fn write(self, stream: &mut TcpStream) -> io::Result<()> {
        let reason = match self.0 {
            200 => "OK",
            400 => "Bad Request",
            403 => "Forbidden",
            404 => "Not Found",
            405 => "Method Not Allowed",
            409 => "Conflict",
            413 => "Content Too Large",
            501 => "Not Implemented",
            _ => "Internal Server Error",
        };
        write!(
            stream,
            "HTTP/1.1 {} {reason}\r\nContent-Type: {}\r\nContent-Length: {}\r\nCache-Control: no-store\r\nX-Content-Type-Options: nosniff\r\nCross-Origin-Resource-Policy: same-origin\r\nConnection: close\r\n\r\n",
            self.0,
            self.1,
            self.2.len()
        )?;
        stream.write_all(&self.2)
    }
}

struct Server {
    exe: PathBuf,
    workspace: PathBuf,
    ui: Option<PathBuf>,
    token: String,
    authority: String,
}

fn decode(input: &str, plus: bool) -> Http<String> {
    let bad = || Response::error(400, "Invalid URL encoding");
    let mut bytes = input.bytes();
    let mut decoded = Vec::new();
    while let Some(byte) = bytes.next() {
        match byte {
            b'%' => {
                let mut digit = || {
                    bytes
                        .next()
                        .and_then(|byte| char::from(byte).to_digit(16))
                        .ok_or_else(bad)
                };
                decoded.push((digit()? * 16 + digit()?) as u8);
            }
            b'+' if plus => decoded.push(b' '),
            _ => decoded.push(byte),
        }
    }
    String::from_utf8(decoded).map_err(|_| bad())
}

fn success(data: J) -> J {
    obj([("v", n(1)), ("ok", J::Bool(true)), ("data", data)])
}

fn core_error(Error(exit, _, message): Error) -> Response {
    Response::error(if exit == 2 { 400 } else { 500 }, message)
}

impl Server {
    fn handle(&self, request: Request) -> Http<Response> {
        if request.headers.get("host") != Some(&self.authority)
            || request
                .headers
                .get("origin")
                .is_some_and(|origin| origin != &format!("http://{}", self.authority))
        {
            return Err(Response::error(403, "Invalid Host or Origin"));
        }
        let post = request.method == "POST";
        if post && request.headers.get("x-officegit-token") != Some(&self.token) {
            return Err(Response::error(403, "Invalid session token"));
        }
        if !post && request.method != "GET" {
            return Err(Response::error(405, "Expected GET or POST"));
        }
        let (route, query) = request
            .target
            .split_once('?')
            .unwrap_or((&request.target, ""));
        let route = decode(route, false)?;
        if route.contains(['\\', '\0']) || route.split('/').any(|part| part == "..") {
            return Err(Response::error(400, "Invalid route"));
        }
        match (post, route.as_str()) {
            (false, "/api/health") => {
                return Ok(Response::json(
                    200,
                    obj([
                        ("ok", J::Bool(true)),
                        ("token", s(&self.token)),
                        (
                            "workspace",
                            s(crate::utf8(&self.workspace).map_err(core_error)?),
                        ),
                    ]),
                ));
            }
            (false, "/api/documents") => return self.documents(),
            (false, "/" | "/styles.css" | "/app.js") => return self.static_file(&route),
            _ => {}
        }
        let (command, fields): (&[&str], &[(&str, &str, bool)]) = match (post, route.as_str()) {
            (true, "/api/add") => (&["add"], &[]),
            (false, "/api/status") => (&["status"], &[]),
            (false, "/api/log") => (&["log"], &[]),
            (true, "/api/commit") => (
                &["commit"],
                &[
                    ("message", "-m", true),
                    ("author", "--author", false),
                    ("expectedHead", "--expected-head", false),
                ],
            ),
            (false, "/api/diff") => (&["diff"], &[("from", "--from", true), ("to", "--to", true)]),
            (false, "/api/working-diff") => (&[], &[]),
            (false, "/api/branches") => (&["branch", "list"], &[]),
            (true, "/api/branch/create") => (&["branch", "create"], &[("name", "--name", true)]),
            (true, "/api/branch/switch") => (&["branch", "switch"], &[("name", "--name", true)]),
            (true, "/api/branch/delete") => (&["branch", "delete"], &[("name", "--name", true)]),
            (true, "/api/restore/preview") => (&["restore"], &[("rev", "--rev", true)]),
            (true, "/api/restore/apply") => (
                &["restore"],
                &[("rev", "--rev", true), ("previewId", "--apply", true)],
            ),
            (true, "/api/export") => (
                &["export"],
                &[("rev", "--rev", true), ("out", "--out", true)],
            ),
            (true, "/api/remote/set") => (&["remote", "set"], &[("url", "--url", true)]),
            (true, "/api/remote/push") => (&["remote", "push"], &[]),
            (true, "/api/remote/pull") => (&["remote", "pull"], &[]),
            _ => return Err(Response::error(404, "Unknown route")),
        };
        let params = if post {
            match std::str::from_utf8(&request.body).ok().and_then(parse) {
                Some(J::Obj(params)) => params,
                _ => return Err(Response::error(400, "Expected a JSON object")),
            }
        } else {
            let mut params = BTreeMap::new();
            for pair in query.split('&').filter(|pair| !pair.is_empty()) {
                let (key, value) = pair
                    .split_once('=')
                    .ok_or_else(|| Response::error(400, "Invalid query"))?;
                if params
                    .insert(decode(key, true)?, s(decode(value, true)?))
                    .is_some()
                {
                    return Err(Response::error(400, "Duplicate query parameter"));
                }
            }
            params
        };
        let path = parameter(&params, "path", true)?.unwrap();
        if command.is_empty() {
            return self.working_diff(path);
        }
        let mut args = command.to_vec();
        args.push(path);
        for &(key, flag, required) in fields {
            if let Some(value) = parameter(&params, key, required)? {
                if !flag.is_empty() {
                    args.push(flag);
                }
                args.push(value);
            }
        }
        if matches!(route.as_str(), "/api/restore/apply" | "/api/branch/switch")
            && params.get("assumeClosed") == Some(&J::Bool(true))
        {
            args.push("--assume-closed");
        }
        let (status, value) = self.cli(&args)?;
        Ok(Response::json(status, value))
    }

    fn static_file(&self, route: &str) -> Http<Response> {
        let (file, content_type) = match route {
            "/" => ("index.html", "text/html; charset=utf-8"),
            "/styles.css" => ("styles.css", "text/css; charset=utf-8"),
            _ => ("app.js", "text/javascript; charset=utf-8"),
        };
        let missing = || Response::error(404, "Static file not found");
        let root = self.ui.as_ref().ok_or_else(missing)?;
        let path = fs::canonicalize(root.join(file)).map_err(|_| missing())?;
        if !path.starts_with(root) || !path.is_file() {
            return Err(missing());
        }
        Ok(Response(
            200,
            content_type,
            fs::read(path).map_err(|error| Response::error(500, error.to_string()))?,
        ))
    }

    fn cli(&self, args: &[&str]) -> Http<(u16, J)> {
        let output = Command::new(&self.exe)
            .args(args)
            .arg("--workspace")
            .arg(&self.workspace)
            .arg("--json")
            .stdin(Stdio::null())
            .output()
            .map_err(|error| Response::error(500, error.to_string()))?;
        let value = std::str::from_utf8(&output.stdout)
            .ok()
            .and_then(parse)
            .ok_or_else(|| Response::error(500, "Invalid CLI response"))?;
        let status = match output.status.code() {
            Some(0) => 200,
            Some(2) if unknown(&value) => 501,
            Some(2) => 400,
            Some(4 | 5) => 409,
            _ => 500,
        };
        Ok((status, value))
    }

    fn documents(&self) -> Http<Response> {
        let (status, value) = self.cli(&["list"])?;
        if status != 501 {
            return Ok(Response::json(status, value));
        }
        let registry = self.workspace.join(".officegit/registry.json");
        let entries = array(read_json(&registry).map_err(core_error)?).map_err(core_error)?;
        let mut documents = Vec::new();
        for entry in entries {
            let path = field(&entry, "path").map_err(core_error)?;
            if !safe_arg(path) {
                return Err(Response::error(500, "Invalid registry path"));
            }
            let (status, value) = self.cli(&["status", path])?;
            if status != 200 {
                return Ok(Response::json(status, value));
            }
            let J::Obj(mut document) = entry else {
                unreachable!()
            };
            let Some(J::Obj(state)) = value.get("data") else {
                return Err(Response::error(500, "Invalid status response"));
            };
            document.extend(state.clone());
            documents.push(J::Obj(document));
        }
        Ok(Response::json(
            200,
            success(obj([("documents", J::Arr(documents))])),
        ))
    }

    fn working_diff(&self, path: &str) -> Http<Response> {
        let disk = crate::canonical(&self.workspace.join(path)).map_err(core_error)?;
        let metadata = self.workspace.join(".officegit");
        if !disk.starts_with(&self.workspace) || disk.starts_with(&metadata) || !disk.is_file() {
            return Err(Response::error(
                400,
                "Document must be a regular workspace file",
            ));
        }
        let (status, value) = self.cli(&["log", path])?;
        if status != 200 {
            return Ok(Response::json(status, value));
        }
        let history = value
            .get("data")
            .ok_or_else(|| Response::error(500, "Missing history"))?;
        let head = history
            .get("head")
            .and_then(J::str)
            .ok_or_else(|| Response::error(409, "Document has no commit"))?;
        let Some(J::Arr(revisions)) = history.get("revisions") else {
            return Err(Response::error(500, "Invalid revision history"));
        };
        let digest = revisions
            .iter()
            .find(|revision| revision.get("rev_id").and_then(J::str) == Some(head))
            .and_then(|revision| revision.get("digest_sha256"))
            .and_then(J::str)
            .filter(|digest| token(digest))
            .ok_or_else(|| Response::error(500, "Invalid head digest"))?;
        let objects = metadata.join("objects");
        let snapshot = fs::canonicalize(objects.join(digest))
            .map_err(|_| Response::error(500, "Snapshot missing"))?;
        if !snapshot.starts_with(&objects) || !snapshot.is_file() {
            return Err(Response::error(500, "Invalid snapshot path"));
        }
        let before = fs::read(snapshot).map_err(|error| core_error(error.into()))?;
        if crate::digest::sha(&before) != digest {
            return Err(Response::error(500, "Snapshot digest mismatch"));
        }
        let after = read_shared(&disk).map_err(core_error)?;
        let ext = disk
            .extension()
            .and_then(|v| v.to_str())
            .unwrap_or_default()
            .to_ascii_lowercase();
        if matches!(ext.as_str(), "xlsx" | "pptx" | "vsdx" | "docx") {
            let (format, changes, unsupported) =
                crate::diff::compare_bytes(&disk, &before, &after).map_err(core_error)?;
            let changed = matches!(&changes, J::Arr(items) if !items.is_empty());
            return Ok(Response::json(
                200,
                success(obj([
                    ("changed", J::Bool(changed)),
                    ("changes", changes),
                    ("unsupported", unsupported),
                    ("format", s(format)),
                ])),
            ));
        }
        let (format, changes) = compare_working(&before, &after);
        Ok(Response::json(
            200,
            success(obj([
                ("changed", J::Bool(!changes.is_empty())),
                ("changes", J::Arr(changes)),
                ("format", s(format)),
            ])),
        ))
    }
}

fn unknown(value: &J) -> bool {
    value
        .get("error")
        .and_then(|error| error.get("message"))
        .and_then(J::str)
        == Some("Unknown command")
}

fn safe_arg(value: &str) -> bool {
    !value.is_empty() && !value.starts_with('-') && !value.contains('\0')
}

fn parameter<'a>(
    params: &'a BTreeMap<String, J>,
    key: &str,
    required: bool,
) -> Http<Option<&'a str>> {
    match params.get(key) {
        None if !required => Ok(None),
        Some(J::Null) if key == "expectedHead" => Ok(Some("null")),
        Some(J::Str(value)) if safe_arg(value) => Ok(Some(value)),
        _ => Err(Response::error(400, format!("Missing or invalid {key}"))),
    }
}

fn compare_working(before: &[u8], after: &[u8]) -> (&'static str, Vec<J>) {
    if let (Ok(before), Ok(after)) = (std::str::from_utf8(before), std::str::from_utf8(after))
        && !before.contains('\0')
        && !after.contains('\0')
    {
        let before: Vec<_> = before.split_inclusive('\n').collect();
        let after: Vec<_> = after.split_inclusive('\n').collect();
        let prefix = before
            .iter()
            .zip(&after)
            .take_while(|(left, right)| left == right)
            .count();
        let before = &before[prefix..];
        let after = &after[prefix..];
        let suffix = before
            .iter()
            .rev()
            .zip(after.iter().rev())
            .take_while(|(left, right)| left == right)
            .count();
        let changes = if before.is_empty() && after.is_empty() {
            vec![]
        } else {
            vec![obj([
                ("type", s("line_change")),
                ("line", n(prefix + 1)),
                ("removed", n(before.len() - suffix)),
                ("added", n(after.len() - suffix)),
            ])]
        };
        ("text", changes)
    } else {
        let changes = if before == after {
            vec![]
        } else {
            vec![obj([
                ("type", s("byte_change")),
                ("before", s(crate::digest::sha(before))),
                ("after", s(crate::digest::sha(after))),
            ])]
        };
        ("binary", changes)
    }
}
