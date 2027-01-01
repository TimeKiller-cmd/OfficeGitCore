mod diff;
mod digest;
mod json;
mod serve;
mod store;

use digest::sha;
use json::{J, n, obj, s};
use std::{
    collections::{BTreeMap, BTreeSet},
    fs,
    path::{Component, Path, PathBuf},
};
use store::{Repo, array, field, id, now, read_json, save, token};

type Result<T> = std::result::Result<T, Error>;
struct Error(i32, &'static str, String);
impl Error {
    fn args(message: impl Into<String>) -> Self {
        Self(2, "INVALID_ARGUMENT", message.into())
    }
    fn busy(message: impl Into<String>) -> Self {
        Self(5, "UNSAFE", message.into())
    }
    fn integrity(message: impl Into<String>) -> Self {
        Self(8, "INTEGRITY", message.into())
    }
}
impl From<std::io::Error> for Error {
    fn from(error: std::io::Error) -> Self {
        if matches!(error.raw_os_error(), Some(32 | 33)) && cfg!(windows) {
            Self::busy(error.to_string())
        } else {
            Self::integrity(error.to_string())
        }
    }
}

struct Args {
    command: String,
    file: Option<String>,
    options: BTreeMap<String, String>,
    closed: bool,
}
impl Args {
    fn parse(raw: &[String]) -> Result<Self> {
        let mut args = raw.iter().filter(|arg| arg.as_str() != "--json");
        let command = args
            .next()
            .ok_or_else(|| Error::args("Missing command"))?
            .clone();
        let allowed: &[&str] = match command.as_str() {
            "init" | "add" | "status" | "log" => &[],
            "commit" => &["-m", "--expected-head", "--author"],
            "diff" => &["--from", "--to"],
            "export" => &["--rev", "--out"],
            "restore" => &["--rev", "--apply"],
            _ => return Err(Error::args("Unknown command")),
        };
        let mut result = Self {
            command,
            file: None,
            options: BTreeMap::new(),
            closed: false,
        };
        while let Some(arg) = args.next() {
            if arg == "--assume-closed" && result.command == "restore" && !result.closed {
                result.closed = true;
            } else if allowed.contains(&arg.as_str()) || arg == "--workspace" {
                let value = args
                    .next()
                    .filter(|value| !value.is_empty() && !value.starts_with("--"))
                    .ok_or_else(|| Error::args(format!("Missing value for {arg}")))?;
                if result.options.insert(arg.clone(), value.clone()).is_some() {
                    return Err(Error::args(format!("Duplicate {arg}")));
                }
            } else if arg.starts_with('-')
                || result.command == "init"
                || result.file.replace(arg.clone()).is_some()
            {
                return Err(Error::args(format!("Unexpected argument: {arg}")));
            }
        }
        match result.command.as_str() {
            "init" => {
                result.require("--workspace")?;
            }
            "commit" => {
                result.require("-m")?;
            }
            "diff" => {
                result.require("--from")?;
                result.require("--to")?;
            }
            "restore" | "export" => {
                result.require("--rev")?;
                if result.command == "export" {
                    result.require("--out")?;
                }
            }
            _ => {}
        }
        if result.command != "init" && result.file.is_none() {
            return Err(Error::args("Missing document path"));
        }
        Ok(result)
    }
    fn get(&self, key: &str) -> Option<&str> {
        self.options.get(key).map(String::as_str)
    }
    fn require(&self, key: &str) -> Result<&str> {
        self.get(key)
            .ok_or_else(|| Error::args(format!("Missing {key}")))
    }
}
fn path_error(path: &Path, error: std::io::Error) -> Error {
    if error.kind() == std::io::ErrorKind::NotFound {
        Error::args(format!("Path not found: {}", path.display()))
    } else {
        error.into()
    }
}
fn canonical(path: &Path) -> Result<PathBuf> {
    fs::canonicalize(path).map_err(|error| path_error(path, error))
}
fn resolve_document(path: &Path, allow_missing: bool) -> Result<(PathBuf, bool)> {
    use std::io::ErrorKind::NotFound;
    match fs::canonicalize(path) {
        Ok(resolved) => return Ok((resolved, true)),
        Err(error) if allow_missing && error.kind() == NotFound => {}
        Err(error) => return Err(path_error(path, error)),
    }
    for ancestor in path.ancestors() {
        match fs::symlink_metadata(ancestor) {
            Err(error) if error.kind() == NotFound => continue,
            Err(error) => return Err(error.into()),
            Ok(_) => {
                let suffix = path.strip_prefix(ancestor).unwrap();
                let base = canonical(ancestor)?;
                if suffix.as_os_str().is_empty()
                    || !base.is_dir()
                    || !suffix
                        .components()
                        .all(|part| matches!(part, Component::Normal(_)))
                {
                    break;
                }
                return Ok((base.join(suffix), false));
            }
        }
    }
    Err(Error::args(format!(
        "Cannot resolve document path: {}",
        path.display()
    )))
}
fn utf8(path: &Path) -> Result<&str> {
    path.to_str()
        .ok_or_else(|| Error::args("Path is not Unicode"))
}

fn run(args: Args) -> Result<J> {
    let root = canonical(Path::new(args.get("--workspace").unwrap_or(".")))?;
    if !root.is_dir() {
        return Err(Error::args("Workspace must be a directory"));
    }
    let repo = Repo::open(root, args.command == "init")?;
    let registry_path = repo.dir.join("registry.json");
    let mut registry = array(read_json(&registry_path)?)?;
    if args.command == "init" {
        return Ok(obj([("workspace", s(utf8(&repo.root)?))]));
    }
    let (path, present) = resolve_document(
        &repo.root.join(args.file.as_deref().unwrap()),
        matches!(args.command.as_str(), "log" | "export" | "restore"),
    )?;
    if !path.starts_with(&repo.root) || path.starts_with(&repo.dir) || (present && !path.is_file())
    {
        return Err(Error::args(
            "Document must be a regular file inside the workspace and outside .officegit",
        ));
    }
    let path_text = utf8(&path)?;
    let mut paths = BTreeSet::new();
    let mut ids = BTreeSet::new();
    let mut document = None;
    for entry in &registry {
        let registered = field(entry, "path")?;
        let doc_id = field(entry, "documentId")?;
        if !token(doc_id)
            || !token(field(entry, "digest_sha256")?)
            || entry.get("size_bytes").and_then(J::uint).is_none()
            || !paths.insert(registered)
            || !ids.insert(doc_id)
        {
            return Err(Error::integrity("Invalid or duplicated registry record"));
        }
        if registered == path_text {
            document = Some(entry);
        }
    }
    if args.command == "add" {
        if document.is_some() {
            return Err(Error::args("Document already registered"));
        }
        let bytes = fs::read(&path)?;
        let doc_id = id();
        let entry = obj([
            ("documentId", s(&doc_id)),
            ("path", s(path_text)),
            ("digest_sha256", s(sha(&bytes))),
            ("size_bytes", n(bytes.len())),
        ]);
        store::init_history(
            &repo.dir.join("revisions").join(format!("{doc_id}.json")),
            &doc_id,
        )?;
        registry.push(entry.clone());
        save(&registry_path, &J::Arr(registry))?;
        return Ok(entry);
    }
    let Some(document) = document else {
        if args.command == "status" {
            return Ok(status(J::Null, J::Null, "untracked"));
        }
        return Err(Error::args("Document is not registered"));
    };
    let doc_id = field(document, "documentId")?;
    let history_path = repo.dir.join("revisions").join(format!("{doc_id}.json"));
    let mut history = store::read_history(&history_path, doc_id)?;
    let mut head = J::Null;
    let mut revisions = BTreeSet::new();
    for revision in &history {
        let rev = field(revision, "rev_id")?;
        if !token(rev)
            || !token(field(revision, "digest_sha256")?)
            || !revisions.insert(rev)
            || revision.get("parent") != Some(&head)
            || revision.get("size_bytes").and_then(J::uint).is_none()
            || revision.get("timestamp").and_then(J::uint).is_none()
        {
            return Err(Error::integrity("Invalid revision chain"));
        }
        field(revision, "author")?;
        field(revision, "message")?;
        head = s(rev);
    }
    match args.command.as_str() {
        "status" => {
            let baseline = field(history.last().unwrap_or(document), "digest_sha256")?;
            let disk = if sha(&fs::read(path)?) == baseline {
                "clean"
            } else {
                "modified"
            };
            Ok(status(s(doc_id), head, disk))
        }
        "commit" => {
            if let Some(expected) = args.get("--expected-head") {
                let matches = if expected == "null" {
                    head == J::Null
                } else {
                    head.str() == Some(expected)
                };
                if !matches {
                    return Err(Error(
                        4,
                        "STALE_HEAD",
                        "Current head differs from expected head".into(),
                    ));
                }
            }
            let bytes = fs::read(path)?;
            let digest = sha(&bytes);
            let revision = obj([
                ("rev_id", s(id())),
                ("parent", head),
                ("timestamp", n(now())),
                ("author", s(args.get("--author").unwrap_or("local"))),
                ("message", s(args.require("-m")?)),
                ("digest_sha256", s(&digest)),
                ("size_bytes", n(bytes.len())),
            ]);
            repo.snapshot(&bytes, &digest)?;
            history.push(revision.clone());
            store::save_history(&history_path, doc_id, history)?;
            Ok(revision)
        }
        "log" => Ok(obj([
            ("documentId", s(doc_id)),
            ("head", head),
            ("revisions", J::Arr(history)),
        ])),
        "diff" => diff::compare(
            &repo,
            &path,
            doc_id,
            &history,
            args.require("--from")?,
            args.require("--to")?,
        ),
        "export" | "restore" => {
            let rev = args.require("--rev")?;
            let revision = history
                .iter()
                .find(|item| item.get("rev_id").and_then(J::str) == Some(rev))
                .ok_or_else(|| Error::args("Unknown revision"))?;
            let digest = field(revision, "digest_sha256")?;
            if args.get("--apply").is_some() && !args.closed {
                return Err(Error::busy(
                    "Close the host, then explicitly pass --assume-closed",
                ));
            }
            let target = repo.object(digest)?;
            if revision.get("size_bytes").and_then(J::uint) != Some(target.len() as u64) {
                return Err(Error::integrity("Snapshot size mismatch"));
            }
            if args.command == "export" {
                let output = repo.root.join(args.require("--out")?);
                let name = output
                    .file_name()
                    .ok_or_else(|| Error::args("Invalid output path"))?;
                let output = canonical(output.parent().unwrap())?.join(name);
                if output.starts_with(&repo.dir) {
                    return Err(Error::args("Cannot export into .officegit"));
                }
                store::publish(&output, &target)?;
                let actual = fs::read(&output)?;
                if sha(&actual) != digest || actual != target {
                    return Err(Error::integrity("Export verification failed"));
                }
                return Ok(obj([
                    ("path", s(utf8(&output)?)),
                    ("rev_id", s(rev)),
                    ("digest_sha256", s(digest)),
                ]));
            }
            let original = present.then(|| fs::read(&path)).transpose()?;
            let expected = original.as_deref().map(sha);
            let binding = obj([
                ("documentId", s(doc_id)),
                ("path", s(path_text)),
                ("expectedDigest", expected.as_deref().map_or(J::Null, s)),
                ("targetDigest", s(digest)),
                ("rev_id", s(rev)),
                ("head", head),
            ]);
            if let Some(preview) = args.get("--apply") {
                let (Some(original), Some(expected)) = (original, expected) else {
                    return Err(Error::busy(
                        "Original is missing; export the revision to a new path",
                    ));
                };
                if !token(preview) {
                    return Err(Error::args("Invalid preview ID"));
                }
                let preview_path = repo.dir.join("previews").join(format!("{preview}.json"));
                if !preview_path.try_exists()? {
                    return Err(Error::busy(
                        "Preview does not exist or was already consumed",
                    ));
                }
                let record = read_json(&preview_path)?;
                let expires = record
                    .get("expiresAt")
                    .and_then(J::uint)
                    .ok_or_else(|| Error::integrity("Invalid preview expiration"))?;
                if record.get("binding") != Some(&binding) || now() >= u128::from(expires) {
                    return Err(Error::busy("Preview is stale, mismatched or expired"));
                }
                repo.snapshot(&original, &expected)?;
                let consumed = repo.dir.join("previews").join(format!("{preview}.used"));
                if consumed.try_exists()? {
                    return Err(Error::busy("Preview was already consumed"));
                }
                fs::rename(&preview_path, &consumed)?;
                store::restore(&path, &original, &target)?;
                Ok(obj([
                    ("rev_id", s(rev)),
                    ("digest_sha256", s(digest)),
                    ("backupDigest", s(expected)),
                    ("previewId", s(preview)),
                ]))
            } else {
                let preview = id();
                let expires = n(now() + 300_000);
                save(
                    &repo.dir.join("previews").join(format!("{preview}.json")),
                    &obj([("binding", binding.clone()), ("expiresAt", expires.clone())]),
                )?;
                Ok(obj([
                    ("previewId", s(preview)),
                    ("binding", binding),
                    ("expiresAt", expires),
                ]))
            }
        }
        _ => unreachable!(),
    }
}
fn status(document: J, head: J, disk: &str) -> J {
    obj([
        ("documentId", document),
        ("head", head),
        ("diskState", s(disk)),
        ("memoryState", s("unknown")),
        ("canOverwrite", J::Bool(false)),
    ])
}
fn main() -> std::process::ExitCode {
    let raw: Vec<_> = std::env::args_os().skip(1).collect();
    let json = raw.iter().any(|arg| arg == "--json");
    let args: Option<Vec<_>> = raw.into_iter().map(|arg| arg.into_string().ok()).collect();
    if let Some([command, rest @ ..]) = args.as_deref()
        && command == "serve"
    {
        return match serve::run(rest) {
            Ok(()) => std::process::ExitCode::SUCCESS,
            Err(Error(exit, code, message)) => {
                eprintln!("{code}: {message}");
                std::process::ExitCode::from(exit as u8)
            }
        };
    }
    if args.as_deref() == Some(&["--version".into()]) {
        println!("officegit {}", env!("CARGO_PKG_VERSION"));
        return std::process::ExitCode::SUCCESS;
    }
    let request = s(id());
    let warnings = J::Arr(vec![]);
    let result = args
        .ok_or_else(|| Error::args("Arguments must be Unicode"))
        .and_then(|args| Args::parse(&args))
        .and_then(run);
    let code = match result {
        Ok(data) => {
            if json {
                println!(
                    "{}",
                    obj([
                        ("v", n(1)),
                        ("requestId", request),
                        ("ok", J::Bool(true)),
                        ("data", data),
                        ("warnings", warnings)
                    ])
                );
            } else {
                println!("{data}");
            }
            0
        }
        Err(Error(exit, code, message)) => {
            if json {
                println!(
                    "{}",
                    obj([
                        ("v", n(1)),
                        ("requestId", request),
                        ("ok", J::Bool(false)),
                        ("data", J::Null),
                        (
                            "error",
                            obj([
                                ("code", s(code)),
                                ("message", s(message)),
                                ("retryable", J::Bool(false))
                            ])
                        ),
                        ("warnings", warnings)
                    ])
                );
            } else {
                eprintln!("{code}: {message}");
            }
            exit
        }
    };
    std::process::ExitCode::from(code as u8)
}
