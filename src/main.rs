mod branch;
mod diff;
mod digest;
mod json;
mod remote;
mod serve;
mod store;
mod zip;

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
    allow_corrupt: bool,
}
impl Args {
    fn parse(raw: &[String]) -> Result<Self> {
        let mut args = raw.iter().filter(|arg| arg.as_str() != "--json");
        let mut command = args
            .next()
            .ok_or_else(|| Error::args("Missing command"))?
            .clone();
        if matches!(command.as_str(), "branch" | "remote") {
            let sub = args
                .next()
                .ok_or_else(|| Error::args("Missing subcommand"))?;
            command = format!("{command} {sub}");
        }
        let allowed: &[&str] = match command.as_str() {
            "init" | "add" | "status" | "log" | "list" | "branch list" | "remote push"
            | "remote pull" => &[],
            "branch create" | "branch switch" | "branch delete" => &["--name"],
            "remote set" => &["--url"],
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
            allow_corrupt: false,
        };
        while let Some(arg) = args.next() {
            if arg == "--assume-closed"
                && matches!(result.command.as_str(), "restore" | "branch switch")
                && !result.closed
            {
                result.closed = true;
            } else if arg == "--allow-corrupt"
                && result.command == "commit"
                && !result.allow_corrupt
            {
                result.allow_corrupt = true;
            } else if allowed.contains(&arg.as_str()) || arg == "--workspace" {
                let value = args
                    .next()
                    .filter(|value| !value.is_empty() && !value.starts_with("--"))
                    .ok_or_else(|| Error::args(format!("Missing value for {arg}")))?;
                if result.options.insert(arg.clone(), value.clone()).is_some() {
                    return Err(Error::args(format!("Duplicate {arg}")));
                }
            } else if arg.starts_with('-')
                || matches!(result.command.as_str(), "init" | "list")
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
            "branch create" | "branch switch" | "branch delete" => {
                result.require("--name")?;
            }
            "remote set" => {
                result.require("--url")?;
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
        if !matches!(result.command.as_str(), "init" | "list") && result.file.is_none() {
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

fn run(args: Args, warnings: &mut Vec<J>) -> Result<J> {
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
    let resolved = args
        .file
        .as_deref()
        .map(|file| {
            let (path, present) = resolve_document(
                &repo.root.join(file),
                !matches!(args.command.as_str(), "add" | "commit" | "diff"),
            )?;
            if !path.starts_with(&repo.root)
                || path.starts_with(&repo.dir)
                || (present && !path.is_file())
            {
                return Err(Error::args(
                    "Document must be a regular file inside the workspace and outside .officegit",
                ));
            }
            Ok((path, present))
        })
        .transpose()?;
    let path_text = resolved.as_ref().map(|(path, _)| utf8(path)).transpose()?;
    let mut paths = BTreeSet::new();
    let mut ids = BTreeSet::new();
    let mut document = None;
    for (index, entry) in registry.iter().enumerate() {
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
        remote::url(entry)?;
        if Some(registered) == path_text {
            document = Some(index);
        }
    }
    if args.command == "list" {
        let mut documents = Vec::new();
        for entry in &registry {
            let doc_id = field(entry, "documentId")?;
            let registered = field(entry, "path")?;
            let path = Path::new(registered);
            validate_registered_path(&repo, path)?;
            let history = store::read_history(&history_path(&repo, doc_id), doc_id)?;
            let branches = branch::Branches::load(&repo, doc_id, &history)?;
            let baseline = field(
                branch::record(&history, entry, branches.head()),
                "digest_sha256",
            )?;
            documents.push(obj([
                ("documentId", s(doc_id)),
                ("path", s(registered)),
                ("branch", s(&branches.current)),
                ("head", branches.head().clone()),
                ("diskState", s(disk_state(path, baseline)?)),
            ]));
        }
        return Ok(obj([("documents", J::Arr(documents))]));
    }
    let (path, present) = resolved.unwrap();
    let path_text = utf8(&path)?;
    if args.command == "add" {
        if document.is_some() {
            return Err(Error::args("Document already registered"));
        }
        let bytes = store::read_shared(&path)?;
        let doc_id = id();
        let digest = sha(&bytes);
        let entry = obj([
            ("documentId", s(&doc_id)),
            ("path", s(path_text)),
            ("digest_sha256", s(&digest)),
            ("size_bytes", n(bytes.len())),
        ]);
        repo.snapshot(&bytes, &digest)?;
        store::init_history(&history_path(&repo, &doc_id), &doc_id)?;
        branch::Branches::main(J::Null).save(&repo, &doc_id)?;
        registry.push(entry.clone());
        save(&registry_path, &J::Arr(registry))?;
        return Ok(entry);
    }
    let Some(index) = document else {
        if args.command == "status" {
            return Ok(status(J::Null, J::Null, "untracked", J::Null, J::Null));
        }
        return Err(Error::args("Document is not registered"));
    };
    if args.command == "remote set" {
        let url = remote::resolve(&repo, args.require("--url")?)?;
        let url = utf8(&url)?;
        let J::Obj(entry) = &mut registry[index] else {
            unreachable!()
        };
        entry.insert("remoteUrl".into(), s(url));
        save(&registry_path, &J::Arr(registry))?;
        return Ok(obj([("remoteUrl", s(url))]));
    }
    let document = &registry[index];
    let doc_id = field(document, "documentId")?;
    let history_path = history_path(&repo, doc_id);
    let mut history = store::read_history(&history_path, doc_id)?;
    let mut branches = branch::Branches::load(&repo, doc_id, &history)?;
    let head = branches.head().clone();
    if args.command.starts_with("branch ") {
        return branch::run(&args, &repo, &path, document, &history, branches);
    }
    if matches!(args.command.as_str(), "remote push" | "remote pull") {
        return remote::sync(
            &repo,
            document,
            &history_path,
            history,
            &branches,
            args.command == "remote push",
        );
    }
    match args.command.as_str() {
        "status" => {
            let baseline = field(branch::record(&history, document, &head), "digest_sha256")?;
            let disk = disk_state(&path, baseline)?;
            Ok(status(
                s(doc_id),
                head,
                disk,
                s(&branches.current),
                remote::url(document)?.map_or(J::Null, s),
            ))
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
            let bytes = store::read_shared(&path)?;
            let corrupt = path
                .extension()
                .and_then(|ext| ext.to_str())
                .is_some_and(|ext| {
                    ["xlsx", "pptx", "vsdx", "docx"]
                        .iter()
                        .any(|known| ext.eq_ignore_ascii_case(known))
                })
                && !zip::is_complete(&bytes);
            if corrupt && !args.allow_corrupt {
                return Err(Error::integrity(
                    "Office package is corrupt or truncated; pass --allow-corrupt to archive raw bytes",
                ));
            }
            let digest = sha(&bytes);
            let revision = obj([
                ("rev_id", s(id())),
                ("parent", head),
                ("branch", s(&branches.current)),
                ("timestamp", n(now())),
                ("author", s(args.get("--author").unwrap_or("local"))),
                ("message", s(args.require("-m")?)),
                ("digest_sha256", s(&digest)),
                ("size_bytes", n(bytes.len())),
            ]);
            repo.snapshot(&bytes, &digest)?;
            branches.ensure_saved(&repo, doc_id)?;
            history.push(revision.clone());
            branches.heads.insert(
                branches.current.clone(),
                revision.get("rev_id").unwrap().clone(),
            );
            let metadata = branch::Branches::path(&repo, doc_id)?;
            let refs = store::stage(&metadata, branches.data().to_string().as_bytes())?;
            store::save_history(&history_path, doc_id, history)?;
            refs.install(&metadata)?;
            if corrupt {
                warnings.push(s(
                    "CORRUPT_ARCHIVE: committed raw bytes; semantic diff may fail",
                ));
            }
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
            let original = present.then(|| store::read_shared(&path)).transpose()?;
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
                store::restore(&path, &original, &target)?;
                fs::rename(&preview_path, &consumed)?;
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
fn history_path(repo: &Repo, doc_id: &str) -> PathBuf {
    repo.dir.join("revisions").join(format!("{doc_id}.json"))
}

fn validate_registered_path(repo: &Repo, path: &Path) -> Result<()> {
    let relative = path
        .strip_prefix(&repo.root)
        .map_err(|_| Error::integrity("Registry path is outside the workspace"))?;
    if relative.as_os_str().is_empty()
        || path.starts_with(&repo.dir)
        || !relative
            .components()
            .all(|item| matches!(item, Component::Normal(_)))
    {
        return Err(Error::integrity("Invalid registry path"));
    }
    let (resolved, present) = resolve_document(path, true)?;
    if resolved != path || (present && !resolved.is_file()) {
        return Err(Error::integrity(
            "Registry path no longer identifies the original location",
        ));
    }
    Ok(())
}

fn disk_state(path: &Path, baseline: &str) -> Result<&'static str> {
    match store::read_shared_optional(path)? {
        Some(bytes) if sha(&bytes) == baseline => Ok("clean"),
        Some(_) => Ok("modified"),
        None => Ok("missing"),
    }
}

fn status(document: J, head: J, disk: &str, branch: J, remote: J) -> J {
    obj([
        ("documentId", document),
        ("head", head),
        ("branch", branch),
        ("remoteUrl", remote),
        ("diskState", s(disk)),
        ("memoryState", s("unknown")),
        ("canOverwrite", J::Bool(false)),
    ])
}
fn print_help(args: &[String]) -> bool {
    let args: Vec<_> = args
        .iter()
        .map(String::as_str)
        .filter(|arg| *arg != "--json")
        .collect();
    let command = match args.as_slice() {
        ["--help" | "-h" | "help"] => {
            println!(
                "Usage: officegit <command> [options]

Commands:
  init     Initialize a workspace
  add      Register a document
  list     List registered documents
  status   Show working copy status
  commit   Save a revision
  log      List revisions
  diff     Compare revisions
  branch   Manage branches
  export   Write a revision to a separate file
  restore  Preview or apply a restore
  remote   Configure or sync a remote
  serve    Start the local web interface

Run officegit <command> --help for arguments and examples."
            );
            return true;
        }
        [command, "--help" | "-h"] => *command,
        [
            "branch",
            "list" | "create" | "switch" | "delete",
            "--help" | "-h",
        ] => "branch",
        ["remote", "set" | "push" | "pull", "--help" | "-h"] => "remote",
        _ => return false,
    };
    let (arguments, details, example_args) = match command {
        "init" => (
            "--workspace <dir>",
            "Initialize a workspace.",
            "--workspace .",
        ),
        "add" => ("<file>", "Register a document.", "report.pptx"),
        "list" => ("", "List registered documents.", ""),
        "status" => (
            "<file>",
            "Show the tracked document and working copy status.",
            "report.pptx",
        ),
        "commit" => (
            "<file> -m <message> [--author <name>] [--expected-head <rev>] [--allow-corrupt]",
            "Save a revision. --author defaults to local; --expected-head rejects a stale head.\n--allow-corrupt archives raw bytes when the Office ZIP structure check fails.",
            "report.pptx -m \"Update charts\"",
        ),
        "log" => (
            "<file>",
            "List revisions of a tracked document.",
            "report.pptx",
        ),
        "diff" => (
            "<file> --from <rev> --to <rev>",
            "Compare the revision IDs given to --from and --to.",
            "report.pptx --from <rev1> --to <rev2>",
        ),
        "branch" => (
            "<list|create|switch|delete> <file> [--name <name>] [--assume-closed]",
            "List or manage branches. --name is required except for list; --assume-closed confirms the document is closed when switching.",
            "create report.pptx --name review",
        ),
        "export" => (
            "<file> --rev <rev> --out <path>",
            "Write revision --rev to the destination given by --out.",
            "report.pptx --rev <rev> --out report-copy.pptx",
        ),
        "restore" => (
            "<file> --rev <rev> [--apply <preview-id> --assume-closed]",
            "Preview restoring --rev. To apply it, supply the preview ID and confirm the document is closed.",
            "report.pptx --rev <rev>",
        ),
        "remote" => (
            "<set|push|pull> <file> [--url <path>]",
            "Set a local filesystem remote with --url, or push to or pull from the configured remote.",
            "set report.pptx --url D:/officegit-remote",
        ),
        "serve" => (
            "--workspace <dir> [--port <port>] [--ui-dir <dir>]",
            "Serve a workspace on localhost. --port defaults to 18430; --ui-dir selects the web UI files.",
            "--workspace . --port 18430",
        ),
        _ => return false,
    };
    let usage = format!("officegit {command} {arguments}");
    let example = format!("officegit {command} {example_args}");
    println!(
        "Usage: {}\n\n{details}\n\nExample: {}",
        usage.trim_end(),
        example.trim_end()
    );
    if command != "serve" {
        if command != "init" {
            println!("\n  --workspace <dir>  Workspace (default: current directory).");
        }
        println!("  --json  Output command results as JSON.");
    }
    true
}

fn main() -> std::process::ExitCode {
    let raw: Vec<_> = std::env::args_os().skip(1).collect();
    let json = raw.iter().any(|arg| arg == "--json");
    let args: Option<Vec<_>> = raw.into_iter().map(|arg| arg.into_string().ok()).collect();
    if args.as_deref().is_some_and(print_help) {
        return std::process::ExitCode::SUCCESS;
    }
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
    let mut warnings = Vec::new();
    let result = args
        .ok_or_else(|| Error::args("Arguments must be Unicode"))
        .and_then(|args| Args::parse(&args))
        .and_then(|args| run(args, &mut warnings));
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
                        ("warnings", J::Arr(warnings))
                    ])
                );
            } else {
                println!("{data}");
                for warning in warnings {
                    eprintln!("{}", warning.str().unwrap());
                }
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
                        ("warnings", J::Arr(warnings))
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
