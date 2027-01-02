use crate::{
    Error, Result,
    json::{J, n, obj, parse, s},
    store::{Repo, field, id},
};
use std::{
    env, fs,
    io::Write,
    path::{Path, PathBuf},
    process::{Command, Stdio},
};

struct Snapshot {
    bytes: Vec<u8>,
}

impl Snapshot {
    fn load(repo: &Repo, history: &[J], rev: &str) -> Result<Self> {
        let revision = history
            .iter()
            .find(|item| item.get("rev_id").and_then(J::str) == Some(rev))
            .ok_or_else(|| Error::args(format!("Unknown revision: {rev}")))?;
        let digest = field(revision, "digest_sha256")?;
        let bytes = repo.object(digest)?;
        if revision.get("size_bytes").and_then(J::uint) != Some(bytes.len() as u64) {
            return Err(Error::integrity("Snapshot size mismatch"));
        }
        Ok(Self { bytes })
    }
}

pub fn compare_bytes(path: &Path, before: &[u8], after: &[u8]) -> Result<(String, J, J)> {
    let extension = path
        .extension()
        .and_then(|value| value.to_str())
        .unwrap_or_default()
        .to_ascii_lowercase();
    let adapter = match extension.as_str() {
        "xlsx" => Some(include_bytes!("../adapters/excel/excel_diff.py").as_slice()),
        "pptx" => Some(include_bytes!("../adapters/ppt/ppt_diff.py").as_slice()),
        "vsdx" => Some(include_bytes!("../adapters/visio/visio_diff.py").as_slice()),
        "docx" => Some(include_str!("../adapters/word/word_diff.py").as_bytes()),
        _ => None,
    };
    if let Some(script) = adapter {
        let (changes, unsupported) = semantic(&extension, script, before, after)?;
        let format = if extension == "docx" { "word".into() } else { extension };
        return Ok((format, changes, unsupported));
    }
    let changes = if before == after {
        vec![]
    } else {
        vec![obj([
            ("type", s("byte_change")),
            ("before", obj([("digest_sha256", s(crate::digest::sha(before))), ("size_bytes", n(before.len()))])),
            ("after", obj([("digest_sha256", s(crate::digest::sha(after))), ("size_bytes", n(after.len()))])),
            ("confidence", s("high")),
            ("evidence", s("snapshot_bytes")),
        ])]
    };
    Ok(("binary".to_string(), J::Arr(changes), J::Arr(vec![s("semantic_diff")])))
}

pub fn compare(
    repo: &Repo,
    path: &Path,
    document_id: &str,
    history: &[J],
    from: &str,
    to: &str,
) -> Result<J> {
    let before = Snapshot::load(repo, history, from)?;
    let after = Snapshot::load(repo, history, to)?;
    let (format, changes, unsupported) = compare_bytes(path, &before.bytes, &after.bytes)?;
    Ok(obj([
        ("documentId", s(document_id)),
        ("from", s(from)),
        ("to", s(to)),
        ("format", s(format)),
        ("changes", changes),
        ("unsupported", unsupported),
    ]))
}

struct Scratch {
    dir: PathBuf,
    files: Vec<PathBuf>,
}

impl Scratch {
    fn new() -> Result<Self> {
        let dir = env::temp_dir().join(format!("officegit-diff-{}", id()));
        let builder = fs::DirBuilder::new();
        #[cfg(unix)]
        let builder = {
            use std::os::unix::fs::DirBuilderExt;
            let mut builder = builder;
            builder.mode(0o700);
            builder
        };
        builder.create(&dir)?;
        Ok(Self { dir, files: vec![] })
    }

    fn write(&mut self, name: &str, bytes: &[u8]) -> Result<PathBuf> {
        let path = self.dir.join(name);
        let mut file = fs::File::create_new(&path)?;
        self.files.push(path.clone());
        file.write_all(bytes)?;
        Ok(path)
    }
}

impl Drop for Scratch {
    fn drop(&mut self) {
        for path in &self.files {
            let _ = fs::remove_file(path);
        }
        let _ = fs::remove_dir(&self.dir);
    }
}

fn adapter_error(message: impl Into<String>) -> Error {
    Error(9, "ADAPTER_ERROR", message.into())
}

fn semantic(extension: &str, script: &[u8], before: &[u8], after: &[u8]) -> Result<(J, J)> {
    let mut scratch = Scratch::new()?;
    let script = scratch.write("adapter.py", script)?;
    let before = scratch.write(&format!("before.{extension}"), before)?;
    let after = scratch.write(&format!("after.{extension}"), after)?;
    let python = env::var_os("OFFICEGIT_PYTHON").unwrap_or_else(|| "python".into());
    let output = Command::new(python)
        .args(["-B", "-P", "-X", "utf8"])
        .arg(script)
        .arg(before)
        .arg(after)
        .arg("--json")
        .stdin(Stdio::null())
        .output()
        .map_err(|error| adapter_error(format!("Cannot start Python for {extension}: {error}")))?;
    if !output.status.success() {
        return Err(adapter_error(format!(
            "{extension} adapter failed ({}): {}",
            output.status,
            String::from_utf8_lossy(&output.stderr).trim()
        )));
    }
    let result = std::str::from_utf8(&output.stdout)
        .ok()
        .and_then(parse)
        .ok_or_else(|| adapter_error(format!("Invalid JSON from {extension} adapter")))?;
    match (result.get("changes"), result.get("unsupported")) {
        (Some(changes @ J::Arr(_)), Some(unsupported @ J::Arr(_))) => {
            Ok((changes.clone(), unsupported.clone()))
        }
        _ => Err(adapter_error(format!("Invalid {extension} adapter result"))),
    }
}
