use crate::{
    Error, Result,
    digest::sha,
    json::{J, obj, parse, s},
};
use std::{
    fs::{self, OpenOptions},
    io::Write,
    path::{Path, PathBuf},
    sync::atomic::{AtomicU64, Ordering},
    time::{SystemTime, UNIX_EPOCH},
};

pub fn now() -> u128 {
    SystemTime::now()
        .duration_since(UNIX_EPOCH)
        .unwrap_or_default()
        .as_millis()
}
pub fn id() -> String {
    static NEXT: AtomicU64 = AtomicU64::new(0);
    sha(format!(
        "{}:{}:{}",
        SystemTime::now()
            .duration_since(UNIX_EPOCH)
            .unwrap_or_default()
            .as_nanos(),
        std::process::id(),
        NEXT.fetch_add(1, Ordering::Relaxed)
    )
    .as_bytes())
}

pub fn read_json(path: &Path) -> Result<J> {
    parse(&fs::read_to_string(path)?).ok_or_else(|| Error::integrity("Invalid repository JSON"))
}
pub fn array(value: J) -> Result<Vec<J>> {
    if let J::Arr(values) = value {
        Ok(values)
    } else {
        Err(Error::integrity("Expected repository array"))
    }
}
pub fn field<'a>(value: &'a J, key: &str) -> Result<&'a str> {
    value
        .get(key)
        .and_then(J::str)
        .ok_or_else(|| Error::integrity(format!("Missing or invalid {key}")))
}
pub fn token(value: &str) -> bool {
    value.len() == 64
        && value
            .bytes()
            .all(|byte| matches!(byte,b'0'..=b'9'|b'a'..=b'f'))
}

struct OwnedPath(PathBuf);
impl Drop for OwnedPath {
    fn drop(&mut self) {
        let _ = fs::remove_file(&self.0);
    }
}
fn stage(path: &Path, bytes: &[u8]) -> Result<OwnedPath> {
    let tmp = path.with_file_name(format!(".officegit-{}.tmp", id()));
    let mut file = OpenOptions::new().write(true).create_new(true).open(&tmp)?;
    let guard = OwnedPath(tmp);
    file.write_all(bytes)?;
    file.sync_all()?;
    Ok(guard)
}
pub fn replace(path: &Path, bytes: &[u8]) -> Result<()> {
    let tmp = stage(path, bytes)?;
    fs::rename(&tmp.0, path)?;
    Ok(())
}
pub fn publish(path: &Path, bytes: &[u8]) -> Result<()> {
    let tmp = stage(path, bytes)?;
    fs::hard_link(&tmp.0, path).map_err(|error| {
        if error.kind() == std::io::ErrorKind::AlreadyExists {
            Error::busy("Destination already exists")
        } else {
            error.into()
        }
    })
}
pub fn save(path: &Path, value: &J) -> Result<()> {
    replace(path, value.to_string().as_bytes())
}

fn history_index(doc_id: &str, revisions: Vec<J>) -> J {
    let revisions = J::Arr(revisions);
    let digest = sha(revisions.to_string().as_bytes());
    obj([
        ("documentId", s(doc_id)),
        ("digest_sha256", s(digest)),
        ("revisions", revisions),
    ])
}

pub fn init_history(path: &Path, doc_id: &str) -> Result<()> {
    match fs::symlink_metadata(path) {
        Err(error) if error.kind() == std::io::ErrorKind::NotFound => {
            save_history(path, doc_id, vec![])
        }
        Err(error) => Err(error.into()),
        Ok(_) => Err(Error::integrity("History index already exists")),
    }
}

pub fn save_history(path: &Path, doc_id: &str, revisions: Vec<J>) -> Result<()> {
    save(path, &history_index(doc_id, revisions))
}

pub fn read_history(path: &Path, doc_id: &str) -> Result<Vec<J>> {
    let metadata = fs::symlink_metadata(path).map_err(|error| {
        if error.kind() == std::io::ErrorKind::NotFound {
            Error::integrity("History index is missing; restore it from a trusted backup")
        } else {
            error.into()
        }
    })?;
    if !metadata.file_type().is_file() {
        return Err(Error::integrity("History index must be a regular file"));
    }
    let index = read_json(path)?;
    match index {
        J::Arr(revisions) if !revisions.is_empty() => Ok(revisions),
        J::Arr(_) => Err(Error::integrity("Unverified empty history index")),
        J::Obj(mut index) => {
            let revisions = index
                .remove("revisions")
                .ok_or_else(|| Error::integrity("History index has no revisions field"))?;
            if index.get("documentId").and_then(J::str) != Some(doc_id)
                || index.get("digest_sha256").and_then(J::str)
                    != Some(sha(revisions.to_string().as_bytes()).as_str())
            {
                return Err(Error::integrity(
                    "History index identity or checksum mismatch",
                ));
            }
            array(revisions)
        }
        _ => Err(Error::integrity("Invalid history index")),
    }
}

pub struct Repo {
    pub root: PathBuf,
    pub dir: PathBuf,
    _lock: OwnedPath,
}
impl Repo {
    pub fn open(root: PathBuf, init: bool) -> Result<Self> {
        let dir = root.join(".officegit");
        if init {
            mkdir(&dir)?;
        }
        if !dir.is_dir() {
            return Err(Error::args("Workspace has not been initialized"));
        }
        local_dir(&dir)?;
        let lock = dir.join("write.lock");
        OpenOptions::new()
            .write(true)
            .create_new(true)
            .open(&lock)
            .map_err(|error| {
                if error.kind() == std::io::ErrorKind::AlreadyExists {
                    Error::busy("Repository is locked")
                } else {
                    error.into()
                }
            })?;
        let result = Self {
            root,
            dir,
            _lock: OwnedPath(lock),
        };
        for name in ["objects", "revisions", "previews"] {
            let path = result.dir.join(name);
            if init {
                mkdir(&path)?;
            }
            local_dir(&path)?;
        }
        let registry = result.dir.join("registry.json");
        if init && !registry.try_exists()? {
            save(&registry, &J::Arr(vec![]))?;
        }
        Ok(result)
    }
    pub fn object(&self, digest: &str) -> Result<Vec<u8>> {
        if !token(digest) {
            return Err(Error::integrity("Invalid digest"));
        }
        let bytes = fs::read(self.dir.join("objects").join(digest))
            .map_err(|_| Error::integrity("Missing or unreadable snapshot"))?;
        if sha(&bytes) != digest {
            return Err(Error::integrity("Snapshot digest mismatch"));
        }
        Ok(bytes)
    }
    pub fn snapshot(&self, bytes: &[u8], digest: &str) -> Result<()> {
        let path = self.dir.join("objects").join(digest);
        if !path.try_exists()? {
            let tmp = stage(&path, bytes)?;
            fs::rename(&tmp.0, &path)?;
        }
        if self.object(digest)? != bytes {
            return Err(Error::integrity("Snapshot bytes mismatch"));
        }
        Ok(())
    }
}
fn mkdir(path: &Path) -> Result<()> {
    match fs::create_dir(path) {
        Ok(()) => Ok(()),
        Err(error) if error.kind() == std::io::ErrorKind::AlreadyExists => Ok(()),
        Err(error) => Err(error.into()),
    }
}
fn local_dir(path: &Path) -> Result<()> {
    let metadata = fs::symlink_metadata(path)?;
    #[cfg(windows)]
    {
        use std::os::windows::fs::MetadataExt;
        if metadata.file_attributes() & 0x400 != 0 {
            return Err(Error::integrity("Repository directory is a reparse point"));
        }
    }
    if !metadata.file_type().is_dir() {
        return Err(Error::integrity("Invalid repository directory"));
    }
    Ok(())
}
pub fn restore(path: &Path, original: &[u8], target: &[u8]) -> Result<()> {
    let tmp = stage(path, target)?;
    fs::set_permissions(&tmp.0, fs::metadata(path)?.permissions())?;
    let mut options = OpenOptions::new();
    options.read(true);
    #[cfg(windows)]
    {
        use std::os::windows::fs::OpenOptionsExt;
        options.share_mode(1 | 4);
    }
    let mut original_file = options.open(path).map_err(|error| {
        Error::busy(format!(
            "Cannot open original for safe replacement: {error}"
        ))
    })?;
    let mut current = Vec::new();
    std::io::Read::read_to_end(&mut original_file, &mut current)?;
    if current != original || fs::read(path)? != original {
        return Err(Error::busy("Disk changed; create another preview"));
    }
    fs::rename(&tmp.0, path)
        .map_err(|error| Error::busy(format!("Replacement refused: {error}")))?;
    let actual = fs::read(path)
        .map_err(|_| Error::integrity("Restored file cannot be read; backup preserved"))?;
    if sha(&actual) != sha(target) || actual != target {
        return Err(Error::integrity(
            "Restore verification failed; backup preserved",
        ));
    }
    Ok(())
}
