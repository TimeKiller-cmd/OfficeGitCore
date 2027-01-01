use crate::{
    Error, Result,
    digest::sha,
    json::{J, obj, parse, s},
};
use std::{
    collections::BTreeMap,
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
pub fn read_shared(path: &Path) -> Result<Vec<u8>> {
    Ok(read_shared_io(path)?)
}
pub fn read_shared_optional(path: &Path) -> Result<Option<Vec<u8>>> {
    match read_shared_io(path) {
        Ok(bytes) => Ok(Some(bytes)),
        Err(error) if error.kind() == std::io::ErrorKind::NotFound => Ok(None),
        Err(error) => Err(error.into()),
    }
}
fn read_shared_io(path: &Path) -> std::io::Result<Vec<u8>> {
    #[cfg(windows)]
    {
        use std::{io::Read, os::windows::fs::OpenOptionsExt};

        let mut file = OpenOptions::new()
            .read(true)
            .share_mode(0x00000001 | 0x00000002 | 0x00000004)
            .open(path)?;
        let mut bytes = Vec::new();
        file.read_to_end(&mut bytes)?;
        Ok(bytes)
    }
    #[cfg(not(windows))]
    {
        fs::read(path)
    }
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

pub(crate) struct OwnedPath(PathBuf);
impl Drop for OwnedPath {
    fn drop(&mut self) {
        let _ = fs::remove_file(&self.0);
    }
}
pub(crate) fn stage(path: &Path, bytes: &[u8]) -> Result<OwnedPath> {
    let tmp = path.with_file_name(format!(".officegit-{}.tmp", id()));
    let mut file = OpenOptions::new().write(true).create_new(true).open(&tmp)?;
    let guard = OwnedPath(tmp);
    file.write_all(bytes)?;
    file.sync_all()?;
    Ok(guard)
}
pub fn replace(path: &Path, bytes: &[u8]) -> Result<()> {
    stage(path, bytes)?.install(path)
}
impl OwnedPath {
    pub(crate) fn install(self, path: &Path) -> Result<()> {
        fs::rename(&self.0, path)?;
        Ok(())
    }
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

pub fn history_index(doc_id: &str, revisions: Vec<J>) -> J {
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
    decode_history(read_json(path)?, doc_id)
}

pub fn decode_history(index: J, doc_id: &str) -> Result<Vec<J>> {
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

pub fn revision_index(history: &[J]) -> Result<BTreeMap<&str, &J>> {
    let mut revisions = BTreeMap::new();
    for revision in history {
        let rev = field(revision, "rev_id")?;
        let valid_parent = match revision.get("parent") {
            Some(J::Null) => true,
            Some(J::Str(parent)) => revisions.contains_key(parent.as_str()),
            _ => false,
        };
        if !token(rev)
            || !token(field(revision, "digest_sha256")?)
            || !valid_parent
            || revisions.insert(rev, revision).is_some()
            || revision.get("size_bytes").and_then(J::uint).is_none()
            || revision.get("timestamp").and_then(J::uint).is_none()
            || revision
                .get("branch")
                .is_some_and(|name| !name.str().is_some_and(crate::branch::valid_name))
        {
            return Err(Error::integrity("Invalid revision graph"));
        }
        field(revision, "author")?;
        field(revision, "message")?;
    }
    Ok(revisions)
}

pub fn optional_json(path: &Path) -> Result<Option<J>> {
    if optional_file(path)? {
        read_json(path).map(Some)
    } else {
        Ok(None)
    }
}

fn optional_file(path: &Path) -> Result<bool> {
    match fs::symlink_metadata(path) {
        Ok(metadata) if metadata.file_type().is_file() && !is_reparse(&metadata) => Ok(true),
        Ok(_) => Err(Error::integrity("Expected a regular repository file")),
        Err(error) if error.kind() == std::io::ErrorKind::NotFound => Ok(false),
        Err(error) => Err(error.into()),
    }
}

pub struct Repo {
    pub root: PathBuf,
    pub dir: PathBuf,
    _lock: OwnedPath,
}
impl Repo {
    pub fn open(root: PathBuf, init: bool) -> Result<Self> {
        Self::open_at(root, ".officegit", init)
    }
    pub fn open_at(root: PathBuf, name: &str, init: bool) -> Result<Self> {
        let dir = root.join(name);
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
    pub fn metadata_dir(&self, name: &str, create: bool) -> Result<PathBuf> {
        let path = self.dir.join(name);
        if create {
            mkdir(&path)?;
        }
        if !create
            && fs::symlink_metadata(&path)
                .is_err_and(|error| error.kind() == std::io::ErrorKind::NotFound)
        {
            return Ok(path);
        }
        local_dir(&path)?;
        Ok(path)
    }
    pub fn object(&self, digest: &str) -> Result<Vec<u8>> {
        if !token(digest) {
            return Err(Error::integrity("Invalid digest"));
        }
        let path = self.dir.join("objects").join(digest);
        if !optional_file(&path)? {
            return Err(Error::integrity("Missing snapshot"));
        }
        let bytes =
            fs::read(path).map_err(|_| Error::integrity("Missing or unreadable snapshot"))?;
        if sha(&bytes) != digest {
            return Err(Error::integrity("Snapshot digest mismatch"));
        }
        Ok(bytes)
    }
    pub fn snapshot(&self, bytes: &[u8], digest: &str) -> Result<()> {
        if !token(digest) || sha(bytes) != digest {
            return Err(Error::integrity("Invalid snapshot digest"));
        }
        let path = self.dir.join("objects").join(digest);
        if !optional_file(&path)? {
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
    if !metadata.file_type().is_dir() || is_reparse(&metadata) {
        return Err(Error::integrity("Invalid repository directory"));
    }
    Ok(())
}
fn is_reparse(metadata: &fs::Metadata) -> bool {
    #[cfg(windows)]
    {
        use std::os::windows::fs::MetadataExt;
        metadata.file_attributes() & 0x400 != 0
    }
    #[cfg(not(windows))]
    {
        metadata.file_type().is_symlink()
    }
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
    if current != original || read_shared(path)? != original {
        return Err(Error::busy("Disk changed; create another preview"));
    }
    fs::rename(&tmp.0, path)
        .map_err(|error| Error::busy(format!("Replacement refused: {error}")))?;
    let actual = read_shared(path)
        .map_err(|_| Error::integrity("Restored file cannot be read; backup preserved"))?;
    if sha(&actual) != sha(target) || actual != target {
        return Err(Error::integrity(
            "Restore verification failed; backup preserved",
        ));
    }
    Ok(())
}
