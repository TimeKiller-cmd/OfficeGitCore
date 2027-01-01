use crate::{Args, Error, J, Repo, Result, field, obj, s, sha, store};
use std::{collections::BTreeMap, fs, path::Path};

pub struct Branches {
    pub current: String,
    pub heads: BTreeMap<String, J>,
}

pub fn valid_name(name: &str) -> bool {
    !name.is_empty()
        && name.len() <= 128
        && !name.starts_with('/')
        && !name.ends_with('/')
        && !name.contains("//")
        && !name.contains("..")
        && name.split('/').all(|seg| {
            !seg.is_empty()
                && seg.as_bytes()[0].is_ascii_alphanumeric()
                && seg
                    .bytes()
                    .all(|byte| byte.is_ascii_alphanumeric() || b"._-".contains(&byte))
        })
}

impl Branches {
    pub fn main(head: J) -> Self {
        Self {
            current: "main".into(),
            heads: BTreeMap::from([("main".into(), head)]),
        }
    }

    pub fn load(repo: &Repo, doc_id: &str, history: &[J]) -> Result<Self> {
        let path = repo
            .metadata_dir("branches", false)?
            .join(format!("{doc_id}.json"));
        let revisions = store::revision_index(history)?;
        if let Some(data) = store::optional_json(&path)? {
            return Self::decode(&data, &revisions);
        }
        let mut head = J::Null;
        for revision in history {
            if revision.get("parent") != Some(&head) {
                return Err(Error::integrity(
                    "Missing branch metadata for nonlinear history",
                ));
            }
            head = s(field(revision, "rev_id")?);
        }
        Ok(Self::main(head))
    }

    pub fn decode(data: &J, revisions: &BTreeMap<&str, &J>) -> Result<Self> {
        let current = field(data, "currentBranch")?.to_owned();
        let Some(J::Arr(branches)) = data.get("branches") else {
            return Err(Error::integrity("Missing branches array"));
        };
        let mut heads = BTreeMap::new();
        for branch in branches {
            let name = field(branch, "name")?;
            let head = branch
                .get("head")
                .ok_or_else(|| Error::integrity("Missing branch head"))?;
            if !valid_name(name)
                || (*head != J::Null && !head.str().is_some_and(|rev| revisions.contains_key(rev)))
                || heads.insert(name.into(), head.clone()).is_some()
            {
                return Err(Error::integrity("Invalid branch record"));
            }
        }
        if !heads.contains_key("main") || !heads.contains_key(&current) {
            return Err(Error::integrity("Missing main or current branch"));
        }
        Ok(Self { current, heads })
    }

    pub fn head(&self) -> &J {
        &self.heads[&self.current]
    }

    pub fn data(&self) -> J {
        obj([
            ("currentBranch", s(&self.current)),
            (
                "branches",
                J::Arr(
                    self.heads
                        .iter()
                        .map(|(name, head)| obj([("name", s(name)), ("head", head.clone())]))
                        .collect(),
                ),
            ),
        ])
    }

    pub fn path(repo: &Repo, doc_id: &str) -> Result<std::path::PathBuf> {
        Ok(repo
            .metadata_dir("branches", true)?
            .join(format!("{doc_id}.json")))
    }

    pub fn save(&self, repo: &Repo, doc_id: &str) -> Result<()> {
        store::save(&Self::path(repo, doc_id)?, &self.data())
    }

    pub fn ensure_saved(&self, repo: &Repo, doc_id: &str) -> Result<()> {
        let path = Self::path(repo, doc_id)?;
        if !path.try_exists()? {
            store::save(&path, &self.data())?;
        }
        Ok(())
    }
}

pub fn record<'a>(history: &'a [J], document: &'a J, head: &J) -> &'a J {
    history
        .iter()
        .find(|revision| revision.get("rev_id") == Some(head))
        .unwrap_or(document)
}

pub fn run(
    args: &Args,
    repo: &Repo,
    path: &Path,
    document: &J,
    history: &[J],
    mut branches: Branches,
) -> Result<J> {
    let doc_id = field(document, "documentId")?;
    if args.command == "branch list" {
        return Ok(branches.data());
    }
    let name = args.require("--name")?;
    if !valid_name(name) {
        return Err(Error::args("Invalid branch name"));
    }
    match args.command.as_str() {
        "branch create" => {
            if branches.heads.contains_key(name) {
                return Err(Error::args("Branch already exists"));
            }
            branches.heads.insert(name.into(), branches.head().clone());
        }
        "branch delete" => {
            if name == "main" || name == branches.current {
                return Err(Error::args("Cannot delete main or the current branch"));
            }
            if branches.heads.remove(name).is_none() {
                return Err(Error::args("Unknown branch"));
            }
        }
        "branch switch" => {
            let target = branches
                .heads
                .get(name)
                .ok_or_else(|| Error::args("Unknown branch"))?;
            if name == branches.current {
                return Ok(branches.data());
            }
            let target = record(history, document, target);
            let target_digest = field(target, "digest_sha256")?;
            let original = fs::read(path).map_err(|error| {
                if error.kind() == std::io::ErrorKind::NotFound {
                    Error::busy("Original is missing")
                } else {
                    error.into()
                }
            })?;
            let original_digest = sha(&original);
            if original_digest != target_digest {
                let current = record(history, document, branches.head());
                if field(current, "digest_sha256")? != original_digest {
                    return Err(Error(
                        4,
                        "DIRTY_WORKTREE",
                        "Disk differs from the current branch".into(),
                    ));
                }
                if !args.closed {
                    return Err(Error::busy(
                        "Close the host, then explicitly pass --assume-closed",
                    ));
                }
                let snapshot = repo.object(target_digest)?;
                if target.get("size_bytes").and_then(J::uint) != Some(snapshot.len() as u64) {
                    return Err(Error::integrity("Snapshot size mismatch"));
                }
                repo.snapshot(&original, &original_digest)?;
                branches.current = name.into();
                let metadata = Branches::path(repo, doc_id)?;
                let staged = store::stage(&metadata, branches.data().to_string().as_bytes())?;
                store::restore(path, &original, &snapshot)?;
                staged.install(&metadata).map_err(|error| {
                    Error::integrity(format!(
                        "Snapshot replaced but branch metadata could not be installed: {}; original preserved in objects/{original_digest}",
                        error.2
                    ))
                })?;
                return Ok(branches.data());
            }
            branches.current = name.into();
        }
        _ => unreachable!(),
    }
    branches.save(repo, doc_id)?;
    Ok(branches.data())
}
