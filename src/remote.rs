use crate::{Error, J, Repo, Result, branch::Branches, canonical, field, json::n, obj, s, store};
use std::{
    collections::BTreeMap,
    path::{Path, PathBuf},
};

pub fn url(document: &J) -> Result<Option<&str>> {
    match document.get("remoteUrl") {
        None | Some(J::Null) => Ok(None),
        Some(J::Str(url)) if !url.is_empty() => Ok(Some(url)),
        _ => Err(Error::integrity("Invalid remote URL in registry")),
    }
}

fn local_path(path: &str) -> bool {
    if path.contains("://") || path.starts_with("//") {
        return false;
    }
    if cfg!(windows)
        && path
            .as_bytes()
            .get(..2)
            .is_some_and(|prefix| prefix.iter().all(|byte| matches!(byte, 92 | b'/')))
    {
        let bytes = path.as_bytes();
        return bytes.starts_with(&[92, 92, b'?', 92])
            && bytes.len() >= 7
            && bytes[4].is_ascii_alphabetic()
            && bytes[5..7] == [b':', 92];
    }
    true
}

pub fn resolve(repo: &Repo, url: &str) -> Result<PathBuf> {
    if !local_path(url) {
        return Err(Error::args("Remote must be a local directory path"));
    }
    let root = canonical(&repo.root.join(Path::new(url)))?;
    if !local_path(crate::utf8(&root)?)
        || !root.is_dir()
        || root == repo.root
        || root.starts_with(&repo.dir)
    {
        return Err(Error::args("Remote must be a separate local directory"));
    }
    Ok(root)
}

fn snapshot(repo: &Repo, revision: &J) -> Result<Vec<u8>> {
    let bytes = repo.object(field(revision, "digest_sha256")?)?;
    if revision.get("size_bytes").and_then(J::uint) != Some(bytes.len() as u64) {
        return Err(Error::integrity("Snapshot size mismatch"));
    }
    Ok(bytes)
}

fn is_ancestor(old: &J, mut head: J, revisions: &BTreeMap<&str, &J>) -> bool {
    if *old == J::Null {
        return true;
    }
    while let Some(id) = head.str() {
        if *old == head {
            return true;
        }
        head = revisions[id].get("parent").unwrap().clone();
    }
    false
}

pub fn sync(
    repo: &Repo,
    document: &J,
    history_path: &Path,
    mut history: Vec<J>,
    branches: &Branches,
    push: bool,
) -> Result<J> {
    let url = url(document)?.ok_or_else(|| Error::args("Remote has not been configured"))?;
    let remote = Repo::open_at(resolve(repo, url)?, ".officegit-sync", push)?;
    let doc_id = field(document, "documentId")?;
    let manifest_path = remote.dir.join("revisions").join(format!("{doc_id}.json"));
    let manifest = store::optional_json(&manifest_path)?;
    let (incoming, incoming_branches) = if let Some(manifest) = &manifest {
        let index = manifest
            .get("history")
            .ok_or_else(|| Error::integrity("Missing remote history"))?;
        if index.get("documentId").and_then(J::str) != Some(doc_id) {
            return Err(Error::integrity("Invalid remote document identity"));
        }
        let incoming = store::decode_history(index.clone(), doc_id)?;
        let refs = manifest
            .get("refs")
            .ok_or_else(|| Error::integrity("Missing remote branches"))?;
        let refs = Branches::decode(refs, &store::revision_index(&incoming)?)?;
        (incoming, Some(refs))
    } else if push {
        (vec![], None)
    } else {
        return Err(Error::args("Document has not been pushed to the remote"));
    };
    let local_index = store::revision_index(&history)?;
    let incoming_index = store::revision_index(&incoming)?;
    for (&id, revision) in &incoming_index {
        if let Some(local) = local_index.get(id) {
            if local != revision {
                return Err(Error::integrity(
                    "Different metadata for the same revision ID",
                ));
            }
        } else if push {
            return Err(Error(
                4,
                "REMOTE_DIVERGED",
                "Pull remote revisions before pushing".into(),
            ));
        }
    }

    let transferred;
    if push {
        if let Some(refs) = incoming_branches {
            for (name, old) in refs.heads {
                if let Some(new) = branches.heads.get(&name) {
                    if !is_ancestor(&old, new.clone(), &local_index) {
                        return Err(Error(
                            4,
                            "REMOTE_DIVERGED",
                            format!("Remote branch {name} would not advance"),
                        ));
                    }
                }
            }
        }
        for revision in &history {
            let bytes = snapshot(repo, revision)?;
            remote.snapshot(&bytes, field(revision, "digest_sha256")?)?;
        }
        transferred = history.len() - incoming.len();
        let manifest = obj([
            ("history", store::history_index(doc_id, history)),
            ("refs", branches.data()),
        ]);
        store::save(&manifest_path, &manifest)?;
    } else {
        let mut missing = Vec::new();
        for revision in incoming {
            let bytes = snapshot(&remote, &revision)?;
            repo.snapshot(&bytes, field(&revision, "digest_sha256")?)?;
            if !local_index.contains_key(field(&revision, "rev_id")?) {
                missing.push(revision);
            }
        }
        transferred = missing.len();
        if !missing.is_empty() {
            branches.ensure_saved(repo, doc_id)?;
            history.extend(missing);
            store::save_history(history_path, doc_id, history)?;
        }
    }
    Ok(obj([
        ("documentId", s(doc_id)),
        ("remoteUrl", s(url)),
        ("revisionsTransferred", n(transferred)),
    ]))
}
