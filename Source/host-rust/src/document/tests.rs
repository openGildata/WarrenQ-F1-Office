// SPDX-License-Identifier: AGPL-3.0-only
use super::*;
use tempfile::TempDir;

fn fixture(name: &str) -> (TempDir, PathBuf, Arc<Document>) {
    let dir = tempfile::tempdir().unwrap();
    let path = dir.path().join(name);
    fs::write(&path, b"initial").unwrap();
    let doc = Arc::new(Document::new(Some(path.clone()), false));
    (dir, path, doc)
}

#[tokio::test]
async fn save_requires_read_and_new_grant() {
    let (_dir, path, doc) = fixture("进度 表.csv");
    assert!(!doc.grant(1));
    doc.read("t").unwrap();
    for req in [1, 2] {
        assert!(doc.grant(req));
        assert!(!doc.grant(req + 1));
        let body = format!("a,b\n1,{req}");
        let saved = doc
            .clone()
            .save(req, Body::from(body.clone()), false)
            .await
            .unwrap();
        assert_eq!(fs::read_to_string(&path).unwrap(), body);
        assert_eq!(
            saved.sha256,
            format!("{:x}", Sha256::digest(body.as_bytes()))
        );
        assert!(saved.copy_path.is_none());
        assert!(!doc.grant(req));
        assert!(
            doc.clone()
                .save(req, Body::from("again"), false)
                .await
                .is_err()
        );
    }
}

#[tokio::test]
async fn cancel_readonly_and_expiry_revoke_grants() {
    let (_dir, path, doc) = fixture("sample.txt");
    doc.read("t").unwrap();
    assert!(doc.grant(1));
    doc.cancel(1);
    assert!(doc.clone().save(1, Body::from("x"), false).await.is_err());
    assert!(doc.grant(2));
    doc.set_readonly(true);
    assert!(!doc.grant(3));
    doc.set_readonly(false);
    assert!(doc.clone().save(2, Body::from("x"), false).await.is_err());
    assert!(doc.grant(3));
    doc.access.lock().unwrap().grant.as_mut().unwrap().deadline = Instant::now();
    assert!(doc.save(3, Body::from("x"), false).await.is_err());
    assert_eq!(fs::read(path).unwrap(), b"initial");
}

#[tokio::test]
async fn preserve_external_changes_and_remove_temp() {
    let (dir, path, doc) = fixture("sample.csv");
    doc.read("t").unwrap();
    assert!(doc.grant(1));
    fs::write(&path, b"external").unwrap();
    assert!(doc.save(1, Body::from("modified"), false).await.is_err());
    assert_eq!(fs::read(path).unwrap(), b"external");
    assert_eq!(dir.path().read_dir().unwrap().count(), 1);
}

#[tokio::test]
async fn reject_empty_or_wrong_format() {
    let (_dir, path, doc) = fixture("report.xlsx");
    doc.read("t").unwrap();
    for (i, bytes) in [vec![], vec![1, 2, 3], empty_document("docx").unwrap()]
        .into_iter()
        .enumerate()
    {
        let req = i as i64 + 1;
        assert!(doc.grant(req));
        assert!(
            doc.clone()
                .save(req, Body::from(bytes), false)
                .await
                .is_err()
        );
        assert_eq!(fs::read(&path).unwrap(), b"initial");
    }
}

#[tokio::test]
async fn xls_copy_keeps_original_and_existing_copy() {
    let (_dir, path, doc) = fixture("sample.xls");
    let existing = path.with_extension("xlsx");
    fs::write(&existing, b"existing").unwrap();
    doc.read("t").unwrap();
    assert!(doc.grant(1));
    let body = empty_document("xlsx").unwrap();
    let saved = doc.save(1, Body::from(body.clone()), true).await.unwrap();
    assert_eq!(fs::read(path).unwrap(), b"initial");
    assert_eq!(fs::read(existing).unwrap(), b"existing");
    assert_eq!(fs::read(saved.copy_path.unwrap()).unwrap(), body);
}
