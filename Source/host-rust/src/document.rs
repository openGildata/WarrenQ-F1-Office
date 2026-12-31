// SPDX-License-Identifier: AGPL-3.0-only
use axum::body::Body;
use http_body_util::BodyExt;
use sha2::{Digest, Sha256};
use std::{
    collections::BTreeMap,
    fs::{self, File, OpenOptions},
    io::{self, Cursor, Read, Seek, Write},
    path::{Path, PathBuf},
    sync::{Arc, Mutex},
    time::{Duration, Instant},
};
use tempfile::{NamedTempFile, TempPath};
use tokio::io::AsyncWriteExt;
use zip::{ZipArchive, ZipWriter, write::SimpleFileOptions};

type Hash = [u8; 32];

struct Grant {
    request: i64,
    deadline: Instant,
    writing: bool,
}

struct Access {
    readonly: bool,
    initial: Option<Hash>,
    grant: Option<Grant>,
    last: i64,
}

pub struct Document {
    pub path: Option<PathBuf>,
    access: Mutex<Access>,
}

pub struct Saved {
    pub sha256: String,
    pub copy_path: Option<PathBuf>,
}

fn denied() -> io::Error {
    io::Error::from(io::ErrorKind::PermissionDenied)
}
fn invalid() -> io::Error {
    io::Error::from(io::ErrorKind::InvalidData)
}

impl Document {
    pub fn new(path: Option<PathBuf>, readonly: bool) -> Self {
        Self {
            path,
            access: Mutex::new(Access {
                readonly,
                initial: None,
                grant: None,
                last: 0,
            }),
        }
    }
    pub fn extension(&self) -> String {
        self.path
            .as_ref()
            .and_then(|p| p.extension())
            .unwrap_or_default()
            .to_string_lossy()
            .to_ascii_lowercase()
    }
    pub fn set_readonly(&self, flag: bool) {
        let mut access = self.access.lock().unwrap();
        access.readonly = flag;
        if flag {
            access.grant = None;
        }
    }
    pub fn grant(&self, request: i64) -> bool {
        let mut a = self.access.lock().unwrap();
        let now = Instant::now();
        if a.readonly
            || a.initial.is_none()
            || request <= a.last
            || a.grant.as_ref().is_some_and(|g| g.deadline > now)
        {
            return false;
        }
        a.grant = Some(Grant {
            request,
            deadline: now + Duration::from_secs(30),
            writing: false,
        });
        a.last = request;
        true
    }
    pub fn cancel(&self, request: i64) {
        let mut a = self.access.lock().unwrap();
        if a.grant.as_ref().is_some_and(|g| g.request == request) {
            a.grant = None;
        }
    }
    pub fn read(&self, id: &str) -> io::Result<Vec<u8>> {
        let Some(path) = &self.path else {
            return empty_document(id.strip_prefix('_').ok_or_else(invalid)?);
        };
        // Windows 默认同时允许其他程序读取、写入和替换文档。
        let file = File::open(path)?;
        let size = file.metadata()?.len();
        if size == 0 || size > i32::MAX as u64 {
            return Err(invalid());
        }
        let mut bytes = Vec::new();
        file.take(size).read_to_end(&mut bytes)?;
        if bytes.len() as u64 != size {
            return Err(invalid());
        }
        let initial: Hash = Sha256::digest(&bytes).into();
        self.access.lock().unwrap().initial.get_or_insert(initial);
        Ok(bytes)
    }

    // 同一请求只能开始一次写入。取消、切换只读、关闭和超时均会阻止最终替换。
    pub async fn save(
        self: Arc<Self>,
        request: i64,
        body: Body,
        allow_copy: bool,
    ) -> io::Result<Saved> {
        let (initial, deadline) = {
            let mut a = self.access.lock().unwrap();
            let initial = a.initial.ok_or_else(denied)?;
            let g = a.grant.as_mut().ok_or_else(denied)?;
            if g.request != request || g.writing || g.deadline <= Instant::now() {
                return Err(denied());
            }
            g.writing = true;
            (initial, g.deadline)
        };
        let ticket = Ticket { doc: self, request };
        let original = ticket.doc.path.as_ref().ok_or_else(denied)?;
        let dir = original.parent().ok_or_else(invalid)?;
        let tmp = NamedTempFile::new_in(dir)?;
        let (file, path) = tmp.into_parts();
        let mut out = tokio::fs::File::from_std(file);
        tokio::time::timeout_at(deadline.into(), write_body(&mut out, body))
            .await
            .map_err(|_| denied())??;
        let file = out.into_std().await;
        tokio::task::spawn_blocking(move || ticket.finish(file, path, initial, allow_copy))
            .await
            .map_err(io::Error::other)?
    }
}

async fn write_body(out: &mut tokio::fs::File, mut body: Body) -> io::Result<()> {
    let mut total = 0u64;
    while let Some(frame) = body.frame().await {
        let frame = frame.map_err(|_| invalid())?;
        if let Some(chunk) = frame.data_ref() {
            total += chunk.len() as u64;
            if total > i32::MAX as u64 {
                return Err(invalid());
            }
            out.write_all(chunk).await?;
        }
    }
    if total == 0 {
        return Err(invalid());
    }
    out.flush().await
}

struct Ticket {
    doc: Arc<Document>,
    request: i64,
}
impl Drop for Ticket {
    fn drop(&mut self) {
        self.doc.cancel(self.request);
    }
}

impl Ticket {
    fn finish(
        &self,
        mut file: File,
        temp: TempPath,
        initial: Hash,
        allow_copy: bool,
    ) -> io::Result<Saved> {
        let original = self.doc.path.as_ref().ok_or_else(denied)?;
        let ext = self.doc.extension();
        file.rewind()?;
        let mut head = [0; 4];
        let copy = allow_copy
            && ext == "xls"
            && file.read_exact(&mut head).is_ok()
            && head == *b"PK\x03\x04";
        let part = match ext.as_str() {
            "docx" | "docm" => Some("word/document.xml"),
            "xlsx" | "xlsm" => Some("xl/workbook.xml"),
            "pptx" | "pptm" => Some("ppt/presentation.xml"),
            _ if copy => Some("xl/workbook.xml"),
            _ => None,
        };
        if let Some(part) = part {
            file.rewind()?;
            let zip = ZipArchive::new(&mut file).map_err(|_| invalid())?;
            if !zip.file_names().any(|n| n == part) {
                return Err(invalid());
            }
        }
        let digest = hash_file(&mut file)?;
        file.sync_all()?;
        drop(file);
        // 比较打开时的内容。检查期间尽量阻止外部写入，不直接截断原件。
        if !copy {
            let meta = fs::symlink_metadata(original)?;
            if !meta.is_file() || meta.permissions().readonly() {
                return Err(denied());
            }
            let mut options = OpenOptions::new();
            options.read(true);
            #[cfg(windows)]
            {
                use std::os::windows::fs::{MetadataExt, OpenOptionsExt};
                if meta.file_attributes() & 0x400 != 0 {
                    return Err(denied());
                }
                options.share_mode(0x1 | 0x4);
            }
            let mut current = options.open(original)?;
            if hash_file(&mut current)? != initial {
                return Err(io::Error::other("文件已被其他程序修改"));
            }
            #[cfg(unix)]
            fs::set_permissions(&temp, meta.permissions())?;
            // Windows 替换前需要释放原件的读取句柄。
        }
        let mut a = self.doc.access.lock().unwrap();
        if a.readonly
            || !a.grant.as_ref().is_some_and(|g| {
                g.request == self.request && g.writing && Instant::now() < g.deadline
            })
        {
            return Err(denied());
        }
        let copy_path = if copy {
            Some(persist_copy(temp, original)?)
        } else {
            temp.persist(original).map_err(|e| e.error)?;
            a.initial = Some(digest);
            None
        };
        a.grant = None;
        let sha256 = digest.iter().map(|x| format!("{x:02x}")).collect();
        Ok(Saved { sha256, copy_path })
    }
}
fn hash_file(file: &mut File) -> io::Result<Hash> {
    file.rewind()?;
    let mut hash = Sha256::new();
    io::copy(file, &mut hash)?;
    Ok(hash.finalize().into())
}

fn persist_copy(mut temp: TempPath, source: &Path) -> io::Result<PathBuf> {
    let stem = source.file_stem().ok_or_else(invalid)?.to_string_lossy();
    for number in 0..10000 {
        let next = if number == 0 {
            source.with_extension("xlsx")
        } else {
            source.with_file_name(format!("{stem}({number}).xlsx"))
        };
        match temp.persist_noclobber(&next) {
            Ok(()) => return Ok(next),
            Err(e) if e.error.kind() == io::ErrorKind::AlreadyExists => temp = e.path,
            Err(e) => return Err(e.error),
        }
    }
    Err(io::Error::other("无法为副本选择可用的文件名"))
}

// 预热文档仅在内存中创建，内容与 C# 示例中的空白文档一致。
fn empty_document(ext: &str) -> io::Result<Vec<u8>> {
    type Fields = BTreeMap<String, String>;
    let templates: BTreeMap<String, Fields> =
        serde_json::from_str(include_str!("../resources/empty.json"))?;
    let fields = templates.get(ext).ok_or_else(invalid)?;
    let mut zip = ZipWriter::new(Cursor::new(Vec::new()));
    for (name, xml) in fields {
        zip.start_file(
            name.as_str(),
            SimpleFileOptions::default().compression_method(zip::CompressionMethod::Stored),
        )?;
        zip.write_all(xml.as_bytes())?;
    }
    Ok(zip.finish()?.into_inner())
}

#[cfg(test)]
mod tests;
