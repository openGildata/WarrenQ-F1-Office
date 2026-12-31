// SPDX-License-Identifier: AGPL-3.0-only
use crate::document::Document;
use serde::Deserialize;
use serde_json::{Value, json};
use std::{
    collections::{HashMap, HashSet},
    io,
    path::PathBuf,
    sync::{
        Arc, Mutex,
        atomic::{AtomicBool, Ordering},
    },
};
use tokio::sync::{Mutex as AsyncMutex, mpsc};

pub fn send(value: Value) {
    println!("{value}");
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase")]
struct Command {
    #[serde(rename = "type")]
    kind: String,
    #[serde(default)]
    request: i64,
    id: Option<String>,
    path: Option<PathBuf>,
    read_only: Option<bool>,
    user: Option<String>,
}

// 浏览器没有文档路径、授权和写入成功回执的控制权。
#[derive(Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct PageEvent {
    #[serde(rename = "type")]
    kind: String,
    tab_id: Option<String>,
    #[serde(default)]
    request: i64,
    read_only: Option<bool>,
    dirty: Option<bool>,
    operation: Option<String>,
}

pub struct Session {
    docs: Mutex<HashMap<String, Arc<Document>>>,
    ready: AtomicBool,
    tx: mpsc::UnboundedSender<Value>,
    pub rx: AsyncMutex<mpsc::UnboundedReceiver<Value>>,
}

impl Session {
    pub fn new() -> Self {
        let (tx, rx) = mpsc::unbounded_channel();
        Self {
            docs: Mutex::default(),
            ready: AtomicBool::new(false),
            tx,
            rx: AsyncMutex::new(rx),
        }
    }
    pub fn get(&self, id: &str) -> Option<Arc<Document>> {
        self.docs.lock().unwrap().get(id).cloned()
    }
    fn queue(&self, command: Value) {
        let _ = self.tx.send(command);
    }
    fn open(
        &self,
        id: &str,
        path: PathBuf,
        request: i64,
        readonly: bool,
        background: bool,
    ) -> Option<()> {
        if !path.is_absolute() || !path.is_file() {
            return None;
        }
        let name = path.file_name()?.to_str()?.to_owned();
        let mut docs = self.docs.lock().unwrap();
        if let Some(doc) = docs.get(id) {
            if doc.path.as_deref() != Some(path.as_path()) {
                return None;
            }
            if background {
                return Some(());
            }
            doc.set_readonly(readonly);
        } else {
            docs.insert(
                id.into(),
                Arc::new(Document::new(Some(path), readonly || background)),
            );
        }
        self.queue_open(id, &name, request, readonly || background, background);
        Some(())
    }
    fn queue_open(&self, id: &str, name: &str, request: i64, readonly: bool, background: bool) {
        self.queue(
            json!({"type":"open","tabId":id,"fileName":name,"url":format!("/api/files/{id}"),
            "request":request,"readOnly":readonly,"background":background}),
        );
    }
    pub fn open_sample(&self, path: PathBuf) -> io::Result<()> {
        self.open("demo", path, 1, true, false)
            .ok_or_else(|| io::Error::other("示例文档不可用"))
    }
    pub fn shutdown(&self) {
        for doc in self.docs.lock().unwrap().drain().map(|(_, v)| v) {
            doc.set_readonly(true);
        }
    }
    pub fn receive(&self, event: PageEvent) {
        let op = event.operation.as_deref();
        let kind = event.kind.as_str();
        if kind == "ready" {
            let typ = if self.ready.swap(true, Ordering::Relaxed) {
                "reloaded"
            } else {
                "ready"
            };
            send(json!({"type":typ,"request":0}));
            return;
        }
        if kind == "error" && op == Some("initialize") {
            send(json!({"type":"error","operation":"initialize","request":0}));
            return;
        }
        let Some(id) = event.tab_id else {
            return;
        };
        let Some(doc) = self.get(&id) else {
            return;
        };
        if doc.path.is_none()
            || !matches!(
                kind,
                "opened" | "dirty" | "readonly" | "committed" | "save-request" | "error"
            )
        {
            return;
        }
        if kind == "error" && op == Some("save") {
            doc.cancel(event.request);
        }
        let mut value = json!({"type":kind,"id":id,"request":event.request});
        if let Some(flag) = event.dirty {
            value["dirty"] = json!(flag);
        }
        if let Some(flag) = event.read_only {
            value["readOnly"] = json!(flag);
        }
        if let Some(name) = op {
            value["operation"] = json!(name);
        }
        send(value);
    }
}

#[derive(Default)]
pub struct Client {
    name: String,
    warm: HashSet<&'static str>,
}
impl Client {
    pub fn process(&mut self, s: &Session, line: &str) -> bool {
        let Ok(cmd) = serde_json::from_str::<Command>(line) else {
            send(json!({"type":"error","operation":"command","request":0}));
            return true;
        };
        if cmd.kind == "shutdown" {
            return false;
        }
        if self.dispatch(s, &cmd).is_none() {
            send(json!({"type":"error","operation":cmd.kind,"request":cmd.request,"id":cmd.id}));
        }
        true
    }
    fn dispatch(&mut self, s: &Session, cmd: &Command) -> Option<()> {
        let op = cmd.kind.as_str();
        if op == "user" {
            let user = cmd.user.as_deref().unwrap_or_default().trim();
            if !user.is_empty() && user.encode_utf16().count() <= 256 && user != self.name {
                self.name = user.to_owned();
                s.queue(json!({"type":"setUser","user":user,"request":0}));
            }
            return Some(());
        }
        let id = cmd.id.as_deref()?;
        if id.is_empty()
            || id.len() > 64
            || id.starts_with('_')
            || !id
                .bytes()
                .all(|b| b.is_ascii_alphanumeric() || b == b'-' || b == b'_')
        {
            return None;
        }
        let req = cmd.request;
        let ro = cmd.read_only.unwrap_or(true);
        if matches!(op, "open" | "preload") {
            return s.open(id, cmd.path.clone()?, req, ro, op == "preload");
        }
        if op == "close" {
            if let Some(doc) = s.docs.lock().unwrap().remove(id) {
                doc.set_readonly(true);
                s.queue(json!({"type":"close","tabId":id,"request":req}));
            }
            return Some(());
        }
        let doc = s.get(id)?;
        match op {
            "warm" => {
                let used = match doc.extension().as_str() {
                    "xlsx" | "xls" | "xlsm" | "ods" | "csv" => "xlsx",
                    "pptx" | "ppt" | "pptm" | "odp" => "pptx",
                    _ => "docx",
                };
                for ext in ["docx", "xlsx", "pptx"] {
                    if ext == used || !self.warm.insert(ext) {
                        continue;
                    }
                    let key = format!("_{ext}");
                    s.docs
                        .lock()
                        .unwrap()
                        .insert(key.clone(), Arc::new(Document::new(None, true)));
                    s.queue_open(&key, &format!("empty.{ext}"), 0, true, true);
                }
            }
            "readonly" => {
                doc.set_readonly(ro);
                s.queue(json!({"type":op,"tabId":id,"request":req,"readOnly":ro}));
            }
            "commit" | "save" => {
                if op == "save" && !doc.grant(req) {
                    return None;
                }
                s.queue(json!({"type":op,"tabId":id,"request":req}));
            }
            "cancel" => doc.cancel(req),
            _ => return None,
        }
        Some(())
    }
}
