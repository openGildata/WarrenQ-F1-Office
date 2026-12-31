// SPDX-License-Identifier: AGPL-3.0-only
use crate::session::{self, Session};
use axum::{
    Json, Router,
    body::{Body, to_bytes},
    extract::{Path, Query, Request, State},
    http::{HeaderValue, Method, StatusCode as Status, Uri, header},
    middleware::{self, Next},
    response::{IntoResponse, Response},
    routing::{get, post},
};
use percent_encoding::{NON_ALPHANUMERIC, percent_decode_str, utf8_percent_encode};
use serde::Deserialize;
use serde_json::json;
use std::{io, path::PathBuf, sync::Arc, time::Duration};
use tokio::{fs, time::timeout};
use tokio_util::io::ReaderStream;

struct App {
    session: Arc<Session>,
    root: PathBuf,
    addr: String,
    key: String,
    allow_copy: bool,
    embed: String,
    frame: String,
}

type Context = State<Arc<App>>;

pub fn router(
    session: Arc<Session>,
    root: PathBuf,
    addr: String,
    key: String,
    allow_copy: bool,
) -> Router {
    let mut embed = include_str!("../resources/embed.html").to_string();
    embed.push_str(&toolbar(true));
    if allow_copy {
        embed.push_str(r#"<meta name="allow-xlsx-copy" content="true">"#);
    }
    let app = Arc::new(App {
        session,
        root,
        addr,
        key,
        allow_copy,
        embed,
        frame: toolbar(false),
    });
    Router::new()
        .route("/api/command", get(command))
        .route("/api/event", post(event))
        .route("/api/files/{id}", get(file))
        .route("/api/save", post(save))
        .route("/api/x2t-ready", get(|| async { "ok" }))
        .fallback(resource)
        .layer(middleware::from_fn_with_state(app.clone(), guard))
        .with_state(app)
}

async fn guard(State(app): Context, req: Request, next: Next) -> Response {
    let h = req.headers();
    if h.get(header::HOST).is_none_or(|v| v != app.addr.as_str()) {
        return Status::FORBIDDEN.into_response();
    }
    let api = req.uri().path().starts_with("/api/");
    if api {
        if h.get("x-office-session")
            .is_none_or(|v| v != app.key.as_str())
            || h.get(header::ORIGIN)
                .is_some_and(|v| v != format!("http://{}", app.addr).as_str())
        {
            return Status::FORBIDDEN.into_response();
        }
        if req.method() == Method::HEAD {
            return Status::METHOD_NOT_ALLOWED.into_response();
        }
    }
    let mut response = next.run(req).await;
    let h = response.headers_mut();
    for (name, value) in [
        ("cross-origin-opener-policy", "same-origin"),
        ("cross-origin-embedder-policy", "require-corp"),
        ("cross-origin-resource-policy", "same-origin"),
        ("x-content-type-options", "nosniff"),
        ("referrer-policy", "no-referrer"),
    ] {
        h.insert(name, HeaderValue::from_static(value));
    }
    if api {
        h.insert(header::CACHE_CONTROL, HeaderValue::from_static("no-store"));
    }
    response
}

async fn command(State(app): Context) -> Response {
    let next = async { app.session.rx.lock().await.recv().await };
    match timeout(Duration::from_secs(20), next).await {
        Ok(Some(cmd)) => Json(cmd).into_response(),
        Ok(None) => Status::SERVICE_UNAVAILABLE.into_response(),
        Err(_) => Status::NO_CONTENT.into_response(),
    }
}

async fn event(State(app): Context, body: Body) -> Result<&'static str, Status> {
    let data = to_bytes(body, 16384)
        .await
        .map_err(|_| Status::BAD_REQUEST)?;
    app.session
        .receive(serde_json::from_slice(&data).map_err(|_| Status::BAD_REQUEST)?);
    Ok("ok")
}

async fn file(State(app): Context, Path(id): Path<String>) -> Result<Response, Status> {
    let doc = app.session.get(&id).ok_or(Status::NOT_FOUND)?;
    let name = doc
        .path
        .as_ref()
        .and_then(|p| p.file_name())
        .and_then(|s| s.to_str())
        .map(str::to_owned)
        .unwrap_or_else(|| format!("empty.{}", id.trim_start_matches('_')));
    let data = tokio::task::spawn_blocking(move || doc.read(&id))
        .await
        .map_err(|_| Status::INTERNAL_SERVER_ERROR)?
        .map_err(|_| Status::CONFLICT)?;
    let disposition = format!(
        "inline; filename*=UTF-8''{}",
        utf8_percent_encode(&name, NON_ALPHANUMERIC)
    );
    Ok(([(header::CONTENT_DISPOSITION, disposition)], data).into_response())
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase")]
struct SaveQuery {
    tab_id: String,
    request: i64,
}

async fn save(
    State(app): Context,
    Query(q): Query<SaveQuery>,
    body: Body,
) -> Result<&'static str, Status> {
    let doc = app.session.get(&q.tab_id).ok_or(Status::NOT_FOUND)?;
    let saved = doc
        .save(q.request, body, app.allow_copy)
        .await
        .map_err(|e| match e.kind() {
            io::ErrorKind::PermissionDenied => Status::FORBIDDEN,
            io::ErrorKind::InvalidData => Status::BAD_REQUEST,
            _ => Status::CONFLICT,
        })?;
    session::send(
        json!({"type":"saved","id":q.tab_id,"request":q.request,"sha256":saved.sha256,"copyPath":saved.copy_path}),
    );
    Ok("ok")
}

// 编辑器主题资源可能带有连续的斜线。先检查每个路径段，再确认实际文件仍在资源目录内。
fn relative(path: &str) -> Result<PathBuf, Status> {
    if path.contains(['\\', ':', '\0']) || path.split('/').any(|s| matches!(s, "." | "..")) {
        return Err(Status::BAD_REQUEST);
    }
    if !matches!(
        path,
        "/index.html" | "/LICENSE.txt" | "/THIRD-PARTY-NOTICES.txt"
    ) && !path.starts_with("/assets/")
        && !path.starts_with("/packages/")
    {
        return Err(Status::NOT_FOUND);
    }
    Ok(path.split('/').filter(|s| !s.is_empty()).collect())
}

async fn resource(State(app): Context, method: Method, uri: Uri) -> Result<Response, Status> {
    if method != Method::GET && method != Method::HEAD {
        return Err(Status::METHOD_NOT_ALLOWED);
    }
    let decoded = percent_decode_str(uri.path())
        .decode_utf8()
        .map_err(|_| Status::BAD_REQUEST)?;
    let path = if decoded == "/" {
        "/index.html"
    } else {
        &decoded
    };
    let rel = relative(path)?;
    let full = fs::canonicalize(app.root.join(&rel))
        .await
        .map_err(|_| Status::NOT_FOUND)?;
    if !full.starts_with(&app.root) || full != app.root.join(&rel) {
        return Err(Status::NOT_FOUND);
    }
    let file = fs::File::open(&full).await.map_err(|_| Status::NOT_FOUND)?;
    let info = file.metadata().await.map_err(|_| Status::NOT_FOUND)?;
    if !info.is_file() {
        return Err(Status::NOT_FOUND);
    }
    let main = path == "/index.html";
    let editor = ["documenteditor", "spreadsheeteditor", "presentationeditor"]
        .iter()
        .any(|v| path.ends_with(&format!("/{v}/main/index.html")));
    let (body, length, cache) = if main || editor {
        let html = fs::read_to_string(&full)
            .await
            .map_err(|_| Status::INTERNAL_SERVER_ERROR)?;
        let chrome = if main { &app.embed } else { &app.frame };
        let html = inject(html, chrome);
        let len = html.len() as u64;
        (Body::from(html), len, "no-store")
    } else {
        let cache = if path.starts_with("/packages/") {
            "public, max-age=31536000"
        } else {
            "no-cache"
        };
        (
            Body::from_stream(ReaderStream::with_capacity(file, 65536)),
            info.len(),
            cache,
        )
    };
    let ext = full
        .extension()
        .and_then(|s| s.to_str())
        .unwrap_or_default()
        .to_ascii_lowercase();
    let mut response = Response::builder()
        .header(header::CONTENT_TYPE, mime(&ext))
        .header(header::CONTENT_LENGTH, length)
        .header(header::CACHE_CONTROL, cache);
    if main {
        response = response.header(header::X_FRAME_OPTIONS, "SAMEORIGIN");
    }
    response
        .body(if method == Method::HEAD {
            Body::empty()
        } else {
            body
        })
        .map_err(|_| Status::INTERNAL_SERVER_ERROR)
}

fn toolbar(observe: bool) -> String {
    let css = include_str!("../resources/logo.css").trim_end();
    let script = include_str!("../resources/toolbar.html")
        .replace("__WARRENQ_LOGO_CSS__", &serde_json::to_string(css).unwrap())
        .replace(
            "__WARRENQ_SCAN_FRAMES__",
            if observe { "hookFrames(doc);" } else { "" },
        );
    format!(r#"<style id="warrenq-office-logo-style">{css}</style>{script}"#)
}

fn inject(mut page: String, chrome: &str) -> String {
    if !page.contains("id=\"warrenq-office-logo-style\"") {
        let pos = page.to_ascii_lowercase().find("</head>").unwrap_or(0);
        page.insert_str(pos, chrome);
    }
    page
}

fn mime(ext: &str) -> &'static str {
    match ext {
        "html" => "text/html; charset=utf-8",
        "js" | "mjs" => "text/javascript; charset=utf-8",
        "css" => "text/css; charset=utf-8",
        "json" | "map" => "application/json; charset=utf-8",
        "wasm" => "application/wasm",
        "svg" => "image/svg+xml",
        "png" => "image/png",
        "txt" => "text/plain; charset=utf-8",
        "zip" => "application/zip",
        "woff2" => "font/woff2",
        "woff" => "font/woff",
        "jpg" | "jpeg" => "image/jpeg",
        "gif" => "image/gif",
        _ => "application/octet-stream",
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn static_paths_stay_in_editor() {
        for path in [
            "/packages/../host/test",
            "/assets/./a",
            "/host/app",
            "/assets/a\\b",
            "/assets/a:b",
            "/file.docx",
        ] {
            assert!(relative(path).is_err());
        }
        assert_eq!(
            relative("/packages//themes/a").unwrap(),
            PathBuf::from("packages/themes/a")
        );
    }

    #[test]
    fn inject_toolbar_once() {
        let script = toolbar(true);
        assert!(!script.contains("__WARRENQ_"));
        let html = inject("<html><head></head></html>".into(), &script);
        assert_eq!(inject(html.clone(), &script), html);
        assert!(html.contains("<style id=\"warrenq-office-logo-style\""));
    }
}
