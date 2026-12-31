// SPDX-License-Identifier: AGPL-3.0-only
mod document;
mod session;
mod web;

use session::Session;
use std::{
    env,
    io::{self, BufRead},
    path::PathBuf,
    process::ExitCode,
    sync::Arc,
};
use tokio::{net::TcpListener, sync::oneshot};

#[tokio::main]
async fn main() -> ExitCode {
    match run().await {
        Ok(()) => ExitCode::SUCCESS,
        Err(_) => {
            eprintln!("文档服务启动或通信失败，请检查运行目录和本机回环网络。");
            ExitCode::FAILURE
        }
    }
}

async fn run() -> io::Result<()> {
    let args: Vec<_> = env::args_os().skip(1).collect();
    let (root, sample, allow_copy) = match args.as_slice() {
        [cmd, root] if cmd == "--stdio" => (root, None, false),
        [cmd, root, flag] if cmd == "--stdio" && flag == "--xlsx-copy" => (root, None, true),
        [cmd, root, file] if cmd == "--sample" => (root, Some(std::path::absolute(file)?), false),
        _ => {
            eprintln!(
                "用法：warrenq-office-host --stdio <Office 目录> [--xlsx-copy] 或 --sample <Office 目录> <文档副本>"
            );
            std::process::exit(2);
        }
    };
    let root = PathBuf::from(root).canonicalize()?;
    for name in [
        "index.html",
        "LICENSE.txt",
        "THIRD-PARTY-NOTICES.txt",
        "packages/onlyoffice/9.4.0-ce/x2t/x2t.js",
        "packages/onlyoffice/9.4.0-ce/x2t/x2t.wasm",
    ] {
        let meta = root.join(name).metadata()?;
        if !meta.is_file() || meta.len() == 0 {
            return Err(io::Error::other("缺少编辑器资源"));
        }
    }
    let listener = TcpListener::bind(("127.0.0.1", 0)).await?;
    let addr = listener.local_addr()?.to_string();
    let mut random = [0u8; 32];
    getrandom::fill(&mut random).map_err(|_| io::Error::other("生成会话标识失败"))?;
    let key: String = random.iter().map(|v| format!("{v:02X}")).collect();
    let session = Arc::new(Session::new());
    let app = web::router(session.clone(), root, addr.clone(), key.clone(), allow_copy);
    let url = format!("http://{addr}/#{key}");
    let demo = sample.is_some();
    if let Some(path) = sample {
        session.open_sample(path)?;
        println!("{url}");
    } else {
        session::send(serde_json::json!({"type":"listening","version":1,"url":url,"request":0}));
    }
    // 用独立线程等待父进程输入，标准输入关闭时撤销全部写入授权。
    let (tx, rx) = oneshot::channel();
    std::thread::spawn(move || {
        let mut context = session::Client::default();
        for line in io::stdin().lock().lines().map_while(Result::ok) {
            if demo {
                if line.is_empty() {
                    break;
                }
            } else if !context.process(&session, &line) {
                break;
            }
        }
        session.shutdown();
        let _ = tx.send(());
    });
    tokio::select! {
        result=axum::serve(listener,app).into_future()=>result,
        _=rx=>Ok(())
    }
}
