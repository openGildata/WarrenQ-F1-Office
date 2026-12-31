# OfficeHost · Rust

这是 [C# OfficeHost](../host/OfficeHost.csproj) 的另一种实现，使用相同的[本地文档服务协议](../PROTOCOL.md)。窗口、WebView 和外部文件监听仍由 [Avalonia 示例](../preview/)负责。默认解决方案和发布脚本继续使用 C#，无需安装 Rust。

## 运行桌面示例

准备 Rust stable（支持 2024 版）、本机链接器、PowerShell 7.3 以上版本、.NET 10 SDK 和桌面示例使用的系统 WebView。Windows 使用 MSVC 工具链。以下命令均在仓库根目录运行。

```powershell
pwsh -File ./Source/host-rust/preview.ps1
```

脚本按顺序查找 `-OfficeAssetsDir` 参数、同名环境变量、`out/Office`、默认桌面示例的 Debug 资源和本机编辑器缓存。已有资源时可以直接指定目录。

```powershell
pwsh -File ./Source/host-rust/preview.ps1 -OfficeAssetsDir ./out/Office
```

如果尚未准备资源，请先按[项目构建说明](../../README.md#项目构建)组装编辑器。资源目录需要包含 `index.html`、`assets/`、`packages/`、`LICENSE.txt` 和 `THIRD-PARTY-NOTICES.txt`。

脚本在 `Source/host-rust/target/desktop/` 单独构建 Avalonia 示例，将该副本的服务入口换成 Rust 可执行文件。加上 `-BuildOnly` 可只编译。此脚本用于本机调试，目标平台为 Windows x64、Linux x64/ARM64 和 macOS x64/ARM64。

用周报副本试试把 **H6** 从 `4` 改到 `5`，回车后 **I16** 应为 `156`。**保存会覆盖当前文件。** 外部更新会触发示例重新打开文件，未保存的修改将丢失。

## 单独构建服务

只构建服务需要 Rust 和本机链接器。Cargo 按 `Cargo.lock` 获取依赖。运行服务时另需本地编辑器资源。

```sh
cd Source/host-rust
cargo test --locked
cargo build --release --locked
cargo run --release --locked -- --sample ../../out/Office ../docs/examples/weekly-review.xlsx
```

用浏览器在本机打开终端输出的完整地址，即可只读查看示例。地址含临时会话凭据，请勿分享或记录。回到终端按空行退出。

## 接入自己的应用

启动 `target/release/warrenq-office-host`（Windows 加 `.exe`），传入 `--stdio` 和 Office 资源目录，重定向标准输入输出。可选 `--xlsx-copy` 允许旧 XLS 回退为 XLSX 时另存副本。在 `listening` 事件中取得地址，交给 WebView，随后按[协议](../PROTOCOL.md)收发逐行 JSON。

- [session.rs](src/session.rs) 处理用户、预加载、打开、读写切换、提交和关闭。应用负责文件权限、外部监听和重开。
- [web.rs](src/web.rs) 仅在本机回环端口提供编辑器资源和文档接口。网页通过临时编号访问文档。
- [document.rs](src/document.rs) 以共享方式读取文件。保存需要递增的正整数请求号和一次性授权。服务在目标目录写入临时文件，检查格式和原件摘要后再替换。收到 `saved` 才表示落盘成功。

本实现按 [GNU AGPL 第 3 版](../LICENSE) 提供。编辑器和第三方依赖保留各自许可。此目录为可选源码，现有 C# 发布脚本不打包 Rust 服务。
