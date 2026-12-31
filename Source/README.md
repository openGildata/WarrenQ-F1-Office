# WarrenQ-F1 Office component guide

[简体中文](README.zh-CN.md) · English

[OfficePreview](preview/OfficePreview.csproj) hosts a WebView in Avalonia. [OfficeHost](host/OfficeHost.csproj) handles files in a separate process. They exchange JSON messages over standard input and output. The editor page talks to the service locally.

## Find the implementation

| Task | Source files |
| --- | --- |
| Create the window, open a file and handle save requests | [PreviewWindow.cs](preview/PreviewWindow.cs) |
| Start the service, send commands and receive events | [DocumentServiceClient.cs](preview/DocumentServiceClient.cs) |
| Detect file changes and decide when to reload | [DocumentWatch.cs](preview/DocumentWatch.cs) · [PreviewWindow.cs](preview/PreviewWindow.cs) |
| Manage document sessions and file access | [Session.cs](host/src/Session.cs) · [LocalDocument.cs](host/src/LocalDocument.cs) |
| Serve local pages and editor assets | [OnlyOfficeLocalWebHost.cs](host/src/OnlyOfficeLocalWebHost.cs) · [OnlyOfficeSdkAssetProxy.cs](host/src/OnlyOfficeSdkAssetProxy.cs) |
| Initialize the editor and read selections | [main.ts](web/src/main.ts) · [selection.js](web/src/selection.js) |
| Manage editor instances and document operations | [WarrenQ.Office.Web](vendor/WarrenQ.Office.Web/index.ts) · [Editor manager](vendor/WarrenQ.Office.Web/core/onlyoffice-manager.ts) |

## Trace a save

1. Open the [sample workbook](docs/examples/weekly-review.xlsx) in the [desktop example](preview/README.md), edit a cell and click “保存原文件” (Save original).
2. Follow `Save()` and `Send()` in `PreviewWindow.cs`. The window sends a `save` command with a document ID and request number.
3. Inspect `SaveAsync()` in `LocalDocument.cs`. The service checks write authorization and the original file before saving. It reports `saved` after the write completes.
4. The window matches the document ID and request number, then displays “已保存到原文件” (Saved to the original file). External edits trigger a reload that discards unsaved changes.

See the [local protocol](PROTOCOL.md) for commands, events and failure handling. The C# message types are in [Protocol.cs](host/src/Protocol.cs).

## Build entry points

[global.json](global.json) controls .NET 10 SDK selection. [web/package.json](web/package.json) and [package-lock.json](web/package-lock.json) describe the front-end dependencies. [build.ps1](build.ps1) assembles the editor assets and local service.

The `RuntimeIdentifiers` parameter in [publish-host.ps1](tools/publish-host.ps1) and `TargetRid` in [preview.ps1](tools/preview.ps1) accept the following targets.

| Platform | Runtime identifiers |
| --- | --- |
| Windows | `win-x64` |
| Linux | `linux-x64`, `linux-arm64` |
| macOS | `osx-x64`, `osx-arm64` |

Build the macOS C# hosts with Native AOT on a Mac with Xcode Command Line Tools and the .NET 10 SDK. Run `./tools/publish-host.ps1 -OfficeRoot ../out/Office -RuntimeIdentifiers osx-x64,osx-arm64` from `Source`. The desktop preview ships only the host for its target platform.

The build writes a verification manifest alongside the runtime directory, for example `out/Office-build.json`. Keep it with the build records. To verify a copy, run `node tools/verify.cjs <OfficeDirectory> <RID> <ManifestPath>`.

## License and credits

Open the About panel on the left and expand “许可、修改记录及源码信息” below the original publisher details to read the local notices, licenses and source information. The runtime keeps the original ONLYOFFICE terms in `LICENSE.txt` and combines the modification history, source information and notices in `THIRD-PARTY-NOTICES.txt`. See [about.ts](web/src/about.ts) and [notices.cjs](tools/notices.cjs).

The trial names the matching archive and explains how to request it. When publishing, pass its public HTTPS URL to `build.ps1 -SourceUrl` and rebuild.

[GNU AGPL version 3](LICENSE) · [ONLYOFFICE additional terms](licenses/ONLYOFFICE.txt) · [Credits and modifications](licenses/NOTICE.txt) · [Source index](licenses/SOURCES.txt) · [Desktop third-party notices](preview/THIRD-PARTY-NOTICES.txt)
