
# WarrenQ-F1-Office

> 📖 [简体中文](README.zh-CN.md) · **English**

WarrenQ-F1-Office is maintained independently from [WarrenQ F1](https://github.com/openGildata/WarrenQ-F1). The component runs as a separate program and communicates with host applications through local service interfaces. The F1 Windows installer bundles the compiled Office component.

**Edit Word, Excel and PowerPoint files inside your desktop app.** WarrenQ-F1 Office embeds the ONLYOFFICE Community Edition editor in a WebView. A separate service reads and writes documents locally. C# is the default and Rust is also available.

[Quick start](#quick-start) · [Desktop integration](#desktop-integration) · [Build the projects](#build-the-projects) · [Source and license](#source-and-license)

| Module | Entry points | What it does |
| --- | --- | --- |
| **Editor** | [WarrenQ.Office.Web](Source/vendor/WarrenQ.Office.Web/) · [Page](Source/web/src/main.ts) | Displays documents in a WebView and tracks edits and selections |
| **Local service** | [OfficeHost](Source/host/OfficeHost.csproj) | Serves editor assets and handles file access in a separate process |
| **Rust service (optional)** | [OfficeHost Rust](Source/host-rust/README.md) | Uses the same editor, protocol and Avalonia example |
| **Desktop example** | [OfficePreview](Source/preview/OfficePreview.csproj) | Demonstrates opening, saving and reloading files with Avalonia |

![Weekly editorial review in the embedded spreadsheet editor, with yellow input cells and a totals row](Source/docs/images/workspace.png)

## Quick start

On Windows x64 with the [editor assets configured](#build-the-projects), open [WarrenQ.Office.sln](WarrenQ.Office.sln) in Visual Studio. Select `Debug | Any CPU`, set **OfficePreview** as the startup project and press **F5**.

1. **Edit one number.** In the [sample workbook](Source/docs/examples/weekly-review.xlsx), change the yellow cell **H6** from `4` to `5` and press Enter. The total in **I16** should rise from **155** to **156**.
2. **Save and reopen.** Press `Ctrl+S` and wait for “已保存到原文件” (Saved to the original file). Open the workbook again to check the change.
3. **Try your own file.** Click “打开文档” (Open document) or drag a DOCX, XLSX or PPTX file onto the toolbar.

> **Work on copies.** Saving overwrites the current file. If another program edits or replaces it, the example reloads the disk version and discards unsaved changes.

## Desktop integration

Use a WebView in your existing window and start the local service in the background. The [desktop example](Source/preview/README.md) shows how the two parts work together.

1. **Start the service.** Pass `--stdio` and the Office runtime directory to the executable. Redirect standard input and output as shown in [DocumentServiceClient.cs](Source/preview/DocumentServiceClient.cs).
2. **Load the editor.** Navigate the WebView to the local session URL in the `listening` event. Send `open` when the editor reports `ready`. See [PreviewWindow.cs](Source/preview/PreviewWindow.cs).
3. **Confirm saves.** Your app controls access and decides when to save. Match responses by `id` and `request`. Wait for `saved` before reporting success. See [DocumentWatch.cs](Source/preview/DocumentWatch.cs) for file monitoring.

The example displays one document at a time. Use separate document IDs for individual tabs in a workspace. The [local protocol](Source/PROTOCOL.md) covers preloading, read-only mode and closing documents.

## Build the projects

Use the .NET 10 SDK to compile both C# projects from the solution directory.

```powershell
dotnet build ./WarrenQ.Office.sln -c Debug
```

Running the desktop example also requires editor assets. If you have them locally, set the `OfficeAssetsDir` environment variable to the asset directory before launching Visual Studio, then rebuild the solution. [OfficePreview.csproj](Source/preview/OfficePreview.csproj) defines how the build locates and copies the assets.

| Task | Entry point |
| --- | --- |
| Assemble the editor assets and local service | [Source/build.ps1](Source/build.ps1) |
| Publish the service for a target platform | [publish-host.ps1](Source/tools/publish-host.ps1) |
| Build the Avalonia desktop example | [preview.ps1](Source/tools/preview.ps1) |

With the editor assets and Rust toolchain installed, run `pwsh -File ./Source/host-rust/preview.ps1` from the project root to use the Rust service with the same desktop example. See the [Rust guide](Source/host-rust/README.md).

The [component guide](Source/README.md) maps the editor, file access and process communication code to their source files and lists the platform targets in the scripts.

## Source and license

Modified by WarrenQ-F1 on 2026-12-22, based on ONLYOFFICE Docs Community Edition 9.4.0-129 by Ascensio System SIA. See the [modification notices and credits](Source/licenses/NOTICE.txt).

The local service and desktop example are available under [GNU AGPL version 3](LICENSE) without warranty. Third-party works retain their respective licenses. See the [ONLYOFFICE additional terms](Source/licenses/ONLYOFFICE.txt), [third-party notices](Source/preview/THIRD-PARTY-NOTICES.txt) and [source index](Source/licenses/SOURCES.txt).

ONLYOFFICE is a trademark of Ascensio System SIA. WarrenQ-F1 maintains this project independently, without endorsement from Ascensio System SIA.

## Corresponding source

See [NOTICE](NOTICE) for the licensing scope. The F1 Apache license does not replace the terms applicable here. Select the [Office release](https://github.com/openGildata/WarrenQ-F1-Office/releases) matching your installed component and download its complete corresponding source archive free of charge. Follow BUILD.md inside the archive. The automatic GitHub snapshot may omit build inputs and upstream materials. F1 users can find the exact archive link in their [F1 release notes](https://github.com/openGildata/WarrenQ-F1/releases).
