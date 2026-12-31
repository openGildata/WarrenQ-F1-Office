# WarrenQ-F1 Office 组件开发指南

简体中文 · [English](README.md)

[OfficePreview](preview/OfficePreview.csproj) 用 Avalonia 承载 WebView，[OfficeHost](host/OfficeHost.csproj) 在独立进程中处理文件。两者通过标准输入输出交换 JSON 消息。编辑器页面与服务在本机通信。

## 按功能查找源码

| 要查看的功能 | 源文件 |
| --- | --- |
| 创建窗口、打开文档、响应保存操作 | [PreviewWindow.cs](preview/PreviewWindow.cs) |
| 启动服务进程、发送命令、接收事件 | [DocumentServiceClient.cs](preview/DocumentServiceClient.cs) |
| 检查文件变化并决定何时重开 | [DocumentWatch.cs](preview/DocumentWatch.cs) · [PreviewWindow.cs](preview/PreviewWindow.cs) |
| 处理文档会话和文件读写 | [Session.cs](host/src/Session.cs) · [LocalDocument.cs](host/src/LocalDocument.cs) |
| 提供本地页面和编辑器资源 | [OnlyOfficeLocalWebHost.cs](host/src/OnlyOfficeLocalWebHost.cs) · [OnlyOfficeSdkAssetProxy.cs](host/src/OnlyOfficeSdkAssetProxy.cs) |
| 初始化编辑器、读取选区 | [main.ts](web/src/main.ts) · [selection.js](web/src/selection.js) |
| 管理编辑器实例和文档操作 | [WarrenQ.Office.Web](vendor/WarrenQ.Office.Web/index.ts) · [编辑器管理器](vendor/WarrenQ.Office.Web/core/onlyoffice-manager.ts) |

## 跟踪一次保存

1. 在[桌面示例](preview/README.md)中打开[示例周报](docs/examples/weekly-review.xlsx)，修改单元格并点击“保存原文件”。
2. 在 `PreviewWindow.cs` 中查看 `Save()` 和 `Send()`。窗口发送 `save` 命令，附带文档编号和请求号。
3. 在 `LocalDocument.cs` 中查看 `SaveAsync()`。服务检查写入授权和原文件状态，完成写入后返回 `saved`。
4. 窗口匹配文档编号和请求号，显示“已保存到原文件”。外部程序修改文件时，示例会重新加载，未保存的修改会丢失。

命令、事件与失败处理见[本地通信协议](PROTOCOL.md)。C# 消息类型见 [Protocol.cs](host/src/Protocol.cs)。

## 构建入口

[global.json](global.json) 指定 .NET 10 SDK 的版本选择规则。[web/package.json](web/package.json) 和 [package-lock.json](web/package-lock.json) 记录前端依赖。[build.ps1](build.ps1) 负责组装编辑器资源和本地服务。

[publish-host.ps1](tools/publish-host.ps1) 的 `RuntimeIdentifiers` 和 [preview.ps1](tools/preview.ps1) 的 `TargetRid` 接受以下构建目标。

| 平台 | 目标标识 |
| --- | --- |
| Windows | `win-x64` |
| Linux | `linux-x64`、`linux-arm64` |
| macOS | `osx-x64`、`osx-arm64` |

macOS 的 C# 服务使用 Native AOT，需在安装了 Xcode 命令行工具和 .NET 10 SDK 的 Mac 上运行 `./tools/publish-host.ps1 -OfficeRoot ../out/Office -RuntimeIdentifiers osx-x64,osx-arm64`。组装桌面示例时只带目标平台的服务目录。

打包时在运行目录旁生成构建校验清单，例如 `out/Office-build.json`。该文件不随程序分发。复核其他目录时可执行 `node tools/verify.cjs <Office目录> <平台标识> <构建清单路径>`。

## 许可与署名

点击编辑器左侧的“关于”图标，在原厂信息下展开“许可、修改记录及源码信息”，即可查看随程序提供的声明和许可文本。运行目录的 `LICENSE.txt` 保留原厂许可全文，`THIRD-PARTY-NOTICES.txt` 汇总修改记录、源码获取说明与第三方声明。原始材料在 [licenses](licenses/) 中。实现见 [about.ts](web/src/about.ts) 和 [notices.cjs](tools/notices.cjs)。

当前试用版说明列出配套源码包名与索取方式。对外发布时，将同版源码包的公开 HTTPS 下载地址传给 `build.ps1 -SourceUrl` 并重新组装。

[GNU AGPL 第 3 版](LICENSE) · [ONLYOFFICE 附加条款](licenses/ONLYOFFICE.txt) · [修改与署名](licenses/NOTICE.txt) · [源码索引](licenses/SOURCES.txt) · [桌面示例第三方声明](preview/THIRD-PARTY-NOTICES.txt)
