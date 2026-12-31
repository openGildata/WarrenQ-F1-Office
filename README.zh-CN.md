# WarrenQ-F1 Office

> 📖 **简体中文** · [English](README.md)

WarrenQ-F1-Office 独立于 [WarrenQ F1](https://github.com/openGildata/WarrenQ-F1) 维护，作为独立程序运行，通过本地服务接口与宿主应用交互。F1 Windows 安装版随附本组件的编译产物。

**在桌面应用里直接编辑 Word、Excel 和 PowerPoint 文件。** WarrenQ-F1 Office 使用 WebView 嵌入 ONLYOFFICE 社区版编辑器，默认由独立的 C# 服务在本机读写文档，也可以使用 Rust 版服务。

[快速体验](#快速体验) · [接入桌面应用](#接入桌面应用) · [项目构建](#项目构建) · [源码与许可](#源码与许可)

| 模块 | 项目入口 | 用途 |
| --- | --- | --- |
| **编辑器组件** | [WarrenQ.Office.Web](Source/vendor/WarrenQ.Office.Web/) · [页面入口](Source/web/src/main.ts) | 在 WebView 中显示文档，处理编辑状态和选区变化 |
| **本地文档服务** | [OfficeHost](Source/host/OfficeHost.csproj) | 在独立进程中提供编辑器资源，读写本地文件 |
| **Rust 文档服务（可选）** | [OfficeHost Rust](Source/host-rust/README.md) | 复用同一套编辑器、通信协议和 Avalonia 示例 |
| **桌面示例** | [OfficePreview](Source/preview/OfficePreview.csproj) | 用 Avalonia 演示打开、编辑、保存和自动重载 |

![在嵌入式编辑器中打开研究简报编校周报，黄色区域可以修改，底部汇总本周进度](Source/docs/images/workspace.png)

## 快速体验

在已配置[编辑器资源](#项目构建)的 Windows x64 环境中，用 Visual Studio 打开 [WarrenQ.Office.sln](WarrenQ.Office.sln)，选择 `Debug | Any CPU`，将 **OfficePreview** 设为启动项目，按 **F5**。

1. **改一个数字。** 在自动打开的[示例周报](Source/docs/examples/weekly-review.xlsx)中，把黄色单元格 **H6** 从 `4` 改成 `5`，按回车。底部 **I16** 的已校总数会从 **155** 变为 **156**。
2. **试试保存。** 按 `Ctrl+S`，看到“已保存到原文件”后重新打开周报，检查刚才的修改。
3. **打开自己的文件。** 点击“打开文档”，或把 DOCX、XLSX、PPTX 文件拖到工具栏。

> **请用副本试用。** 保存会直接覆盖当前文件。其他程序修改或替换文件时，桌面示例会自动重新打开磁盘上的版本，未保存的编辑会丢失。

## 接入桌面应用

在现有窗口中放置 WebView，由应用启动无窗口的 `OfficeHost` 进程。可以从[桌面示例](Source/preview/README.md)的三处代码开始。

1. **启动服务。** 参考 [DocumentServiceClient.cs](Source/preview/DocumentServiceClient.cs)，用 `--stdio` 和 Office 运行目录启动服务，重定向标准输入和输出。
2. **加载编辑器。** 收到 `listening` 事件后，将本次会话的本机地址交给 WebView。收到 `ready` 后发送 `open`。参考 [PreviewWindow.cs](Source/preview/PreviewWindow.cs)。
3. **管理保存。** 应用决定文件权限和保存时机。用 `id` 和 `request` 匹配响应，收到 `saved` 后再向用户确认保存成功。外部文件监听见 [DocumentWatch.cs](Source/preview/DocumentWatch.cs)。

示例窗口一次显示一份文档。接入多标签工作区时，用不同的文档编号区分各页签。预加载、切换只读状态和关闭文档的指令见[本地通信协议](Source/PROTOCOL.md)。

## 项目构建

使用 .NET 10 SDK，在解决方案所在目录编译两个 C# 项目。

```powershell
dotnet build ./WarrenQ.Office.sln -c Debug
```

运行桌面示例还需要编辑器资源。若资源已在本机准备好，可在启动 Visual Studio 前将环境变量 `OfficeAssetsDir` 设为资源目录，再重新生成解决方案。资源查找与复制规则见 [OfficePreview.csproj](Source/preview/OfficePreview.csproj)。

| 开发任务 | 入口 |
| --- | --- |
| 组装编辑器资源和本地服务 | [Source/build.ps1](Source/build.ps1) |
| 发布指定平台的文档服务 | [publish-host.ps1](Source/tools/publish-host.ps1) |
| 构建 Avalonia 桌面示例 | [preview.ps1](Source/tools/preview.ps1) |

已准备好编辑器资源和 Rust 工具链时，可在仓库根目录运行 `pwsh -File ./Source/host-rust/preview.ps1`，用 Rust 服务启动同一个桌面示例。详见 [Rust 快速上手](Source/host-rust/README.md)。

[组件开发指南](Source/README.zh-CN.md)列出了前端、文件读写和进程通信的代码位置，以及脚本中的平台目标。

## 源码与许可

WarrenQ-F1 于 2026-12-22 修改本项目，基于 Ascensio System SIA 的 ONLYOFFICE Docs Community Edition 9.4.0-129。详见[修改与署名](Source/licenses/NOTICE.txt)。

独立服务和桌面示例按 [GNU AGPL 第 3 版](LICENSE) 提供，不提供担保。第三方作品保留各自的许可。请参阅 [ONLYOFFICE 附加条款](Source/licenses/ONLYOFFICE.txt)、[第三方声明](Source/preview/THIRD-PARTY-NOTICES.txt)和[源码索引](Source/licenses/SOURCES.txt)。

## 完整对应源码

授权范围见 [NOTICE](NOTICE)。F1 主项目的 Apache-2.0 许可不替代本项目及所含组件的许可。请在 [Office 发布页](https://github.com/openGildata/WarrenQ-F1-Office/releases) 选择与组件匹配的版本，免费下载完整对应源码附件，解压后阅读 BUILD.md。GitHub 自动生成的快照可能缺少构建输入和上游材料。通过 F1 获取组件的用户，可从[对应的 F1 发行说明](https://github.com/openGildata/WarrenQ-F1/releases)直接进入匹配的源码附件。
