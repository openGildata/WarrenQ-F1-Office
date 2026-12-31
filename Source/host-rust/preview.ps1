#requires -Version 7.3
# 在独立的调试输出目录使用 Rust 服务，不覆盖默认的 C# 运行目录。
[CmdletBinding()]
param([string]$OfficeAssetsDir = $env:OfficeAssetsDir, [switch]$BuildOnly)

$ErrorActionPreference = 'Stop'
$PSNativeCommandUseErrorActionPreference = $true
$source = Split-Path -Parent $PSScriptRoot
$target = Join-Path $PSScriptRoot 'target'
$rid = [Runtime.InteropServices.RuntimeInformation]::RuntimeIdentifier
if ($rid -notin 'win-x64','linux-x64','linux-arm64','osx-x64','osx-arm64') {
    throw "桌面示例暂未配套当前平台 $rid"
}
$ext = if ($IsWindows) { '.exe' } else { '' }
if (!$OfficeAssetsDir) {
    $cache = Join-Path ([Environment]::GetFolderPath('LocalApplicationData')) 'WarrenQ-Office/Editor/9.4.0-129.20261222'
    foreach ($dir in "$source/../out/Office", "$source/preview/bin/Debug/net10.0/Office", $cache) {
        if (Test-Path -LiteralPath "$dir/index.html" -PathType Leaf) {
            $OfficeAssetsDir = $dir
            break
        }
    }
    if (!$OfficeAssetsDir) { throw '未找到编辑器资源。请先运行 Source/build.ps1 或指定 -OfficeAssetsDir。' }
}
$OfficeAssetsDir = [IO.Path]::GetFullPath($OfficeAssetsDir, (Get-Location).Path)
foreach ($file in 'index.html','LICENSE.txt','THIRD-PARTY-NOTICES.txt','packages/onlyoffice/9.4.0-ce/x2t/x2t.js','packages/onlyoffice/9.4.0-ce/x2t/x2t.wasm') {
    if (!(Test-Path -LiteralPath "$OfficeAssetsDir/$file" -PathType Leaf)) {
        throw "请用 -OfficeAssetsDir 指定完整的 Office 资源目录，当前缺少 $file"
    }
}

Push-Location $PSScriptRoot
try {
    cargo build --release --locked --target-dir $target
    dotnet build "$source/preview/OfficePreview.csproj" -c Debug --artifacts-path "$target/desktop" "-p:OfficeAssetsDir=$OfficeAssetsDir"
    $preview = "$target/desktop/bin/OfficePreview/debug"
    $program = "$preview/WarrenQ-Office$ext"
    $service = "$preview/Office/host/$rid/WarrenQ.Office.Host$ext"
    if (!(Test-Path -LiteralPath $program) -or !(Test-Path -LiteralPath $service)) {
        throw '未找到当前平台的桌面示例或服务入口。'
    }
    Copy-Item -LiteralPath "$target/release/warrenq-office-host$ext" -Destination $service -Force
    if (!$IsWindows) { chmod 755 $service }
    if (!$BuildOnly) { & $program }
} finally {
    Pop-Location
}
