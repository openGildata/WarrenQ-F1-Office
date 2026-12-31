#requires -Version 7.3
[CmdletBinding()]
param(
    [string]$OutputDirectory = "$PSScriptRoot/../out/Office",
    [string]$ArchiveDirectory,
    [string[]]$HostRids = @([Runtime.InteropServices.RuntimeInformation]::RuntimeIdentifier),
    [string]$SourceArchive,
    [string]$SourceUrl,
    [switch]$OfflineInputs
)
$ErrorActionPreference = 'Stop'
$PSNativeCommandUseErrorActionPreference = $true
$dest = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutputDirectory)
if ((Test-Path -LiteralPath $dest) -or (Test-Path -LiteralPath "$dest-source.zip") -or (Test-Path -LiteralPath "$dest-build.json")) { throw '请指定一个尚不存在的输出目录。' }

# 完整附件已带转换器。仓库副本只需从外部 ZIP 中提取这一个文件。
$packageName = 'WarrenQ-Office-9.4.0-129.20261222-source.zip'
$bundled = "$PSScriptRoot/../Inputs/x2t.zip"
if (!$ArchiveDirectory) {
    $ArchiveDirectory = if (Test-Path -LiteralPath $bundled) { Split-Path $bundled } else { "$PSScriptRoot/../out/Inputs" }
}
$ArchiveDirectory = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($ArchiveDirectory)
if (!$SourceArchive) { $SourceArchive = "$PSScriptRoot/../../$packageName" }

function Get-OfficeArchive([string]$File, [string]$Sha256, [string]$Url) {
    $archive = Join-Path $ArchiveDirectory $File
    if (Test-Path -LiteralPath $archive) {
        if ((Get-FileHash -LiteralPath $archive).Hash -ne $Sha256) { throw "归档校验失败 $File" }
        return $archive
    }

    [IO.Directory]::CreateDirectory($ArchiveDirectory) | Out-Null
    $part = "$archive.$([guid]::NewGuid().ToString('N')).partial"
    try {
        if ($Url) {
            if ($OfflineInputs) { throw "本地缺少 $File" }
            Write-Host "下载 $File"
            Invoke-WebRequest -Uri $Url -OutFile $part -MaximumRetryCount 2
        } elseif (Test-Path -LiteralPath $bundled -PathType Leaf) {
            Copy-Item -LiteralPath $bundled -Destination $part
        } else {
            if (!(Test-Path -LiteralPath $SourceArchive -PathType Leaf)) {
                throw "缺少转换器。请将 $packageName 放到项目文件夹旁，或用 -SourceArchive 指定附件路径。"
            }
            $zip = [IO.Compression.ZipFile]::OpenRead((Resolve-Path -LiteralPath $SourceArchive).Path)
            try {
                $entry = $zip.GetEntry('Inputs/x2t.zip')
                if (!$entry) { throw "请使用包含 Inputs/x2t.zip 的配套源码附件 $packageName" }
                [IO.Compression.ZipFileExtensions]::ExtractToFile($entry, $part, $false)
            } finally { $zip.Dispose() }
        }
        if ((Get-FileHash -LiteralPath $part).Hash -ne $Sha256) { throw "输入版本不匹配 $File" }
        [IO.File]::Move($part, $archive, $false)
    } finally {
        if ([IO.File]::Exists($part)) { [IO.File]::Delete($part) }
    }
    return $archive
}

$x2t = Get-OfficeArchive 'x2t.zip' 'bacdc51ecf52e70bc3d8c51e037a6776b7c39c0afe0736e63cda139fbad9ffe6'
$ce = Get-OfficeArchive 'community.deb' '0860e68c4fecf429b4e13602a4a5ec6945e6ec9f0e9af9867ef0171845aa07df' `
    'https://github.com/ONLYOFFICE/DocumentServer/releases/download/v9.4.0/onlyoffice-documentserver_amd64.deb'
$fonts = Get-OfficeArchive 'liberation2.deb' '35ffaa54f117e633e89a5da89af235a073b34dbe582726fbf6989568f7fd9bda' `
    'https://deb.debian.org/debian/pool/main/f/fonts-liberation2/fonts-liberation2_2.1.5-1_all.deb'
[IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($dest)) | Out-Null
$work = Join-Path ([IO.Path]::GetTempPath()) ("wq-ce-" + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $work | Out-Null
Push-Location -LiteralPath $work
try {
    New-Item -ItemType Directory -Path lib,sdk/x2t,sdk/core-fonts/liberation | Out-Null
    tar.exe -xf $fonts -C lib data.tar.xz
    tar.exe -xf lib/data.tar.xz -C lib
    Copy-Item lib/usr/share/fonts/truetype/liberation2/*.ttf sdk/core-fonts/liberation
    tar.exe -xf $x2t -C sdk/x2t x2t.js x2t.wasm
    tar.exe -xf $ce data.tar.xz
    $base = './var/www/onlyoffice/documentserver'
    tar.exe -xf data.tar.xz -C sdk --strip-components 5 --exclude '*/resources/help/*' --exclude '*/mobile/*' --exclude '*/apps/pdfeditor/*' --exclude '*/apps/visioeditor/*' --exclude '*/apps/api/wopi/*' "$base/sdkjs" "$base/web-apps" "$base/core-fonts/crosextra" "$base/core-fonts/droid" "$base/dictionaries/en_US" "$base/LICENSE.txt"
    npm.cmd ci --prefix "$PSScriptRoot/web" --ignore-scripts --no-fund --no-audit --prefer-offline
    & "$PSScriptRoot/web/node_modules/.bin/tsc.cmd" --noEmit -p "$PSScriptRoot/web/tsconfig.json"
    node "$PSScriptRoot/tools/build.cjs"
    node "$PSScriptRoot/tools/assets.cjs"
    & "$PSScriptRoot/tools/font-previews.ps1"
    node "$PSScriptRoot/tools/package.cjs" $dest $SourceUrl
    & "$PSScriptRoot/tools/publish-host.ps1" -OfficeRoot $dest -RuntimeIdentifiers $HostRids
    node "$PSScriptRoot/tools/verify.cjs" $dest ($HostRids -join ',')
} finally {
    Pop-Location
    if ((Resolve-Path -LiteralPath $work).Path -eq $work -and (Split-Path $work -Leaf) -match '^wq-ce-[a-f0-9]{32}$') {
        Remove-Item -LiteralPath $work -Recurse -Force
    }
}
