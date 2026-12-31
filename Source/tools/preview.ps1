#requires -Version 7.3
# 在独立目录装配试用壳。不会修改现有 Office 运行目录或调用方的工程文件。
[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$OfficeRoot,
    [Parameter(Mandatory)][string]$OutputDirectory,
    [ValidateSet("win-x64","linux-x64","linux-arm64","osx-x64","osx-arm64")]
    [string]$TargetRid = [Runtime.InteropServices.RuntimeInformation]::RuntimeIdentifier
)
$ErrorActionPreference='Stop'
$PSNativeCommandUseErrorActionPreference=$true
$source=(Resolve-Path "$PSScriptRoot/..").Path
$office=(Resolve-Path -LiteralPath $OfficeRoot).Path
$out=$ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutputDirectory)
if(Test-Path -LiteralPath $out){throw '请指定全新的试用输出目录。'}
$rid=$TargetRid
if ($rid -notin 'win-x64','linux-x64','linux-arm64','osx-arm64','osx-x64') {throw "当前平台暂未配套：$rid"}
$hostFile=if($rid -eq "win-x64"){"WarrenQ.Office.Host.exe"}else{"WarrenQ.Office.Host"}
if(!(Test-Path "$office/host/$rid/$hostFile")){throw "运行目录缺少本平台服务：$rid"}
node "$source/tools/verify.cjs" $office
$exe=if($rid -eq "win-x64"){'WarrenQ-Office.exe'}else{'WarrenQ-Office'}
Push-Location "$source/preview"
try {
    $bin=Join-Path (Get-Location).Path "bin/Release/net10.0/$rid/publish"
    dotnet publish OfficePreview.csproj -c Release -r $rid --self-contained true -p:RuntimeIdentifier=$rid -p:PublishAot=true -o $bin
    if(!(Test-Path -LiteralPath "$bin/$exe")){throw '未找到当前平台的试用程序。'}
    [IO.Directory]::CreateDirectory("$out/Office/host") | Out-Null
    [IO.Directory]::CreateDirectory("$out/Samples") | Out-Null
    Get-ChildItem -LiteralPath $bin -File | Where-Object {
        $_.Name -eq $exe -or $_.Name -match '[.](dll|so([.][0-9]+)*|dylib)$'
    } | Copy-Item -Destination $out
    Get-ChildItem -LiteralPath $office -Force | Where-Object Name -ne 'host' | ForEach-Object {
        Copy-Item -LiteralPath $_.FullName -Destination "$out/Office" -Recurse
    }
    Copy-Item -LiteralPath "$office/host/$rid" -Destination "$out/Office/host" -Recurse
    Copy-Item -LiteralPath "$source/docs/examples/weekly-review.xlsx" -Destination "$out/Samples"
    Copy-Item -LiteralPath "$source/preview/README.md" -Destination "$out/README.md"
    Copy-Item -LiteralPath "$source/preview/THIRD-PARTY-NOTICES.txt" -Destination $out
    Copy-Item -LiteralPath "$source/LICENSE" -Destination $out
    if(!$IsWindows){
        chmod 755 "$out/$exe" "$out/Office/host/$rid/WarrenQ.Office.Host"
    }
    node "$source/tools/verify.cjs" "$out/Office" $rid "$office-build.json"
    if((Get-FileHash "$office/host/$rid/$hostFile").Hash -ne (Get-FileHash "$out/Office/host/$rid/$hostFile").Hash){
        throw "试用版文档服务校验失败 $rid"
    }
    Write-Output "已装配试用程序 $out/$exe"
} finally {Pop-Location}
