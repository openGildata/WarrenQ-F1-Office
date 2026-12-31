#requires -Version 7.3
# 独立组件的宿主构建。与 F1 的安装包、差分和正式签名流程分开。
[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$OfficeRoot,
    [ValidateSet('win-x64','linux-x64','linux-arm64','osx-x64','osx-arm64')]
    [string[]]$RuntimeIdentifiers = @([Runtime.InteropServices.RuntimeInformation]::RuntimeIdentifier)
)
$ErrorActionPreference='Stop'
$PSNativeCommandUseErrorActionPreference=$true
if (!$IsMacOS -and ($RuntimeIdentifiers -like 'osx-*')) {
    throw 'macOS 文档服务使用 Native AOT，请在 Mac 上编译 osx-x64 和 osx-arm64。'
}
$root=(Resolve-Path -LiteralPath $OfficeRoot).Path
if(!(Test-Path "$root/index.html") -or !(Test-Path "$root/LICENSE.txt") -or !(Test-Path "$root/THIRD-PARTY-NOTICES.txt")){throw '请指定组装后的新 Office 目录。'}
$source=(Resolve-Path -LiteralPath "$PSScriptRoot/..").Path
$temp=Join-Path ([IO.Path]::GetTempPath()) ('wq-office-host-'+[guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $temp | Out-Null
Push-Location -LiteralPath $source
try{
    foreach($rid in $RuntimeIdentifiers){
        $out=Join-Path $root "host/$rid"
        if(Test-Path -LiteralPath $out){throw "输出已存在，请使用新目录 $rid"}
        $bin=Join-Path $temp $rid
        $options=@('-c','Release','--self-contained','true','-r',$rid,"-p:RuntimeIdentifier=$rid",'-p:PublishAot=true','-p:PublishTrimmed=true','-o',$bin,'--nologo')
        if($rid.StartsWith('osx-')){$options+='-p:IlcDehydrate=false'}
        if($rid.StartsWith('linux-')){$options+='-p:GLibcVersion=2.28'}
        dotnet publish host/OfficeHost.csproj @options
        $name=if($rid.StartsWith('win-')){'WarrenQ.Office.Host.exe'}else{'WarrenQ.Office.Host'}
        $required=@(Get-ChildItem -LiteralPath $bin -File | Where-Object { $_.Name -ne $name -and $_.Extension -notin '.pdb','.dbg' })
        if($required.Count){throw "出现未纳入交付的文件 $($required.Name -join ', ')"}
        New-Item -ItemType Directory -Path $out | Out-Null
        Copy-Item -LiteralPath "$bin/$name" -Destination "$out/$name"
        if(!$IsWindows){chmod 755 "$out/$name"}
        if((Get-FileHash -LiteralPath "$bin/$name").Hash -ne (Get-FileHash -LiteralPath "$out/$name").Hash){
            throw "文档服务复制校验失败 $rid"
        }
    }
}finally{
    Pop-Location
    if((Resolve-Path $temp).Path -eq $temp -and (Split-Path $temp -Leaf) -match '^wq-office-host-[a-f0-9]{32}$'){
        Remove-Item -LiteralPath $temp -Recurse -Force
    }
}
