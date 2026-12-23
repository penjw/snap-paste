$ErrorActionPreference = "Stop"
$here = Split-Path -Parent $MyInvocation.MyCommand.Path
Set-Location $here

$csc = "$env:windir\Microsoft.NET\Framework64\v4.0.30319\csc.exe"
if (-not (Test-Path $csc)) { $csc = "$env:windir\Microsoft.NET\Framework\v4.0.30319\csc.exe" }
if (-not (Test-Path $csc)) { throw "找不到 .NET Framework 的 csc.exe 编译器" }

& $csc /nologo /target:winexe /optimize+ /codepage:65001 /out:SnapPaste.exe Program.cs

if (Test-Path "SnapPaste.exe") {
    "编译成功: $here\SnapPaste.exe"
} else {
    throw "编译失败"
}
