# 用系统自带的 .NET Framework 编译器重新生成 exe
# 用法：在本文件夹（键鼠按键显示器）打开 PowerShell，运行  .\源码\build.ps1

$csc  = Join-Path $env:WINDIR "Microsoft.NET\Framework64\v4.0.30319\csc.exe"
$root = Split-Path -Parent $PSCommandPath
$root = Split-Path -Parent $root          # 回到外层目录
if (-not (Test-Path $csc)) { $csc = Join-Path $env:WINDIR "Microsoft.NET\Framework\v4.0.30319\csc.exe" }

$exe = Join-Path $root ([char]0x952E + [char]0x9F20 + [char]0x6309 + [char]0x952E + [char]0x663E + [char]0x793A + [char]0x5668 + '.exe')

& $csc /nologo /target:winexe /optimize+ /platform:anycpu /out:"$exe" /r:System.dll /r:System.Drawing.dll /r:System.Windows.Forms.dll "$root\源码\KeyDisplay.cs"

if ($LASTEXITCODE -eq 0) { Write-Output ("build ok -> " + $exe) } else { Write-Output "build failed" }