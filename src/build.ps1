$ErrorActionPreference='Stop'
Set-Location -LiteralPath (Split-Path $PSScriptRoot -Parent)
.\app\runtime\python.exe -B -X utf8 src\icon.py
$cc="C:\Windows\Microsoft.NET\Framework64\v4.0.30319\csc.exe"
& $cc /nologo /codepage:65001 /target:winexe /platform:x64 /win32icon:app\smart.ico /out:SmartMath.exe /reference:System.Windows.Forms.dll src\Launch.cs
if ($LASTEXITCODE -ne 0) {throw "Build failed"}
Get-Item SmartMath.exe | Format-List Name,Length
& $cc /nologo /codepage:65001 /target:library /platform:x64 /reference:Microsoft.CSharp.dll /reference:System.Windows.Forms.dll /out:SmartMath.Word.dll src\WordTab.cs
if ($LASTEXITCODE -ne 0) {throw "Build failed"}
& $cc /nologo /codepage:65001 /target:winexe /platform:x64 /win32icon:app\smart.ico /out:TabWord.exe /reference:System.Windows.Forms.dll src\TabSetup.cs
if ($LASTEXITCODE -ne 0) {throw "Build failed"}
