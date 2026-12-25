# Rebuild the add-in with the C# compiler that ships with Windows.
# 重新编译插件（只用 Windows 自带的编译器）。
$ErrorActionPreference='Stop'
$gac='C:\Windows\assembly\GAC_MSIL'
$ppt=(Get-ChildItem "$gac\Microsoft.Office.Interop.PowerPoint" -Recurse -Filter *.dll | Select-Object -Last 1).FullName
$off=(Get-ChildItem "$gac\office" -Recurse -Filter office.dll | Select-Object -Last 1).FullName
$wpf='C:\Windows\Microsoft.NET\Framework64\v4.0.30319\WPF'
$icons=Get-ChildItem "$PSScriptRoot\src\icons\*.png" | ForEach-Object { "/resource:$($_.FullName),$($_.Name)" }
& C:\Windows\Microsoft.NET\Framework64\v4.0.30319\csc.exe /nologo /codepage:65001 /target:library /optimize /platform:anycpu "/link:$ppt" "/link:$off" /r:System.Windows.Forms.dll /r:System.Drawing.dll /r:Accessibility.dll /r:System.Xml.dll /r:System.Xaml.dll /r:System.Web.Extensions.dll "/r:$wpf\PresentationCore.dll" "/r:$wpf\WindowsBase.dll" /r:System.IO.Compression.dll /r:System.IO.Compression.FileSystem.dll $icons "/out:$PSScriptRoot\dist\PptSvgEditable.dll" "$PSScriptRoot\src\*.cs"
if($LASTEXITCODE){throw 'Build failed / 编译失败'}
Write-Host 'dist\PptSvgEditable.dll OK'
