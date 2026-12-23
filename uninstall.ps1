# 卸载 PPT SVG Editable，只删除 install.ps1 创建的内容。
if(Get-Process POWERPNT -ErrorAction SilentlyContinue | Where-Object { -not $_.HasExited }){ Write-Host 'Save your work, close PowerPoint, then run this again. / 请先保存并关闭 PowerPoint，再重新运行。' -ForegroundColor Yellow; exit 1 }
foreach($v in [Microsoft.Win32.RegistryView]::Registry64,[Microsoft.Win32.RegistryView]::Registry32){
$u=[Microsoft.Win32.RegistryKey]::OpenBaseKey('CurrentUser',$v)
foreach($p in 'Software\Classes\PptSvgEditable.Connect','Software\Classes\CLSID\{3F6E2A54-9C1D-4B7E-8A35-D20C7B91E64F}','Software\Microsoft\Office\PowerPoint\Addins\PptSvgEditable.Connect'){ $u.DeleteSubKeyTree($p,$false) }
$u.Close()
}
$root="$env:LOCALAPPDATA\PptSvgEditable"
if(Test-Path $root){
  Get-ChildItem $root | Where-Object { $_.Name -match '^\d{14}$' } | Remove-Item -Recurse -Force -ErrorAction SilentlyContinue
  if(-not (Get-ChildItem $root)){ Remove-Item $root }
}
Write-Host 'Uninstalled. / 已卸载。'
