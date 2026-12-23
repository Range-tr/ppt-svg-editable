# 卸载 PPT SVG Editable，只删除 install.ps1 创建的内容。/ Removes only what install.ps1 created.
param([switch]$Ask) # used by Uninstall.cmd / 供 Uninstall.cmd 使用
while(Get-Process POWERPNT -ErrorAction SilentlyContinue | Where-Object { -not $_.HasExited }){
  if(-not $Ask){ Write-Host 'Save your work, close PowerPoint, then run this again. / 请先保存并关闭 PowerPoint，再重新运行。' -ForegroundColor Yellow; exit 1 }
  Write-Host 'PowerPoint is open. Save your work and close it. / PowerPoint 正在运行，请先保存并关闭。' -ForegroundColor Yellow
  [void](Read-Host 'Then press Enter / 关闭后按回车继续')
}
$admin=([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
$addin='Software\Microsoft\Office\PowerPoint\Addins\PptSvgEditable.Connect'
foreach($hive in 'CurrentUser','LocalMachine'){
  if($hive -eq 'LocalMachine'){
    if(-not (Test-Path "HKLM:\$addin")){ continue }
    if(-not $admin -and $Ask){ Write-Host 'It is installed for all users, so Windows will ask for permission. / 插件是为所有用户安装的，Windows 会请求管理员权限。'; Start-Process powershell "-NoProfile -ExecutionPolicy Bypass -File `"$PSCommandPath`" -Ask" -Verb RunAs -Wait; if(Test-Path "HKLM:\$addin"){ Write-Host 'Not removed. / 没有卸载。' -ForegroundColor Yellow; exit 1 }; break }
    if(-not $admin){ Write-Host 'It is also installed for all users. Run this as administrator to remove that. / 还有一份为所有用户安装的，请以管理员身份再运行一次。' -ForegroundColor Yellow; exit 1 }
  }
  foreach($v in [Microsoft.Win32.RegistryView]::Registry64,[Microsoft.Win32.RegistryView]::Registry32){
    $u=[Microsoft.Win32.RegistryKey]::OpenBaseKey($hive,$v)
    foreach($p in 'Software\Classes\PptSvgEditable.Connect','Software\Classes\CLSID\{3F6E2A54-9C1D-4B7E-8A35-D20C7B91E64F}',$addin){ $u.DeleteSubKeyTree($p,$false) }
    $u.Close()
  }
  $root=$(if($hive -eq 'LocalMachine'){"$env:ProgramFiles\PptSvgEditable"}else{"$env:LOCALAPPDATA\PptSvgEditable"})
  if(Test-Path $root){
    Get-ChildItem $root | Where-Object { $_.Name -match '^\d{14}$' } | Remove-Item -Recurse -Force -ErrorAction SilentlyContinue
    if(-not (Get-ChildItem $root)){ Remove-Item $root }
  }
}
Write-Host 'Uninstalled. / 已卸载。'
