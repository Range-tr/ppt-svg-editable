# Installs the add-in for the current Windows user; no administrator rights needed.
# With -AllUsers (run as administrator) it is installed for everyone on this computer.
# 默认只为当前用户安装，不需要管理员权限；加 -AllUsers 并以管理员身份运行，则为这台电脑的所有用户安装。
# -Ask is used by Install.cmd: it waits for PowerPoint to be closed. / Install.cmd 使用 -Ask：等待用户关闭 PowerPoint。
param([switch]$AllUsers,[switch]$Ask)
$ErrorActionPreference='Stop'
while(Get-Process POWERPNT -ErrorAction SilentlyContinue | Where-Object { -not $_.HasExited }){
  if(-not $Ask){ Write-Host 'Save your work, close PowerPoint, then run this again. / 请先保存并关闭 PowerPoint，再重新运行。' -ForegroundColor Yellow; exit 1 }
  Write-Host 'PowerPoint is open. Save your work and close it. / PowerPoint 正在运行，请先保存并关闭。' -ForegroundColor Yellow
  [void](Read-Host 'Then press Enter / 关闭后按回车继续')
}
$me=[Security.Principal.WindowsIdentity]::GetCurrent()
$admin=(New-Object Security.Principal.WindowsPrincipal $me).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
# 关闭了 UAC，或使用内置 Administrator 账号时，所有程序都以管理员权限运行，.NET 会忽略只为当前用户注册的插件，只能为所有用户安装。
$uac=(Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Policies\System' -ErrorAction SilentlyContinue).EnableLUA
if($admin -and ($uac -eq 0 -or $me.User.Value -match '-500$')){ $AllUsers=$true }
if($AllUsers -and -not $admin){ Write-Host 'Run PowerShell as administrator to use -AllUsers. / 使用 -AllUsers 需要以管理员身份运行 PowerShell。' -ForegroundColor Yellow; exit 1 }
$hive=$(if($AllUsers){'LocalMachine'}else{'CurrentUser'})
# 每次装到新的子文件夹：旧文件即使还被没退干净的 PowerPoint 占用，也不影响安装。
$name=Get-Date -Format yyyyMMddHHmmss; $root=$(if($AllUsers){"$env:ProgramFiles\PptSvgEditable"}else{"$env:LOCALAPPDATA\PptSvgEditable"}); $dir="$root\$name"; $dll="$dir\PptSvgEditable.dll"
New-Item -ItemType Directory -Force $dir | Out-Null
Copy-Item "$PSScriptRoot\dist\PptSvgEditable.dll" $dll -Force
Unblock-File $dll
$id='{3F6E2A54-9C1D-4B7E-8A35-D20C7B91E64F}'
# 路径必须原样写入：.NET 不会还原 %20 这类转义，用户名带空格或中文时会找不到文件。/ Write the path unescaped: .NET does not decode %20 here.
$codeBase='file:///'+$dll.Replace('\','/')
$asm=[Reflection.AssemblyName]::GetAssemblyName($dll).FullName
# 64 位和 32 位 Office 读取的位置不同，两处都写。/ 64-bit and 32-bit Office read different locations; write both.
$views=[Microsoft.Win32.RegistryView]::Registry64,[Microsoft.Win32.RegistryView]::Registry32
function Set-Key($path,$values){ foreach($v in $views){ $b=[Microsoft.Win32.RegistryKey]::OpenBaseKey($hive,$v); $k=$b.CreateSubKey($path); foreach($n in $values.Keys){$k.SetValue($n,$values[$n])}; $k.Close(); $b.Close() } }
Set-Key 'Software\Classes\PptSvgEditable.Connect' @{''='PptSvgEditable'}
Set-Key 'Software\Classes\PptSvgEditable.Connect\CLSID' @{''=$id}
Set-Key "Software\Classes\CLSID\$id" @{''='PptSvgEditable.Connect'}
Set-Key "Software\Classes\CLSID\$id\ProgId" @{''='PptSvgEditable.Connect'}
Set-Key "Software\Classes\CLSID\$id\InprocServer32" @{''='mscoree.dll';ThreadingModel='Both';Class='PptSvgEditable.Connect';Assembly=$asm;RuntimeVersion='v4.0.30319';CodeBase=$codeBase}
Set-Key 'Software\Microsoft\Office\PowerPoint\Addins\PptSvgEditable.Connect' @{FriendlyName='PPT SVG Editable';Description='Turn SVG pictures into editable PowerPoint objects / 把 SVG 转为可编辑对象';LoadBehavior=3}
# 当前用户的旧注册会盖过全局的，改为全局安装时要去掉。
if($AllUsers){ foreach($v in $views){ $b=[Microsoft.Win32.RegistryKey]::OpenBaseKey('CurrentUser',$v); foreach($p in 'Software\Classes\PptSvgEditable.Connect',"Software\Classes\CLSID\$id",'Software\Microsoft\Office\PowerPoint\Addins\PptSvgEditable.Connect'){ $b.DeleteSubKeyTree($p,$false) }; $b.Close() } }
# 清理旧版本，删不掉的留到下次。只比较文件夹名，因为同一路径可能有长短两种写法。
Get-ChildItem $root | Where-Object { $_.Name -ne $name -and $_.Name -match '^\d{14}$' } | Remove-Item -Recurse -Force -ErrorAction SilentlyContinue
$who=$(if($AllUsers){'for all users / 已为所有用户安装'}else{'for you / 已为当前用户安装'})
Write-Host "Installed $who. Open PowerPoint and look for the `"SVG Editable`" tab. / 打开 PowerPoint 即可看到`“SVG 可编辑`”选项卡。" -ForegroundColor Green
