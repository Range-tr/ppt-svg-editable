# Install for the current Windows user only. No administrator rights needed.
# 安装 SVG 编辑插件：只写当前用户，不需要管理员权限。
$ErrorActionPreference='Stop'
if(Get-Process POWERPNT -ErrorAction SilentlyContinue | Where-Object { -not $_.HasExited }){ Write-Host 'Save your work, close PowerPoint, then run this again. / 请先保存并关闭 PowerPoint，再重新运行。' -ForegroundColor Yellow; exit 1 }
# 每次装到新的子文件夹：旧文件即使还被没退干净的 PowerPoint 占用，也不影响安装。
$root="$env:LOCALAPPDATA\PptSvgEditable"; $dir="$root\$(Get-Date -Format yyyyMMddHHmmss)"; $dll="$dir\PptSvgEditable.dll"
New-Item -ItemType Directory -Force $dir | Out-Null
Copy-Item "$PSScriptRoot\dist\PptSvgEditable.dll" $dll -Force
Unblock-File $dll
$id='{3F6E2A54-9C1D-4B7E-8A35-D20C7B91E64F}'
$asm=[Reflection.AssemblyName]::GetAssemblyName($dll).FullName
# 64 位和 32 位 Office 读取的 CLSID 位置不同，两处都写。/ 64-bit and 32-bit Office read different CLSID locations; write both.
$views=[Microsoft.Win32.RegistryView]::Registry64,[Microsoft.Win32.RegistryView]::Registry32
function Set-Key($path,$values){ foreach($v in $views){ $b=[Microsoft.Win32.RegistryKey]::OpenBaseKey('CurrentUser',$v); $k=$b.CreateSubKey($path); foreach($n in $values.Keys){$k.SetValue($n,$values[$n])}; $k.Close(); $b.Close() } }
Set-Key 'Software\Classes\PptSvgEditable.Connect' @{''='PptSvgEditable'}
Set-Key 'Software\Classes\PptSvgEditable.Connect\CLSID' @{''=$id}
Set-Key "Software\Classes\CLSID\$id" @{''='PptSvgEditable.Connect'}
Set-Key "Software\Classes\CLSID\$id\ProgId" @{''='PptSvgEditable.Connect'}
Set-Key "Software\Classes\CLSID\$id\InprocServer32" @{''='mscoree.dll';ThreadingModel='Both';Class='PptSvgEditable.Connect';Assembly=$asm;RuntimeVersion='v4.0.30319';CodeBase=([Uri]$dll).AbsoluteUri}
Set-Key 'Software\Microsoft\Office\PowerPoint\Addins\PptSvgEditable.Connect' @{FriendlyName='PPT SVG Editable';Description='Turn SVG pictures into editable PowerPoint objects / 把 SVG 转为可编辑对象';LoadBehavior=3}
# 清理旧版本，删不掉的留到下次。
Get-ChildItem $root | Where-Object { $_.FullName -ne $dir -and $_.Name -match '^\d{14}$' } | Remove-Item -Recurse -Force -ErrorAction SilentlyContinue
Write-Host 'Installed. Open PowerPoint and look for the "SVG Editable" tab. / 安装完成，打开 PowerPoint 即可看到“SVG 可编辑”选项卡。' -ForegroundColor Green
