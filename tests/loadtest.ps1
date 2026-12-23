# Loads the installed add-in the way Office does, in a 64-bit and a 32-bit process. PowerPoint is not needed.
# 像 Office 那样加载已安装的插件，64 位和 32 位进程各一次，不需要 PowerPoint。
param($Report)
if($Report){
  $admin=([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
  $r="$([IntPtr]::Size*8)-bit, $(if($admin){'administrator'}else{'normal user'}): "
  try{
    $o=New-Object -ComObject PptSvgEditable.Connect
    $t=([AppDomain]::CurrentDomain.GetAssemblies() | Where-Object { $_.GetName().Name -eq 'PptSvgEditable' }).GetType('PptSvgEditable.Connect')
    $n=([xml]$t.GetMethod('GetCustomUI').Invoke([Activator]::CreateInstance($t),@('x'))).GetElementsByTagName('button').Count
    $r+=$(if($n -eq 4){'PASS, 4 buttons'}else{"FAIL, $n buttons"})
  }catch{ $r+="FAIL, $($_.Exception.Message)" }
  [IO.File]::WriteAllText($Report,$r); exit
}
$tmp=Join-Path ([IO.Path]::GetTempPath()) ('pse-'+[Guid]::NewGuid().ToString('N')); [void](New-Item -ItemType Directory $tmp); $bad=0
Copy-Item $PSCommandPath "$tmp\t.ps1"
foreach($d in 'System32','SysWOW64'){ foreach($as in 'current','normal'){
  $f="$tmp\$d-$as.txt"; $exe="$env:windir\$d\WindowsPowerShell\v1.0\powershell.exe"; $a="-NoProfile -ExecutionPolicy Bypass -File $tmp\t.ps1 -Report $f"
  if($as -eq 'current'){ Start-Process $exe $a -Wait -WindowStyle Hidden }else{ [void](runas.exe /trustlevel:0x20000 "$exe $a") }
  for($i=0;$i -lt 60 -and -not (Test-Path $f);$i++){ Start-Sleep -m 500 }; Start-Sleep -m 300
  $r=$(if(Test-Path $f){ [IO.File]::ReadAllText($f) }else{ "$d ${as}: FAIL, no answer" }); Write-Host $r
  # Windows ignores per-user COM registration in elevated programs, so only normal use has to pass. / 管理员程序会忽略当前用户的 COM 注册，因此只要求普通身份通过。
  if($r -notmatch 'PASS' -and $r -notmatch 'administrator'){ $bad++ }
} }
if($bad){ # where the registration points, without the user name / 注册表指向的位置，隐去用户名
  $k=[Microsoft.Win32.RegistryKey]::OpenBaseKey('CurrentUser','Registry64').OpenSubKey('Software\Classes\CLSID\{3F6E2A54-9C1D-4B7E-8A35-D20C7B91E64F}\InprocServer32')
  if($k){ $u=$k.GetValue('CodeBase'); $p=([Uri]$u).LocalPath; Write-Host "registered: $($u.Replace($env:USERNAME,'USER')); file exists: $(Test-Path -LiteralPath $p)"
    Get-ChildItem "$env:LOCALAPPDATA\PptSvgEditable" -Recurse -ErrorAction SilentlyContinue | ForEach-Object { Write-Host "installed: $($_.FullName.Replace($env:USERNAME,'USER')) $($_.Length)" }
    Write-Host "LOCALAPPDATA: $($env:LOCALAPPDATA.Replace($env:USERNAME,'USER'))"
    try{ [void][Reflection.Assembly]::LoadFrom($p).GetTypes(); Write-Host 'direct load: OK' }catch{ Write-Host "direct load: $($_.Exception.GetBaseException().Message)" }
  }else{ Write-Host 'not registered' }
}
Remove-Item $tmp -Recurse -Force -ErrorAction SilentlyContinue
if($bad){ throw "$bad load tests failed" }
