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
Remove-Item $tmp -Recurse -Force -ErrorAction SilentlyContinue
if($bad){ throw "$bad load tests failed" }
