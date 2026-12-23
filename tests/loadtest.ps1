# Loads the installed add-in the way Office does, in 64-bit and 32-bit processes, with and without administrator rights. PowerPoint is not needed.
# 像 Office 那样加载已安装的插件：64 位和 32 位、普通权限和管理员权限各一次，不需要 PowerPoint。
param($Report)
if($Report){
  $level=$(if((whoami /groups) -match 'S-1-16-12288|S-1-16-16384'){'administrator rights'}else{'normal rights'})
  $r="$([IntPtr]::Size*8)-bit, ${level}: "
  try{
    $o=New-Object -ComObject PptSvgEditable.Connect
    $t=([AppDomain]::CurrentDomain.GetAssemblies() | Where-Object { $_.GetName().Name -eq 'PptSvgEditable' }).GetType('PptSvgEditable.Connect')
    $n=([xml]$t.GetMethod('GetCustomUI').Invoke([Activator]::CreateInstance($t),@('x'))).GetElementsByTagName('button').Count
    $r+=$(if($n -eq 6){'PASS'}else{"FAIL, $n buttons"})
  }catch{ $r+="FAIL, 0x$('{0:X8}' -f $_.Exception.HResult) $($_.Exception.GetBaseException().Message)" }
  [IO.File]::WriteAllText($Report,$r); exit
}
# starts a program with normal rights even when this one has administrator rights
Add-Type @"
using System;using System.ComponentModel;using System.Runtime.InteropServices;
public static class Medium{
[DllImport("advapi32.dll",SetLastError=true)]static extern bool OpenProcessToken(IntPtr p,uint a,out IntPtr t);
[DllImport("advapi32.dll",SetLastError=true)]static extern bool DuplicateTokenEx(IntPtr t,uint a,IntPtr s,int l,int k,out IntPtr n);
[DllImport("advapi32.dll",SetLastError=true)]static extern bool ConvertStringSidToSid(string s,out IntPtr p);
[DllImport("advapi32.dll",SetLastError=true)]static extern bool SetTokenInformation(IntPtr t,int c,ref Label l,int n);
[DllImport("advapi32.dll",SetLastError=true,CharSet=CharSet.Unicode)]static extern bool CreateProcessAsUser(IntPtr t,string a,System.Text.StringBuilder c,IntPtr p,IntPtr h,bool i,uint f,IntPtr e,string d,ref Start s,out Info o);
[DllImport("kernel32.dll")]static extern IntPtr GetCurrentProcess();
[StructLayout(LayoutKind.Sequential)]struct Label{public IntPtr sid;public uint attributes;}
[StructLayout(LayoutKind.Sequential,CharSet=CharSet.Unicode)]struct Start{public int cb;public string r,desktop,title;public int x,y,w,h,cx,cy,fill,flags;public short show,cb2;public IntPtr r2,i,o,e;}
[StructLayout(LayoutKind.Sequential)]struct Info{public IntPtr p,t;public int pid,tid;}
public static void Run(string c){IntPtr t,n,s;if(!OpenProcessToken(GetCurrentProcess(),0x2000000,out t)||!DuplicateTokenEx(t,0x2000000,IntPtr.Zero,2,1,out n)||!ConvertStringSidToSid("S-1-16-8192",out s))throw new Win32Exception();
var l=new Label{sid=s,attributes=0x20};if(!SetTokenInformation(n,25,ref l,Marshal.SizeOf(l)))throw new Win32Exception();
var st=new Start();st.cb=Marshal.SizeOf(st);Info o;if(!CreateProcessAsUser(n,null,new System.Text.StringBuilder(c),IntPtr.Zero,IntPtr.Zero,false,0x8000000,IntPtr.Zero,null,ref st,out o))throw new Win32Exception();}}
"@
$everyone=Test-Path 'HKLM:\Software\Microsoft\Office\PowerPoint\Addins\PptSvgEditable.Connect'
Write-Host "installed for $(if($everyone){'all users'}else{'the current user'})"
$tmp=Join-Path ([IO.Path]::GetTempPath()) ('pse-'+[Guid]::NewGuid().ToString('N')); [void](New-Item -ItemType Directory $tmp); $bad=0
Copy-Item $PSCommandPath "$tmp\t.ps1"
foreach($d in 'System32','SysWOW64'){ foreach($as in 'normal','current'){
  $f="$tmp\$d-$as.txt"; $exe="$env:windir\$d\WindowsPowerShell\v1.0\powershell.exe"; $a="-NoProfile -ExecutionPolicy Bypass -File `"$tmp\t.ps1`" -Report `"$f`""
  if($as -eq 'current'){ Start-Process $exe $a -Wait -WindowStyle Hidden }else{ [Medium]::Run("$exe $a") }
  for($i=0;$i -lt 60 -and -not (Test-Path $f);$i++){ Start-Sleep -m 500 }; Start-Sleep -m 300
  $r=$(if(Test-Path $f){ [IO.File]::ReadAllText($f) }else{ "$d ${as}: FAIL, no answer" }); $ok=$r -match 'PASS'
  # Windows ignores an add-in installed for one user in programs with administrator rights. / 管理员权限的程序会忽略只为当前用户安装的插件。
  $known=-not $ok -and -not $everyone -and $r -match 'administrator rights'
  Write-Host "$r$(if($known){'  (expected / 符合预期)'})"; if(-not $ok -and -not $known){ $bad++ }
} }
Remove-Item $tmp -Recurse -Force -ErrorAction SilentlyContinue
if($bad){ throw "$bad load tests failed" }
