# Used by .github/workflows/office-test.yml on a temporary machine. Do not run it on your own computer: it installs Office.
# 仅供云端测试使用，会安装 Office，不要在自己的电脑上运行。
param([ValidateSet('install','look','test')]$Step)
$ErrorActionPreference='Stop'
if(-not $env:GITHUB_ACTIONS){ throw 'This script only runs on GitHub Actions. / 此脚本只在 GitHub Actions 上运行。' }
$out="$PSScriptRoot\..\ci-out"; [void](New-Item -ItemType Directory -Force $out)

function Shot($name){
  Add-Type -AssemblyName System.Windows.Forms,System.Drawing
  $b=[Windows.Forms.Screen]::PrimaryScreen.Bounds; $i=New-Object Drawing.Bitmap $b.Width,$b.Height
  $g=[Drawing.Graphics]::FromImage($i); try{ $g.CopyFromScreen($b.Location,[Drawing.Point]::Empty,$b.Size); $i.Save("$out\$name.png") }catch{ "no screenshot: $($_.Exception.Message)" }; $g.Dispose(); $i.Dispose()
}
function Windows{
  Add-Type -AssemblyName UIAutomationClient,UIAutomationTypes
  $A=[Windows.Automation.AutomationElement]
  foreach($p in Get-Process POWERPNT -ErrorAction SilentlyContinue){
    $c=New-Object Windows.Automation.PropertyCondition($A::ProcessIdProperty,$p.Id)
    foreach($w in $A::RootElement.FindAll('Children',$c)){
      "window [$($w.Current.ClassName)] $($w.Current.Name)"
      foreach($e in $w.FindAll('Descendants',[Windows.Automation.Condition]::TrueCondition) | Select-Object -First 60){ if($e.Current.Name){ "   $($e.Current.ControlType.ProgrammaticName -replace 'ControlType\.') : $($e.Current.Name)" } }
    }
  }
}

if($Step -eq 'install'){
  $dir="$env:RUNNER_TEMP\office"; [void](New-Item -ItemType Directory -Force $dir)
  Invoke-WebRequest 'https://officecdn.microsoft.com/pr/wsus/setup.exe' -OutFile "$dir\setup.exe" -UseBasicParsing
  $sig=Get-AuthenticodeSignature "$dir\setup.exe"
  if($sig.Status -ne 'Valid' -or $sig.SignerCertificate.Subject -notmatch 'O=Microsoft Corporation'){ throw 'The installer is not signed by Microsoft.' }
  $skip='Access','Excel','Groove','Lync','OneDrive','OneNote','Outlook','OutlookForWindows','Publisher','Teams','Word' | ForEach-Object { "<ExcludeApp ID='$_'/>" }
  "<Configuration><Add OfficeClientEdition='$env:BITS' Channel='Current'><Product ID='O365HomePremRetail'><Language ID='$env:OFFICE_LANG'/>$skip</Product></Add><Display Level='None' AcceptEULA='TRUE'/><Updates Enabled='FALSE'/></Configuration>" | Set-Content "$dir\c.xml" -Encoding UTF8
  $p=Start-Process "$dir\setup.exe" "/configure `"$dir\c.xml`"" -Wait -PassThru
  "installer exit code $($p.ExitCode)"
  $c=Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\Configuration'
  "Office $($c.VersionToReport) $($c.Platform) $($c.ProductReleaseIds) $($c.ClientCulture)" | Tee-Object "$out\office.txt"
  $exe=Get-ChildItem 'C:\Program Files*\Microsoft Office\root\Office16\POWERPNT.EXE'; if(-not $exe){ throw 'PowerPoint was not installed.' }; $exe.FullName
}
if($Step -eq 'look'){
  # How an Office that nobody has signed in to behaves. Nothing here tries to get around activation.
  $exe=(Get-ChildItem 'C:\Program Files*\Microsoft Office\root\Office16\POWERPNT.EXE').FullName
  [void](Start-Process $exe '/B' -PassThru); Start-Sleep 45
  Shot 'look'; Windows | Tee-Object "$out\look.txt"
  Get-Process POWERPNT -ErrorAction SilentlyContinue | Stop-Process -Force; Start-Sleep 3
}
if($Step -eq 'test'){
  $p=Start-Process powershell "-NoProfile -ExecutionPolicy Bypass -File `"$PSScriptRoot\selftest.ps1`"" -PassThru -RedirectStandardOutput "$out\selftest.txt" -RedirectStandardError "$out\selftest-error.txt"
  [void]$p.Handle; $w=[Diagnostics.Stopwatch]::StartNew(); $n=0
  while(-not $p.HasExited -and $w.Elapsed.TotalSeconds -lt 300){ Start-Sleep 5; if($w.Elapsed.TotalSeconds -gt 20*$n -and $n -lt 8){ $n++; Shot "test$n" } }
  $late=-not $p.HasExited
  if($late){ Windows | Tee-Object "$out\stuck.txt"; Shot 'stuck'; $p.Kill() }
  Get-Content "$out\selftest.txt","$out\selftest-error.txt" -ErrorAction SilentlyContinue
  if(Test-Path "$PSScriptRoot\report.txt"){ Copy-Item "$PSScriptRoot\report.txt" $out }
  if($late){ throw 'The self-test did not finish.' }
  if($p.ExitCode){ throw "The self-test reported $($p.ExitCode) problems." }
}
