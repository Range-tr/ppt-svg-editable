# Returns $true once PowerPoint is closed. Used by install.ps1, uninstall.ps1 and tests\selftest.ps1.
# PowerPoint 完全退出后返回 $true。
# After its window closes, PowerPoint keeps running in the background for up to a minute or so. That is not "open".
# 关闭窗口后，PowerPoint 还会在后台运行一会儿，不能算“还开着”，等它退出即可。
param([switch]$Ask,[int]$Patience=90) # -Ask: wait for the user too / 同时等待用户关闭窗口
$session=(Get-Process -Id $PID).SessionId
function Find-Running{ @(Get-Process POWERPNT -ErrorAction SilentlyContinue | Where-Object { $_.SessionId -eq $session -and -not $_.HasExited }) }
$told=''; $quiet=[Diagnostics.Stopwatch]::StartNew()
while($run=Find-Running){
  if($run | Where-Object { $_.MainWindowHandle -ne 0 }){
    if(-not $Ask){ Write-Host 'Save your work, close PowerPoint, then run this again. / 请先保存并关闭 PowerPoint，再重新运行。' -ForegroundColor Yellow; return $false }
    if($told -ne 'open'){ $told='open'; Write-Host 'PowerPoint is open. Save your work and close it; this will then go on by itself. / PowerPoint 正在运行，请保存并关闭，之后会自动继续。' -ForegroundColor Yellow }
    $quiet.Restart()
  }else{
    if($told -ne 'closing'){ $told='closing'; Write-Host 'Waiting for PowerPoint to finish in the background, usually about a minute... / PowerPoint 正在后台退出，请稍等，一般一分钟左右……' }
    if($quiet.Elapsed.TotalSeconds -gt $Patience){
      if(-not $Ask){ Write-Host 'PowerPoint is still running in the background. Try again later, or restart the computer. / PowerPoint 仍在后台运行，请稍后再试，或重启电脑。' -ForegroundColor Yellow; return $false }
      Write-Host 'PowerPoint has no window but is still running. / PowerPoint 没有窗口，但仍在后台运行。' -ForegroundColor Yellow
      if((Read-Host 'Type Y to end it, or press Enter to keep waiting / 输入 Y 结束它，直接按回车则继续等待') -match '^\s*y'){
        Find-Running | Where-Object { $_.MainWindowHandle -eq 0 } | Stop-Process -Force -ErrorAction SilentlyContinue # 期间又打开了窗口的不会被结束
      }
      $quiet.Restart()
    }
  }
  Start-Sleep -Milliseconds 500
}
$true
