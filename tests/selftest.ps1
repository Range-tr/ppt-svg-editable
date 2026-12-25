# Converts every example in the PowerPoint installed here and writes tests\report.txt.
# 用这台电脑上的 PowerPoint 转换全部示例图，结果写入 tests\report.txt。
# Install the add-in first, close PowerPoint, then run this file. The report contains no names or file paths.
# 请先安装插件并关闭 PowerPoint，再运行。报告不含用户名和文件路径。
param($App)  # optional: a PowerPoint that is already running / 可选：已经打开的 PowerPoint
$ErrorActionPreference='Stop'
if(-not $App -and -not (& "$PSScriptRoot\..\tools\wait-powerpoint.ps1")){ exit 1 }
Add-Type -AssemblyName System.Drawing
$cs='using System;using System.Drawing;using System.Drawing.Imaging;using System.Runtime.InteropServices;public static class Compare{static byte[] Read(string f,out int n){using(var b=new Bitmap(f)){var d=b.LockBits(new Rectangle(0,0,b.Width,b.Height),ImageLockMode.ReadOnly,PixelFormat.Format24bppRgb);var a=new byte[d.Stride*b.Height];Marshal.Copy(d.Scan0,a,0,a.Length);b.UnlockBits(d);n=a.Length;return a;}}public static double Diff(string p,string q){int n,m;var a=Read(p,out n);var b=Read(q,out m);if(n!=m)return 999;double s=0;for(int i=0;i<n;i++)s+=Math.Abs(a[i]-b[i]);return s/n;}}'
Add-Type -TypeDefinition $cs -ReferencedAssemblies System.Drawing
# file, objects expected in Microsoft 365, largest accepted mean pixel difference (0-255)
function Tool($name,$kind='GetProperty'){ [System.__ComObject].InvokeMember($name,$kind,$null,$tool,$null) } # late binding: the add-in has no type library
$cases=@(@('origin-iv-curve',34),@('coffee-cup',17),@('coffee-shop',73),@('animal-cell',431),@('biology-figure',284),@('flowchart',128),@('drawio-diagram',72,'import'),@('echarts-chart',96,'import'),@('matplotlib-contour',112),@('..\tests\fills',44),@('..\tests\scatter',31),@('..\tests\drawio',24,'import'),@('..\tests\colors',12,'import'),@('..\tests\sequence',63,'import'),@('..\tests\pdf',14,'import'),@('..\tests\letters',25,'import'),@('..\tests\nested',25,'import'),@('..\tests\effects',25,'import'),@('..\tests\layout',23,'import'),@('..\tests\traced',16,'import'),@('..\tests\emoji',12,'import'))
# fills: gradients, patterns, arrows, opacity, uneven strokes, reused shapes, centered labels; scatter: 1500 points merged by kind; drawio: text written as HTML; colors: see-through colors, shadows, spaces and outlined text; sequence: a figure exactly at the top of the slide; pdf: written like a PDF converter does, with huge numbers scaled down, reused letters and pictures, overlapping parts; letters: words that exist only as outlines; nested: the same figure, drawn once as a reused group and once as an SVG inside the SVG; effects: shadows, blurs, masks and blend modes; layout: vertical, curved and slanted text, ring charts, clipped parts; traced: a bitmap turned into one single path, which must be split; emoji: emoji in several ways of writing, and an older frame hidden under the background. import: through Import SVG, which must leave one picture; used where PowerPoint itself draws the file wrongly (echarts-chart: labels too high)
# fills：渐变、图案、箭头、透明度、粗细不匀的线条、重复引用的图形、垂直居中的文字；scatter：1500 个点按种类合并；drawio：文字是网页内容；colors：半透明颜色、阴影、空格、带白边的文字；sequence：正好贴着页面上边的图；pdf：模仿 PDF 转换工具的写法，数字很大再缩小，字母和图片重复引用，图形有重叠；letters：只剩轮廓的文字；nested：同一张图，一半放在引用的组里，一半放在嵌套的 SVG 里；effects：阴影、模糊、蒙版和混合模式；layout：竖排、沿曲线和倾斜的文字、环形图、裁剪掉的部分；traced：位图描成的一条路径，应当拆开；emoji：表情符号的几种写法，以及被底色盖住、不该转换的一帧。import：用“导入 SVG”打开，应当先得到一张完整的图片；用于 PowerPoint 自己显示就不对的文件（echarts-chart：标签偏高）
$limit=9
$tmp=Join-Path ([IO.Path]::GetTempPath()) ('pse-'+[Guid]::NewGuid().ToString('N')); [void](New-Item -ItemType Directory $tmp)
$out=New-Object Collections.ArrayList; function Say($x){ [void]$out.Add($x); Write-Host $x }
$fail=0; if(-not $App){ $App=New-Object -ComObject PowerPoint.Application }
try{
  $App.Visible=-1
  $add=$app.COMAddIns | Where-Object { $_.ProgId -eq 'PptSvgEditable.Connect' }
  if(-not $add){ throw 'The add-in is not installed. / 没有安装插件。' }
  if(-not $add.Connect){ throw 'PowerPoint did not load the add-in. / PowerPoint 没有加载插件。' }
  $tool=$add.Object
  Say "PowerPoint $($app.Version).$($app.Build), $(Tool Bits)-bit, interface language $($app.LanguageSettings.LanguageID(2)), Windows $([Environment]::OSVersion.Version)"
  function Convert-Svg($g){
    $app.ActiveWindow.Panes(2).Activate(); $g.Select(); $w=[Diagnostics.Stopwatch]::StartNew(); $busy=$true; [void](Tool ConvertSelection InvokeMethod)
    while($busy -and $w.Elapsed.TotalSeconds -lt 60){ Start-Sleep -m 200; try{ $busy=Tool Busy }catch{} }
    if($busy){ throw 'timeout' }; $w.Elapsed.TotalSeconds
  }
  # after Undo or Redo the add-in takes a second step by itself: wait until the slide has stayed in the expected state / 撤销或恢复后插件会自动再走一步，等状态稳定
  function Wait-State($test){
    $good=0; for($j=0;$j -lt 60 -and $good -lt 3;$j++){ Start-Sleep -m 150; try{ if(-not (Tool Busy) -and (& $test)){ $good++ }else{ $good=0 } }catch{ $good=0 } }
    $good -ge 3
  }
  [void][System.__ComObject].InvokeMember('ManyObjects','SetProperty',$null,$tool,@(1)) # merge without asking / 直接合并，不询问
  $pres=$app.Presentations.Add(-1); $i=0
  # a slide that already has a group: the imported picture must end up selected / 页面上已有组合时，导入的图片也应当被选中
  $s=$pres.Slides.Add(1,12); 1..4 | ForEach-Object { [void]$s.Shapes.AddShape(1,40*$_,20,30,30) }; [void]$s.Shapes.Range([int[]](1..4)).Group(); $app.ActiveWindow.View.GotoSlide(1)
  [void][System.__ComObject].InvokeMember('ImportFile','InvokeMethod',$null,$tool,@("$PSScriptRoot\colors.svg"))
  $ok=$s.Shapes.Count -eq 2 -and $app.ActiveWindow.Selection.Type -eq 2 -and $app.ActiveWindow.Selection.ShapeRange(1).Id -eq $s.Shapes(2).Id; if(-not $ok){ $fail++ }
  Say "$(if($ok){'PASS'}else{'FAIL'})  import next to a group"; $s.Delete()
  foreach($c in $cases){ $i++
    try{
      $s=$pres.Slides.Add($i,12); $file=[IO.Path]::GetFullPath("$PSScriptRoot\..\examples\$($c[0]).svg"); $app.ActiveWindow.View.GotoSlide($i)
      if($c[2]){ [void][System.__ComObject].InvokeMember('ImportFile','InvokeMethod',$null,$tool,@($file)); if($s.Shapes.Count -ne 1){ throw 'import' }; $g=$s.Shapes(1) }else{ $g=$s.Shapes.AddPicture($file,0,-1,0,0) }
      $g.LockAspectRatio=-1; $k=[Math]::Min($pres.PageSetup.SlideWidth/$g.Width,$pres.PageSetup.SlideHeight/$g.Height)*.96; $g.Width=$g.Width*$k
      $g.Left=($pres.PageSetup.SlideWidth-$g.Width)/2; $g.Top=($pres.PageSetup.SlideHeight-$g.Height)/2
      $s.Export("$tmp\a$i.png",'PNG',1280,720)
      # Import SVG must give one picture that looks the same / 用“导入 SVG”打开，应当是一张完整、一样的图片
      if(-not $c[2]){ $q=$pres.Slides.Add($i+1,12); $app.ActiveWindow.View.GotoSlide($i+1); [void][System.__ComObject].InvokeMember('ImportFile','InvokeMethod',$null,$tool,@($file)); $pic=$q.Shapes(1); if($q.Shapes.Count -ne 1){ throw 'import' }
        $pic.LockAspectRatio=0; foreach($m in "Width","Height","Left","Top"){ $pic.$m=1*$g.$m+0.0 }; $q.Export("$tmp\i$i.png",'PNG',1280,720); $d3=[Compare]::Diff("$tmp\a$i.png","$tmp\i$i.png"); $q.Delete(); $app.ActiveWindow.View.GotoSlide($i) }else{ $d3=0 }
      $app.StartNewUndoEntry(); $sec=Convert-Svg $g
      $n=$s.Shapes.Count; $s.Export("$tmp\b$i.png",'PNG',1280,720); $d=[Compare]::Diff("$tmp\a$i.png","$tmp\b$i.png")
      $ok=$n -gt 1 -and $d -le $limit
      # one Undo must bring back the picture / 撤销一次应当回到原图
      $app.CommandBars.ExecuteMso('Undo'); $undo=Wait-State { $s.Shapes.Count -eq 1 -and $s.Shapes(1).Type -eq 28 }
      $app.CommandBars.ExecuteMso('RedoOrRepeat'); $undo=(Wait-State { $s.Shapes.Count -eq $n }) -and $undo
      # combine to SVG, then split again / 组合为 SVG，再拆开
      $s.Shapes(1).Select(); [void](Tool CombineSelection InvokeMethod); $svg=$s.Shapes.Count -eq 1 -and $s.Shapes(1).Type -eq 28
      $s.Export("$tmp\c$i.png",'PNG',1280,720); $d2=[Compare]::Diff("$tmp\b$i.png","$tmp\c$i.png"); [void](Convert-Svg $s.Shapes(1)); $n2=$s.Shapes.Count
      $ok=$ok -and $d3 -le 1 -and $undo -and $svg -and $d2 -le $limit -and $n2 -ge $n*.95; if(-not $ok){$fail++}
      Say ("{0}  {1,-16} objects {2,3} (reference {3,3})  import {10:0.00}  difference {4:0.00}  {5:0.0} s  undo {6}  combined {7} {8:0.00}  split again {9}" -f $(if($ok){'PASS'}else{'FAIL'}),(Split-Path $c[0] -Leaf),$n,$c[1],$d,$sec,$undo,$svg,$d2,$n2,$d3)
    }catch{ $fail++; Say "FAIL  $($c[0])  $($_.Exception.GetType().Name) 0x$('{0:X8}' -f $_.Exception.HResult)" }
  }
  $pres.Saved=-1; $pres.Close()
  Say $(if($fail){"$fail failed"}else{"All passed"})
}finally{
  if($app.Presentations.Count -eq 0){ $app.Quit() }
  Remove-Item $tmp -Recurse -Force
  [IO.File]::WriteAllLines("$PSScriptRoot\report.txt",[string[]]$out)
}
exit $fail
