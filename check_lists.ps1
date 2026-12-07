$ErrorActionPreference='Stop'
$dir=$PSScriptRoot
function check($ok,$message){if(!$ok){throw $message};Write-Output "PASS $message"}
$x=New-Object -ComObject Excel.Application
$x.DisplayAlerts=$false
try{
 $tool=$x.Workbooks.Open((Join-Path $dir 'SRAM Wafer Measurement.xlsm'),0)
 $files=@('01_step30.asc','25.asc','lotB.asc','01.asc') | ForEach-Object {Join-Path $dir "examples/$_"}
 $temp=Join-Path $env:TEMP ([guid]::NewGuid().ToString());$null=New-Item -ItemType Directory $temp
 $res=$x.Run("'"+$tool.Name+"'!VerifyBatch",($files -join '|'),$temp,$false,7)
 check (!$res.StartsWith('ERROR')) 'multi-wafer multi-LOT List import succeeds with seven-character read chunks'
 $folder=($res -split "\r?\n")[-1]
 $b=$x.Workbooks.Open((Get-ChildItem $folder -Filter *.xlsx).FullName,0)
 foreach($prefix in @('L01_','L02_')){
  foreach($t in @(500,501,502)){
   $sh=$b.Worksheets($prefix+'List T'+$t)
   $last=$sh.Cells($sh.Rows.Count,1).End(-4162).Row
   check ($last -gt 1) ("TNO "+$t+' List has data for '+$prefix)
   $cols=$sh.Cells(1,$sh.Columns.Count).End(-4159).Column
   for($r=2;$r -le $last;$r++){
    $wafer=$sh.Cells.Item($r,1).Text
    $source=$b.Worksheets($prefix+$wafer)
    $matchRow=0
    for($sr=5;$sr -le $source.Cells($source.Rows.Count,1).End(-4162).Row;$sr++){
     if($source.Cells.Item($sr,1).Value2 -eq $sh.Cells.Item($r,2).Value2 -and $source.Cells.Item($sr,2).Value2 -eq $sh.Cells.Item($r,3).Value2){$matchRow=$sr;break}
    }
    check ($matchRow -gt 0) ('List coordinates trace to '+$prefix+$wafer)
    for($c=4;$c -le $cols;$c++){
     $heading=$sh.Cells.Item(1,$c).Text;$sourceCol=0
     for($sc=3;$sc -le $source.Cells(4,$source.Columns.Count).End(-4159).Column;$sc++){
      $h=$source.Cells.Item(2,$sc).Text
      if($source.Cells.Item(4,$sc).Text -eq 'CAT'){$h+=' CAT'}elseif($source.Cells.Item(4,$sc).Value2 -ne $t){continue}
      if($heading -eq $h -or $heading.StartsWith($h+' [')){$sourceCol=$sc;break}
     }
     check ($sourceCol -gt 0 -and $sh.Cells.Item($r,$c).Value2 -eq $source.Cells.Item($matchRow,$sourceCol).Value2) ('List '+$heading+' agrees with wafer source')
    }
   }
   $sh.Activate();check ($x.ActiveWindow.FreezePanes -and $x.ActiveWindow.SplitRow -eq 1 -and $x.ActiveWindow.SplitColumn -eq 3) 'List freezes heading and wafer X/Y columns'
   check ($sh.AutoFilterMode -and $sh.Range('A2').ShrinkToFit) 'List enables filtering and automatic text fitting'
  }
 }
 $s=$b.Worksheets('L01_List T500');$wafers=@();for($r=2;$r -le $s.Cells($s.Rows.Count,1).End(-4162).Row;$r++){$wafers+=$s.Cells.Item($r,1).Text}
 check (($wafers -contains '#01') -and ($wafers -contains '#25') -and !($wafers -contains '#02')) 'same-item List combines measured #01 and #25 without absent wafers'
 $x.Visible=$true;$x.ScreenUpdating=$true;$s.Activate();$s.UsedRange.Select();[void]$s.UsedRange.CopyPicture(1,2);$chart=$s.ChartObjects().Add(0,0,$s.UsedRange.Width,$s.UsedRange.Height);[void]$chart.Chart.Paste();check ($chart.Chart.Export((Join-Path $dir 'List-preview.png'),'PNG')) 'List preview rendered in native Excel';$chart.Delete()
}finally{if($b){$b.Close($false)};if($tool){$tool.Close($false)};$x.Quit()}
