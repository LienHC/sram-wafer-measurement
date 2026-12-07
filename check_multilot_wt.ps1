param([string]$Workbook='SRAM_Wafer_Measurement_v2.8.1.xlsm',[string]$Label='current')
$ErrorActionPreference='Stop';$dir=$PSScriptRoot
function check($ok,$message){if(!$ok){throw $message};Write-Output "PASS $message"}
$temp=Join-Path $env:TEMP ([guid]::NewGuid().ToString());$null=New-Item -ItemType Directory $temp
$paths=@()
foreach($lot in @(1,2)){
 foreach($step in @(30,10,20)){
  $p=Join-Path $temp ("lot${lot}_step${step}.asc");$paths+=$p
  $lines=[Collections.Generic.List[string]]::new();$lines.Add("LOT=DEMO.$lot"+"SUB$step WNO=1 STEP=$step")
  $base=$lot*1000+$step
  foreach($t in @(110,111,112)){$lines.Add("TNO=$t");for($cx=0;$cx -lt 3;$cx++){$v=$base+$cx;if($t -eq 110){$raw="CURRENT=$v"+'UA'}elseif($t -eq 111){$raw="FCNTD: $v"}else{$raw='VMIN='+($v/1000.0)+'V'};$lines.Add("X=$cx Y=0 $raw")}}
  $lines.Add('TNO=1100 X=0 Y=0 CURRENT=999999UA')
  [IO.File]::WriteAllLines($p,$lines,[Text.Encoding]::ASCII)
 }
 $p=Join-Path $temp "lot${lot}_wafer25.asc";$paths+=$p
 @("LOT=DEMO.${lot}SUB WNO=25 STEP=30",'TNO=110 X=0 Y=0 CURRENT=765UA','TNO=111 X=0 Y=0 FCNTD: 7','TNO=112 X=0 Y=0 VMIN=765MV') | Set-Content $p -Encoding ascii
}
$x=New-Object -ComObject Excel.Application;$x.DisplayAlerts=$false
try{
 $path=if([IO.Path]::IsPathRooted($Workbook)){$Workbook}else{Join-Path $dir $Workbook}
 $tool=$x.Workbooks.Open($path,0);$cfg=$tool.Worksheets('Config');$cfg.Range('A5:D56').ClearContents()
 $cfg.Range('A5').Value2=112;$cfg.Range('A6').Value2=110;$cfg.Range('A7').Value2=111;$cfg.Range('A8').Value2=999
 $cfg.Range('C5').Value2='Minimum voltage';$cfg.Range('C6').Value2='Current';$cfg.Range('C7').Value2='Fail count'
 $res=$x.Run("'"+$tool.Name+"'!VerifyBatch",($paths -join '|'),$temp,$false,7)
 Write-Output ($Label+': '+($res -split "\r?\n")[0])
 check (!$res.StartsWith('ERROR')) 'two distinct six-character LOTs with same wafer numbers and WT1 WT2 WT3 import together'
 $folder=($res -split "\r?\n")[-1];$book=$x.Workbooks.Open((Get-ChildItem $folder -Filter *.xlsx).FullName,0)
 foreach($lot in @(1,2)){
  $info=$book.Worksheets(('L0'+$lot+'_Import Info'));$w=$book.Worksheets(('L0'+$lot+'_#01'))
  check ($info.Range('D5').Text.StartsWith("DEMO.$lot")) 'full sublot metadata stays associated with the correct LOT'
  check ($(if($Label -eq 'v2.6.2'){$w.Range('A2').Text -eq 'WT1 / WT2 / WT3'}else{$w.Range('A1').Text -eq "DEMO.$lot#01_WT1_WT2_WT3"})) 'wafer WT summary contains all three ranked steps'
  foreach($wt in @(1,2,3)){
   foreach($t in @(110,111,112)){
    $type=if($t -eq 110){'CURRENT'}elseif($t -eq 111){'FCNTD'}else{'VMIN'}
    $header=if($Label -eq 'v2.6.2'){4}else{2};$dataRow=$header+1
    $col=0;for($c=3;$c -le $w.Cells($header,$w.Columns.Count).End(-4159).Column;$c++){if($w.Cells.Item($header,$c).Value2 -eq $t -and $(if($Label -eq 'v2.6.2'){$w.Cells.Item(2,$c).Text -eq "WT$wt $type"}else{$w.Cells.Item(2,$c).Comment.Text().Contains("WT$wt $type")})){$col=$c;break}}
    $expected=$lot*1000+$wt*10;if($t -eq 112){$expected=$expected/1000.0}
    check ($col -gt 0 -and [math]::Abs($w.Cells.Item($dataRow,$col).Value2-$expected) -lt 1e-12) ("LOT $lot WT$wt T$t data is isolated from other lots and steps")
    $map=$book.Worksheets(('L0'+$lot+"_T$t WT$wt"));check ([math]::Abs($map.Range('B4').Value2-$expected) -lt 1e-12) 'Map matches the same LOT and WT wafer value'
    if($Label -ne 'v2.6.2'){$list=$book.Worksheets(('L0'+$lot+'_List T'+$t));$stat=$list.Names.Item("'"+$list.Name+"'!BP_Stats_WT"+$wt+'_'+$type).RefersToRange;$median=$lot*1000+$wt*10+1;if($t -eq 112){$median=$median/1000.0};check ([math]::Abs($stat.Cells.Item(1,6).Value2-$median) -lt 1e-12 -and $stat.Cells.Item(1,3).Value2 -eq 3) 'automatic List plot statistics stay isolated by LOT WT and TNO'}
   }
  }
  $w25=$book.Worksheets(('L0'+$lot+'_#25'));check ($(if($Label -eq 'v2.6.2'){$w25.Range('A2').Text -eq 'WT1'}else{$w25.Range('A1').Text -eq "DEMO.$lot#25_WT1"})) 'wafer with only STEP30 ranks WT independently within its own LOT and wafer'
 }
 check (@($book.Worksheets | Where-Object Name -like 'L03_*').Count -eq 0) 'sublot suffixes do not create extra LOT groups'
 if($Label -ne 'v2.6.2'){
  $index=$book.Worksheets('Index');$last=$index.Cells($index.Rows.Count,1).End(-4162).Row
  check ($book.Worksheets(1).Name -eq 'Index' -and $index.AutoFilterMode -and $index.AutoFilter.Range.Row -eq 4) 'Index is the output home page with row-four filters'
  check ($last -eq 24 -and $index.Hyperlinks.Count -eq 72) 'Index includes eighteen imported LOT WT TNO rows plus two skipped TNO rows'
  $sequence=@()
  for($r=5;$r -le $last;$r++){
   $t=[int]$index.Cells.Item($r,1).Value2;$sequence+=$t
   if($t -eq 999){check ($index.Cells.Item($r,1).Hyperlinks.Count -eq 0 -and $index.Cells.Item($r,9).Text -eq 'Skipped: no data') 'missing TNO has explicit status and no broken link';continue}
   $lot=$index.Cells.Item($r,4).Text;$prefix=if($lot -eq 'DEMO.1'){'L01_'}else{'L02_'}
   $wt=$index.Cells.Item($r,5).Text;$kind=$index.Cells.Item($r,6).Text
   check ($lot.Length -eq 6 -and $index.Cells.Item($r,1).Hyperlinks.Item(1).SubAddress -eq $index.Cells.Item($r,2).Hyperlinks.Item(1).SubAddress) 'TNO and List links share the correct LOT WT target'
   $index.Activate();[void]$index.Cells.Item($r,1).Select();$index.Cells.Item($r,1).Hyperlinks.Item(1).Follow($false)
   check ($x.ActiveSheet.Name -eq ($prefix+'List T'+$t) -and $x.ActiveCell.Text.Contains(" / $wt $kind")) 'TNO hyperlink opens the correct LOT WT type List block'
   $index.Activate();[void]$index.Cells.Item($r,3).Select();$index.Cells.Item($r,3).Hyperlinks.Item(1).Follow($false)
   check ($x.ActiveSheet.Name -eq ($prefix+"T$t $wt")) 'Map hyperlink opens the matching LOT and WT Map'
   $index.Activate();[void]$index.Cells.Item($r,10).Select();$index.Cells.Item($r,10).Hyperlinks.Item(1).Follow($false);check ($x.ActiveSheet.Name -eq ($prefix+'List T'+$t)) 'Plot hyperlink opens its List chart area'
  }
  check (($sequence -join ',') -eq '112,112,112,110,110,110,111,111,111,999,112,112,112,110,110,110,111,111,111,999') 'Index keeps configured TNO order independently for each LOT'
  $index.Activate();check ($book.Windows(1).FreezePanes -and $book.Windows(1).SplitRow -eq 4 -and $book.Windows(1).SplitColumn -eq 3) 'Index freezes its headings and quick-link columns'
  check ($tool.Worksheets('Config').Range('A5').Value2 -eq 112 -and @($book.Worksheets | Where-Object Name -eq 'Config').Count -eq 0) 'tool Config stays editable and output uses Index instead'
  $x.Visible=$true;$index.Activate();[void]$index.Range('A1:J14').CopyPicture(1,2);Start-Sleep -Milliseconds 300
  $chart=$index.ChartObjects().Add(0,0,$index.Range('A1:J14').Width,$index.Range('A1:J14').Height);[void]$chart.Chart.Paste();Start-Sleep -Milliseconds 300
  check ($chart.Chart.Export((Join-Path $dir 'Index-preview.png'),'PNG')) 'native Excel Index preview rendered';$chart.Delete()
 }
 Write-Output ('REPORT='+$book.Name)
}finally{if($book){$book.Close($false)};if($tool){$tool.Close($false)};$x.Quit()}
