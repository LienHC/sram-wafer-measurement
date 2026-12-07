param([string]$Workbook='SRAM_Wafer_Measurement_v2.8.1.xlsm')
$ErrorActionPreference='Stop'
$dir=$PSScriptRoot
function check($ok,$message) {if(!$ok){throw $message};Write-Output "PASS $message"}
$testDir=New-Item -ItemType Directory -Path (Join-Path ([IO.Path]::GetTempPath()) ([guid]::NewGuid().ToString()))
$asc=Join-Path $testDir.FullName 'large.asc'
$writer=[IO.StreamWriter]::new($asc,$false,[Text.Encoding]::ASCII)
try{
 $writer.WriteLine('LOT=FAX841SUB WNO=1 STEP=2')
 $writer.WriteLine('TNO=110')
 $record='X=1 Y=1 FCNTD: 0 NOTE=' + ('A' * 1000)
 for($i=1;$i -le 77492;$i++) {$writer.WriteLine($record)}
 $longRecord='X=1 Y=1 FCNTD: 0 NOTE=' + ('B' * 70000)
 $writer.WriteLine($longRecord)
 $writer.WriteLine('TNO=1000 X=1 Y=1 CATLST: 0100')
}finally{$writer.Dispose()}
$x=New-Object -ComObject Excel.Application
$x.DisplayAlerts=$false
try{
 $b=$x.Workbooks.Open((Join-Path $dir $Workbook))
 $x.Visible=$true
 $cfg=$b.Worksheets('Config')
 $cfg.Range('A5:D56').ClearContents()
 $cfg.Range('A5').Value2='110'
 $timer=[Diagnostics.Stopwatch]::StartNew()
 $res=$x.Run("'"+$b.Name+"'!VerifyBatch",$asc,$testDir.FullName,$false,65536)
 Write-Output $res
 check (!$res.StartsWith('ERROR')) 'large input imports without 1004'
 $out=($res -split "\r?\n")[-1]
 $reports=@(Get-ChildItem $out -Filter '*.xlsx')
 check ($reports.Count -eq 1) 'one report for 77493 measurements'
 $a=$x.Workbooks.Open($reports[0].FullName)
 $raw=$a.Worksheets('Records')
 check ($raw.UsedRange.Rows.Count -eq 77494 -and $raw.UsedRange.Columns.Count -eq 10) 'exactly 77494 Records rows by 10 columns saved and reopened'
 foreach($r in @(2,2000,2001,4000,4001,76001,77494)){
  check ($raw.Cells.Item($r,2).Value2 -eq ($r+1) -and $raw.Cells.Item($r,4).Value2 -eq 110 -and $raw.Cells.Item($r,7).Value2 -eq 0) ("source line TNO and measured zero preserved at Records row "+$r)
 }
 check ($raw.Range('I2').Value2 -eq $record -and $raw.Range('I77493').Value2 -eq $record) 'ordinary raw lines preserved byte-for-byte as ASCII text'
 $extra=$a.Worksheets('Raw Continuation')
 $reconstructed=$raw.Range('I77494').Value2+$extra.Range('F2').Value2+$extra.Range('F3').Value2
 check ($reconstructed -eq $longRecord -and $extra.Range('A2').Value2 -eq 77494 -and $extra.Range('C2').Value2 -eq 77495 -and $extra.Range('D3').Value2 -eq 3) '70000-character raw line reconstructed exactly from indexed continuation parts'
 check ($a.Worksheets('#01').Range('D5').Value2 -eq 0 -and $a.Worksheets('#01').Range('C5').Value2 -eq 2) 'measurement and CAT results preserved despite repeated source rows'
 Write-Output ("Elapsed test seconds: "+$timer.Elapsed.TotalSeconds)
 Write-Output ("Report: "+$reports[0].FullName)
}finally{if($a){$a.Close($false)};if($b){$b.Close($false)};$x.Quit()}
