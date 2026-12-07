param([string]$Workbook='SRAM_Wafer_Measurement_v2.8.1.xlsm')
$ErrorActionPreference='Stop'
$dir=$PSScriptRoot
function check($ok,$message){if(!$ok){throw $message};Write-Output "PASS $message"}
Add-Type -TypeDefinition @"
using System;
using System.Runtime.InteropServices;
public static class ExcelMemoryProcess {
 [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint processId);
}
"@
$testDir=New-Item -ItemType Directory -Path (Join-Path ([IO.Path]::GetTempPath()) ([guid]::NewGuid().ToString()))
$asc=Join-Path $testDir.FullName 'memory.asc'
$writer=[IO.StreamWriter]::new($asc,$false,[Text.Encoding]::ASCII)
try{
 $writer.WriteLine('LOT=FAX841SUB WNO=1 STEP=2')
 $writer.WriteLine('TNO=110')
 $record='X=1 Y=1 FCNTD: 0 NOTE='+('A'*1000)
 for($i=1;$i -le 77492;$i++){$writer.WriteLine($record)}
 $writer.WriteLine('X=1 Y=1 FCNTD: 0 NOTE='+('Z'*70000))
 $writer.WriteLine('TNO=1000 X=1 Y=1 CATLST: 0100')
}finally{$writer.Dispose()}
Write-Output ("Fixture bytes: "+(Get-Item $asc).Length)
function MeasureImportMemory($label,$workbookPath){
 $x=New-Object -ComObject Excel.Application
 $x.DisplayAlerts=$false
 try{
  $b=$x.Workbooks.Open($workbookPath)
  $x.Visible=$true
  $cfg=$b.Worksheets('Config')
  $cfg.Range('A5:D56').ClearContents()
  $cfg.Range('A5').Value2='110'
  [uint32]$excelId=0
  [void][ExcelMemoryProcess]::GetWindowThreadProcessId([IntPtr]$x.Hwnd,[ref]$excelId)
  $process=[Diagnostics.Process]::GetProcessById($excelId)
  $before=@(Get-ChildItem $env:TEMP -Filter 'sram_rows_*' -File | ForEach-Object FullName)
  $timer=[Diagnostics.Stopwatch]::StartNew()
  $res=$x.Run("'"+$b.Name+"'!VerifyBatch",$asc,$testDir.FullName,$false,65536)
  $process.Refresh()
  $stats=[pscustomobject]@{Version=$label;PeakWorkingSetMiB=[math]::Round($process.PeakWorkingSet64/1MB,1);PeakPagedMiB=[math]::Round($process.PeakPagedMemorySize64/1MB,1);Seconds=[math]::Round($timer.Elapsed.TotalSeconds,1)}
  check (!$res.StartsWith('ERROR')) ($label+' imported large fixture')
  $newTemp=@(Get-ChildItem $env:TEMP -Filter 'sram_rows_*' -File | Where-Object {$_.FullName -notin $before})
  check ($newTemp.Count -eq 0) ($label+' leaves no new record-spool files after completion')
  $out=($res -split "\r?\n")[-1]
  $a=$x.Workbooks.Open((Get-ChildItem $out -Filter '*.xlsx').FullName)
  check ($a.Worksheets('Records').UsedRange.Rows.Count -eq 77494 -and $a.Worksheets('#01').Range('D5').Value2 -eq 0) ($label+' preserved all records and measurement')
  $raw=$a.Worksheets('Records').Range('I77494').Value2+$a.Worksheets('Raw Continuation').Range('F2').Value2+$a.Worksheets('Raw Continuation').Range('F3').Value2
  check ($raw -eq ('X=1 Y=1 FCNTD: 0 NOTE='+('Z'*70000))) ($label+' preserved long raw line exactly')
  $a.Close($false)
  return $stats
 }finally{if($b){$b.Close($false)};$x.Quit()}
}
$oldPath=(Resolve-Path (Join-Path $dir '../WaferMeasurement/release-v2.0.4/SRAM_Wafer_Measurement_v2.0.4.xlsm')).Path
$newPath=(Resolve-Path (Join-Path $dir $Workbook)).Path
$old=@(MeasureImportMemory 'v2.0.4' $oldPath)
$old | ForEach-Object {Write-Output $_}
$new=@(MeasureImportMemory 'v2.1.0' $newPath)
$new | ForEach-Object {Write-Output $_}
$oldStat=$old | Where-Object {$_ -is [pscustomobject] -and $_.PSObject.Properties['PeakWorkingSetMiB']} | Select-Object -Last 1
$newStat=$new | Where-Object {$_ -is [pscustomobject] -and $_.PSObject.Properties['PeakWorkingSetMiB']} | Select-Object -Last 1
if($oldStat -and $newStat){
 Write-Output ("Peak working-set reduction percent: "+[math]::Round(100*(1-$newStat.PeakWorkingSetMiB/$oldStat.PeakWorkingSetMiB),1))
 check ($newStat.PeakWorkingSetMiB -lt $oldStat.PeakWorkingSetMiB) 'streamed record storage lowers observed full-import peak memory'
}
