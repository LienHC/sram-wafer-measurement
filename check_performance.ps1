param([string]$Workbook='SRAM_Wafer_Measurement_v2.8.1.xlsm',[string]$Label='optimized',[int]$Repeats=2)
$ErrorActionPreference='Stop'
$dir=$PSScriptRoot
$testDir=Join-Path $dir 'performance-work'
$null=New-Item -ItemType Directory $testDir -Force
$files=@()
for($w=1;$w -le 3;$w++){
 for($step=1;$step -le 2;$step++){
  $asc=Join-Path $testDir ("wafer${w}_${step}.asc");$files+=$asc
  $writer=[IO.StreamWriter]::new($asc,$false,[Text.Encoding]::ASCII)
  try{
   $writer.WriteLine("LOT=DEMO.P WNO=$w STEP=$step")
   foreach($t in 110..115){
    $writer.WriteLine("TNO=$t")
    for($y=0;$y -lt 20;$y++){for($cx=0;$cx -lt 30;$cx++){
     $v=$w+$step+$cx+$y
     if($t%3 -eq 0){$record="CURRENT=$v"+'UA'}elseif($t%3 -eq 1){$record="FCNTD: $v"}else{$record="VMIN="+($v/1000.0)+'V'}
     $writer.WriteLine("X=$cx Y=$y $record")
    }}
   }
  }finally{$writer.Dispose()}
 }
}
$x=New-Object -ComObject Excel.Application;$x.DisplayAlerts=$false
try{
 $path=if([IO.Path]::IsPathRooted($Workbook)){$Workbook}else{Join-Path $dir $Workbook}
 $b=$x.Workbooks.Open($path,0)
 $module=$b.VBProject.VBComponents.Item('Measurement').CodeModule
 $code=$module.Lines(1,$module.CountOfLines)
 $code=$code.Replace('Option Explicit',"Option Explicit`nPublic perfList As Double, perfMaps As Double, perfStarted As Double")
 $listCall=if($code.Contains('createItemLists b, cfg, columns, present, nwt, lot')){'createItemLists b, cfg, columns, present, nwt, lot'}else{'createItemLists b, cfg, columns, present, chips, values, lot'}
 $code=$code.Replace($listCall,"perfStarted = Timer`n    $listCall`n    perfList = perfList + Timer - perfStarted`n    perfStarted = Timer")
 $code=$code.Replace('info.Range("A4:E"', 'perfMaps = perfMaps + Timer - perfStarted'+"`n    info.Range("+'"A4:E"')
 $module.DeleteLines(1,$module.CountOfLines);$module.AddFromString($code)
 $module.AddFromString("Public Function PerfMetrics() As String`nPerfMetrics = CStr(perfList) & `" / `" & CStr(perfMaps)`nperfList=0:perfMaps=0`nEnd Function")
 $cfg=$b.Worksheets('Config');$cfg.Range('A5:D56').ClearContents()
 for($i=0;$i -lt 6;$i++){$cfg.Cells.Item($i+5,1).Value2=110+$i}
 $times=@()
 for($run=1;$run -le $Repeats;$run++){
  $clock=[Diagnostics.Stopwatch]::StartNew()
  $result=$x.Run("'"+$b.Name+"'!VerifyBatch",($files -join '|'),$testDir,$false,65536)
  $clock.Stop();if($result.StartsWith('ERROR')){throw $result}
  $metrics=$x.Run("'"+$b.Name+"'!PerfMetrics")
  $folder=($result -split "\r?\n")[-1]
  Copy-Item (Get-ChildItem $folder -Filter *.xlsx).FullName (Join-Path $testDir ($Label+'.xlsx')) -Force
  $times+=$clock.Elapsed.TotalSeconds
  Write-Output ("$Label run $run total="+$clock.Elapsed.TotalSeconds.ToString('F3')+' s | List / Maps='+$metrics+' s | 21600 source records, 3 wafers, 2 WT, 6 TNO')
 }
 Write-Output ($Label+' average='+($times | Measure-Object -Average).Average.ToString('F3')+' s')
}finally{if($b){$b.Close($false)};$x.Quit()}
