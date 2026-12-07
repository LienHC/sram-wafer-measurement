param([string]$Workbook='SRAM_Wafer_Measurement_v2.8.1.xlsm')
$ErrorActionPreference='Stop'
$dir=$PSScriptRoot
function check($ok,$message){if(!$ok){throw $message};Write-Output "PASS $message"}
$testDir=New-Item -ItemType Directory -Path (Join-Path ([IO.Path]::GetTempPath()) ([guid]::NewGuid().ToString()))
$one=Join-Path $testDir.FullName 'one.asc'
$writer=[IO.StreamWriter]::new($one,$false,[Text.Encoding]::ASCII)
try{
 $writer.WriteLine('LOT=FAX841A WNO=1 STEP=1')
 $writer.WriteLine('TNO=110')
 for($i=1;$i -le 4100;$i++){$writer.WriteLine('X=1 Y=1 FCNTD: 0')}
 $writer.WriteLine('X=1 Y=1 FCNTD: 0 NOTE='+('Z'*70000))
}finally{$writer.Dispose()}
$two=Join-Path $testDir.FullName 'two.asc'
@('LOT=OTHER1A WNO=2 STEP=1','TNO=110 X=1 Y=1 FCNTD: 3') | Set-Content $two -Encoding ascii
$x=New-Object -ComObject Excel.Application
$x.DisplayAlerts=$false
try{
 $tool=$x.Workbooks.Open((Join-Path $dir $Workbook))
 $x.Visible=$true
 $tool.Worksheets('Config').Range('A5:D56').ClearContents()
 $tool.Worksheets('Config').Range('A5').Value2='110'
 $module=$tool.VBProject.VBComponents.Item('Measurement').CodeModule
 $original=$module.Lines(1,$module.CountOfLines)
 $limited=$original -replace '(?i)rowLimit = sh\.Rows\.Count','rowLimit = Application.Min(2001, sh.Rows.Count)'
 check ($limited -ne $original) 'test-only row limit injection applied'
 $module.DeleteLines(1,$module.CountOfLines);$module.AddFromString($limited)
 $res=$x.Run("'"+$tool.Name+"'!VerifyBatch",("$one|$two"),$testDir.FullName,$false,65536)
 check (!$res.StartsWith('ERROR')) 'combined multi-LOT import succeeds when test row limit forces three Records pages'
 $out=($res -split "\r?\n")[-1]
 $reports=@(Get-ChildItem $out -Filter '*.xlsx')
 check ($reports.Count -eq 1) 'all source pages remain in one output file'
 $a=$x.Workbooks.Open($reports[0].FullName)
 Write-Output (@($a.Worksheets | ForEach-Object Name) -join '|')
 check ($a.Worksheets('L01_Records').UsedRange.Rows.Count -eq 2001 -and $a.Worksheets('L01_Records 2').UsedRange.Rows.Count -eq 2001 -and $a.Worksheets('L01_Records 3').UsedRange.Rows.Count -eq 102) 'integrated writer repeats headings on all pages and retains final partial page'
 check ($a.Worksheets('L01_Raw Continuation').Range('G2').Text -eq 'L01_Records 3' -and $a.Worksheets('L01_Raw Continuation').Range('A2').Value2 -eq 102) 'raw continuation links updated after LOT prefixing'
 $a.Worksheets('L01_Records 3').Activate()
 check ($a.Windows(1).FreezePanes -and $a.Windows(1).SplitRow -eq 1) 'continuation page heading remains frozen after save and reopen'
 $names=@($a.Worksheets | ForEach-Object Name)
 $tail=$names[-5..-1] -join '|'
 check ($tail -eq 'L01_Records|L01_Records 2|L01_Records 3|L02_Records|L01_Raw Continuation') 'all Records pages and raw continuations sort after wafer and map pages'
}finally{if($a){$a.Close($false)};if($tool){$tool.Close($false)};$x.Quit()}
