$ErrorActionPreference='Stop'
$dir=$PSScriptRoot
function check($ok,$message) {if (!$ok) {throw $message}; Write-Output "PASS $message"}
$x=New-Object -ComObject Excel.Application
$x.DisplayAlerts=$false
try {
 $b=$x.Workbooks.Open((Join-Path $dir 'SRAM Wafer Measurement.xlsm'))
 $x.Visible=$true
 $s=$b.Worksheets('Config')
 check ($x.WorksheetFunction.CountA($s.Range('D5:D29')) -eq 0) 'default wafer priority is blank'
 $tempdir=New-Item -ItemType Directory -Path (Join-Path ([IO.Path]::GetTempPath()) ([guid]::NewGuid().ToString()))
 function runFiles($paths,$open=$false) {
  $script:result=$x.Run("'"+$b.Name+"'!VerifyBatch",($paths -join '|'),$tempdir.FullName,$open)
  if($script:result.StartsWith('ERROR')) {throw $script:result}
  $script:out=($script:result -split "\r?\n")[-1]
  $reports=@(Get-ChildItem $script:out -Filter '*.xlsx')
  check ($reports.Count -eq 1) 'one batch creates exactly one report file'
  $script:reportPath=$reports[0].FullName
 }
 $paths=@('01_step30.asc','25.asc','lotB.asc','01.asc') | ForEach-Object {Join-Path $dir "examples/$_"}
 runFiles $paths $true
 $a=$x.Workbooks | Where-Object FullName -eq $reportPath
 check ($null -ne $a -and @($x.Workbooks | Where-Object Path -eq $out).Count -eq 1) 'only combined report automatically opens'
 check ($a.Name -like 'DEMO.A_WT1-WT2_2lots_3pcs_TNOdata_*.xlsx') 'combined filename has six-character LOT prefix WT range lot count and total wafers'
 check ($a.Worksheets('L01_#01').Range('E5').Value2 -eq 12 -and $a.Worksheets('L02_#01').Range('D5').Value2 -eq 12) 'same wafer number in different LOT IDs stays distinct'
 check ($a.Worksheets('L01_Import Info').Range('D5').Text -eq 'DEMO.A' -and $a.Worksheets('L02_Import Info').Range('D5').Text -eq 'DEMO.B') 'complete lot metadata retained in single workbook'
 check ($a.Worksheets('L01_Records').UsedRange.Rows.Count -eq 19 -and $a.Worksheets('L02_Records').UsedRange.Rows.Count -eq 7) 'all 24 parsed records retained'
 $m=$a.Worksheets('L01_T500 WT1')
 check ($m.Range('A4').Text -eq '#01' -and $m.Range('F4').Text -eq '#25' -and $m.UsedRange.Columns.Count -eq 10) 'blank priority packs measured wafers without missing slots'
 check ($a.Worksheets('L01_T502 WT1').Range('B6').Text -eq 'Pass' -and $a.Worksheets('L01_T502 WT1').Range('D7').Text -eq '-' -and $a.Worksheets('L01_T502 WT1').Range('E7').Value2 -eq 0.58) 'VMIN statuses and conversion preserved'
 check ($a.Worksheets('L01_Import Index').Range('G2').Text -eq 'L01_T500 WT1') 'map index points to prefixed tabs'
 $names=@($a.Worksheets | ForEach-Object Name)
 check (($names[-6..-1] -join '|') -eq 'L01_Import Info|L02_Import Info|L01_Import Index|L02_Import Index|L01_Records|L02_Records') 'all lot logs grouped last'
 $a.Worksheets('L01_#01').Activate()
 check ($a.Windows(1).FreezePanes -and $a.Windows(1).SplitRow -eq 4 -and $a.Windows(1).SplitColumn -eq 4) 'prefixed wafer freezes headers and CAT'
 $a.Close($false)
 $s.Range('D8').Value2='#25'
 $s.Range('D15').Value2='#02'
 runFiles $paths[0,1,3]
 $a=$x.Workbooks.Open($reportPath)
 $m=$a.Worksheets('T500 WT1')
 check ($m.Range('A4').Text -eq '#25' -and $m.Range('F4').Text -eq '#01' -and $m.Range('B6').Value2 -eq 12 -and $m.Range('G6').Value2 -eq 12 -and $m.UsedRange.Columns.Count -eq 10) 'manual priority skips absent #02 and packs remaining measured wafers'
 $a.Close($false)
 $s.Range('D5:D29').ClearContents()
 $src=[IO.File]::ReadAllText((Join-Path $dir 'examples/01.asc'))
 $six=@()
 for($i=1;$i -le 6;$i++){
  $p=Join-Path $tempdir.FullName ("w"+$i+".asc")
  [IO.File]::WriteAllText($p,$src.Replace('WNO=01',('WNO='+$i)))
  $six+=$p
 }
 runFiles $six
 $a=$x.Workbooks.Open($reportPath)
 check ($a.Worksheets('T500 WT1').Range('U4').Text -eq '#05' -and $a.Worksheets('T500 WT1').Range('A8').Text -eq '#06') 'six maps wrap after five without spacer rows'
 $a.Close($false)
 $s.Range('A5:C56').ClearContents()
 $s.Range('A5').Value2='110'
 $p=Join-Path $tempdir.FullName 'types.asc'
 @('LOT=FAX841ABC WNO=1 STEP=1','TNO=1100 X=1 Y=1 CURRENT=999UA','TNO=110 X=1 Y=1 CURRENT=**** FCNTD: #### VMIN=****','X=2 Y=1 CURRENT=0.012MA FCNTD: 0 VMIN=580MV','X=3 Y=1 VMIN=99.99V','X=4 Y=1 VMIN=-99.99') | Set-Content $p -Encoding ascii
 runFiles @($p)
 $a=$x.Workbooks.Open($reportPath)
 $w=$a.Worksheets('#01')
 check ($w.Range('D5').Text -eq '-' -and $w.Range('E5').Text -eq '-' -and $w.Range('F5').Text -eq '-' -and $w.Range('D6').Value2 -eq 12 -and $w.Range('E6').Value2 -eq 0 -and $w.Range('F6').Value2 -eq 0.58) 'three measurement types preserve symbols and numbers by exact TNO'
 check ($w.Range('F7').Text -eq 'Pass' -and $w.Range('F8').Text -eq '-' -and $a.Name.StartsWith('FAX841_')) 'sentinel rules and six-character filename retained'
 $a.Close($false)
 $s.Range('A6').Value2='999'
 $empty=Join-Path $tempdir.FullName 'empty.asc'
 Set-Content $empty 'LOT=EMPTY WNO=25 STEP=1' -Encoding ascii
 runFiles @($p,$empty)
 $a=$x.Workbooks.Open($reportPath)
 check ($a.Worksheets('L01_Import Warnings').UsedRange.Rows.Count -eq 2 -and $a.Worksheets('L02_Import Warnings').UsedRange.Rows.Count -eq 3) 'missing TNO and empty LOT warnings coexist in one workbook'
 $a.Close($false)
 $s.Range('D5').Value2='#25'
 $s.Range('D6').Value2='#25'
 $oldCount=@(Get-ChildItem $tempdir.FullName -Directory).Count
 $x.StatusBar='Original status'
 $res=$x.Run("'"+$b.Name+"'!VerifyBatch",$p,$tempdir.FullName)
 check ($res.Contains('Repeated wafer #25') -and @(Get-ChildItem $tempdir.FullName -Directory).Count -eq $oldCount -and $x.StatusBar -eq 'Original status') 'invalid order leaves no partial report and restores status'
 $s.Range('D5:D29').ClearContents()
 $s.Range('A5:C56').ClearContents()
 $s.Range('A5').Value2='500'
 $bad=Join-Path $tempdir.FullName 'conflict.asc'
 [IO.File]::WriteAllText($bad,$src.Replace('DEMO.A','CONFLICT').Replace('CURRENT= 12 UA','CURRENT= 15 UA'))
 $res=$x.Run("'"+$b.Name+"'!VerifyBatch",((Join-Path $dir 'examples/01.asc')+'|'+$bad),$tempdir.FullName)
 check ($res.Contains('Conflicting duplicate') -and @(Get-ChildItem $tempdir.FullName -Directory).Count -eq $oldCount) 'failure in later LOT removes staging and publishes no partial combined report'

 $s.Range('A5:C56').ClearContents()
 $s.Range('A5').Value2='110'
 $sub1=Join-Path $tempdir.FullName 'sub1.asc'
 $sub2=Join-Path $tempdir.FullName 'sub2.asc'
 $sub3=Join-Path $tempdir.FullName 'sub3.asc'
 @('LOT=FAX841A WNO=1 STEP=2','TNO=110 X=1 Y=1 CURRENT=10UA') | Set-Content $sub1 -Encoding ascii
 @('LOT=FAX841B WNO=1 STEP=2','TNO=110 X=1 Y=1 CURRENT=10UA','X=2 Y=1 CURRENT=20UA') | Set-Content $sub2 -Encoding ascii
 @('LOT=FAX841C WNO=1 STEP=30','TNO=110 X=1 Y=1 CURRENT=30UA') | Set-Content $sub3 -Encoding ascii
 runFiles @($sub3,$sub1,$sub2)
 $a=$x.Workbooks.Open($reportPath)
 $w=$a.Worksheets('#01')
 check (@($a.Worksheets | Where-Object Name -like 'L*_*').Count -eq 0 -and $a.Name -like 'FAX841_WT1-WT2_1pcs_*') 'same six-character LOT merges sublots without L prefixes or duplicate wafer count'
 check ($w.Range('E5').Value2 -eq 10 -and $w.Range('E6').Value2 -eq 20 -and $w.Range('F5').Value2 -eq 30 -and $w.Range('F6').Value2 -eq $null) 'duplicate STEP sublots merge records while distinct STEP ranks WT once'
 check ($a.Worksheets('Records').UsedRange.Rows.Count -eq 5 -and $a.Worksheets('Import Info').Range('D5').Text -eq 'FAX841A' -and $a.Worksheets('Import Info').Range('D6').Text -eq 'FAX841B') 'raw occurrences and original sublot IDs retained'
 $a.Close($false)

 $s.Range('A5:C56').ClearContents()
 $s.Range('A5').Value2='110'
 $diagFile=Join-Path $tempdir.FullName 'diagnostic.asc'
 @('LOT=FAX841A WNO=1 STEP=1','TNO=110 X=1 Y=1 VMIN=INVALID') | Set-Content $diagFile -Encoding ascii
 $res=$x.Run("'"+$b.Name+"'!VerifyBatch",$diagFile,$tempdir.FullName)
 check ($res.Contains('Error code:') -and $res -match 'VBA line: [1-9][0-9]+' -and $res.Contains('ASC line: 2 / TNO: 110') -and $res.Contains($diagFile)) 'parse errors include numeric code numbered VBA line source ASC line and TNO'
 $log=$b.Worksheets('Error Log')
 $last=$log.UsedRange.Rows.Count
 check ($log.Cells.Item($last,3).Text -eq 'parseLine' -and $log.Cells.Item($last,7).Text -eq '2' -and $log.Cells.Item($last,10).Text.Contains('VMIN=INVALID')) 'persistent workbook error log retains original failure context'
 check ((Test-Path (Join-Path $env:TEMP 'SRAM_Wafer_Measurement_Error.log')) -and $res.Contains('Error log:')) 'text error log created in user temp folder'
 $missingParent=Join-Path $tempdir.FullName 'not-created/parent'
 $res=$x.Run("'"+$b.Name+"'!VerifyBatch",(Join-Path $dir 'examples/01.asc'),$missingParent)
 check ($res.Contains('Error code: 76 ') -and $res.Contains('Create output folder:') -and $res.Contains('Procedure: RunBatch')) 'native file-system error code survives cleanup and reaches caller'
 $s.Range('A5').Value2='500'
 runFiles @((Join-Path $dir 'examples/01.asc'))
 check ($result.Contains('1 report /')) 'import can succeed after diagnostic failures'

 $module=$b.VBProject.VBComponents.Item('Measurement').CodeModule
 $originalCode=$module.Lines(1,$module.CountOfLines)
 $faultCode=[regex]::Replace($originalCode,'(?m)^(\d+)\s+combined\.SaveAs[^
]*','$1 Err.Raise 1004, "Excel.Application", "Application-defined or object-defined error"')
 try {
  $module.DeleteLines(1,$module.CountOfLines)
  $module.AddFromString($faultCode)
  $res=$x.Run("'"+$b.Name+"'!VerifyBatch",(Join-Path $dir 'examples/01.asc'),$tempdir.FullName)
  check ($res.Contains('Error code: 1004 (0x3EC)') -and $res.Contains('Stage: Save combined report:') -and $res.Contains('Source: Excel.Application') -and $res -match 'VBA line: [1-9][0-9]+') 'injected Excel 1004 returns original code procedure numbered line and save path'
 } finally {
  $module.DeleteLines(1,$module.CountOfLines)
  $module.AddFromString($originalCode)
 }

} finally {if ($a) {try {$a.Close($false)} catch {}};if($b){$b.Close($false)};$x.Quit()}

