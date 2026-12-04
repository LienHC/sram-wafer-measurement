$ErrorActionPreference='Stop'
$dir=$PSScriptRoot
$output=(Get-ChildItem $dir -Directory -Filter 'Wafer Report *' | Sort-Object LastWriteTime -Descending | Select-Object -First 1).FullName
function check($ok,$message) {if (!$ok) {throw $message}; Write-Output "PASS $message"}
$x=New-Object -ComObject Excel.Application
$x.DisplayAlerts=$false
try {
 $b=$x.Workbooks.Open((Join-Path $dir 'SRAM Wafer Measurement.xlsm'))
 $a=$x.Workbooks.Open((Get-ChildItem $output -Filter '*DEMO.A.xlsx').FullName)
 $s=$a.Worksheets('#01')
 check ($s.Range('C5').Value2 -eq 12) '0.012 mA and 12 uA merge to 12 uA'
 check ($s.Range('D5').Value2 -eq 0 -and $null -eq $s.Range('D6').Value2) 'measured zero differs from missing chip measurement'
 check ($s.Range('E5').Value2 -eq 99.99 -and $s.Range('E6').Value2 -eq -99.99 -and $s.Range('E7').Value2 -eq 0.8) 'direct non-DC scalar and both sentinels'
 check ($s.Range('E5').DisplayFormat.Interior.Color -eq 16247773 -and $s.Range('E6').DisplayFormat.Interior.Color -eq 14277081) 'sentinel fills are light blue and gray'
 check ($a.Worksheets('Records').UsedRange.Rows.Count -eq 19) 'all 18 raw occurrences including duplicates retained; TNO 5000 excluded'
 $info=$a.Worksheets('Import Info')
 check ($info.Range('C5').Value2 -eq 'WTT2' -and $info.Range('B6').Value2 -eq 'WT2' -and $info.Range('A7').Value2 -eq '#25') 'LOT metadata sorted by wafer and WT'
 check ($info.Range('A1').HorizontalAlignment -eq -4108 -and $s.Range('C5').HorizontalAlignment -eq -4108 -and $info.Range('A1').MergeCells) 'centered title and wafer measurements'
 check ((@($a.Worksheets | Where-Object Name -like '#*' | ForEach-Object Name) -join ',') -eq '#01,#25') 'two-wafer lot has exactly #01 and #25'
 $m=$a.Worksheets('T500 WT1')
 check ($m.Range('B6').Value2 -eq 12 -and $m.Range('Z26').Value2 -eq 12) 'wafer 01 and 25 mapped at opposite corners of 5 by 5 layout'
 check ($null -eq $s.Range('B2').Value2 -and $null -eq $m.Range('D2').Value2) 'no Low or Mid controls'
 check ($s.Range('C4').Value2 -eq 500 -and $s.Range('C4').Comment.Text() -eq 'ISB example') 'numeric TNO header with item name note'
 check ($s.Range('I5').Value2 -eq 2 -and $s.Range('J5').Value2 -eq 3 -and $null -eq $s.Range('I6').Value2) 'CATLST decoded separately by WT and chip'
 $a.Close($false)
 $a=$x.Workbooks.Open((Get-ChildItem $output -Filter '*DEMO.B.xlsx').FullName)
 check ((@($a.Worksheets | Where-Object Name -like '#*' | ForEach-Object Name) -join ',') -eq '#01') 'single-wafer lot has exactly #01' 
 $a.Close($false)
 $s=$b.Worksheets('Config')
 $s.Cells.Item(5,3)='mA'
 $tempdir=New-Item -ItemType Directory -Path (Join-Path ([IO.Path]::GetTempPath()) ([guid]::NewGuid().ToString()))
 $path=Join-Path $dir 'examples/01.asc'
 $result=$x.Run("'"+$b.Name+"'!VerifyBatch",$path,$tempdir.FullName)
 $a=$x.Workbooks.Open((Get-ChildItem $tempdir.FullName -Recurse -Filter '*.xlsx').FullName)
 check ($a.Worksheets('#01').Range('C5').Value2 -eq 0.012) 'editable Config changes unit to mA'
 $a.Close($false)
 $src=[IO.File]::ReadAllText($path)
 $bad=Join-Path $tempdir.FullName 'bad.asc'
 foreach($pair in @(@('X=2 Y=3 CURRENT: 12 UA','X=2 Y=3 CURRENT: 15 UA'),@('X=2 Y=3 CURRENT: 12 UA','X=2 Y=3 TNO=501 CURRENT: 12 UA'),@('STEP=WTT2','STEP=WTT2 WNO=01'+[Environment]::NewLine+'WNO=02'))) {
  [IO.File]::WriteAllText($bad,$src.Replace($pair[0],($pair[1..($pair.Length-1)] -join '')))
  $failed=$false
  $errMsg=$x.Run("'"+$b.Name+"'!VerifyBatch",$bad,$tempdir.FullName)
  $failed=$errMsg.StartsWith("ERROR ") -and $errMsg.Contains($bad)
  check ($failed -and @(Get-ChildItem $tempdir.FullName -Directory).Count -eq 1) ("reject invalid input without partial report: "+$pair[0]+" -> "+$pair[1])
 }
 $partial=Join-Path $tempdir.FullName 'partial.asc'
 $empty=Join-Path $tempdir.FullName 'empty.asc'
 [IO.File]::WriteAllText($partial,$src.Replace('TNO=501','TNO=5010'))
 [IO.File]::WriteAllText($empty,"LOT=EMPTY WNO=25 STEP=WTT2")
 $result=$x.Run("'"+$b.Name+"'!VerifyBatch",("$partial|$empty"),$tempdir.FullName)
 check ($result.Contains('4 skipped file-TNO pairs')) 'mixed batch reports four skipped pairs'
 $out=($result -split "\r?\n")[-1]
 $a=$x.Workbooks.Open((Get-ChildItem $out -Filter '*DEMO.A.xlsx').FullName)
 check ($a.Worksheets('Import Warnings').Range('D2').Value2 -eq 501 -and $a.Worksheets('#01').Range('D5').Value2 -eq 99.99 -and $a.Worksheets('Import Index').Range('F3').Value2 -eq 4) 'missing TNO skipped; later Vmin data and index shift together'
 check (@($a.Worksheets | Where-Object Name -eq 'T501 WT1').Count -eq 0) 'missing TNO has no empty map'
 $a.Close($false)
 $a=$x.Workbooks.Open((Get-ChildItem $out -Filter '*EMPTY.xlsx').FullName)
 check ($a.Worksheets.Count -eq 4 -and $a.Worksheets('Import Warnings').UsedRange.Rows.Count -eq 4 -and $a.Worksheets('Import Info').Range('A5').Value2 -eq '#25') 'zero-match lot retains file metadata and warnings only alongside empty index and records'
 $a.Close($false)
 $result=$x.Run("'"+$b.Name+"'!VerifyBatch",("$partial|"+(Join-Path $dir 'examples/25.asc')),$tempdir.FullName)
 $out=($result -split "\r?\n")[-1]
 $a=$x.Workbooks.Open((Get-ChildItem $out -Filter '*.xlsx').FullName)
 check ($null -eq $a.Worksheets('#01').Range('D5').Value2 -and $null -ne $a.Worksheets('#25').Range('D5').Value2 -and $a.Worksheets('#25').Range('D5').Value2 -eq 0) 'same TNO missing on one wafer remains blank while measured zero survives on another'
 $a.Close($false)

} finally {if ($b) {$b.Close($false)}; $x.Quit()}
