$ErrorActionPreference='Stop'
$dir=$PSScriptRoot
$output=(Get-ChildItem $dir -Directory -Filter 'Wafer Report *' | Sort-Object LastWriteTime -Descending | Select-Object -First 1).FullName
function check($ok,$message) {if (!$ok) {throw $message}; Write-Output "PASS $message"}
$x=New-Object -ComObject Excel.Application
$x.DisplayAlerts=$false
try {
 $b=$x.Workbooks.Open((Join-Path $dir 'SRAM Wafer Measurement.xlsm'))
 $a=$x.Workbooks.Open((Get-ChildItem $output -Filter 'DEMO.A_*.xlsx').FullName)
 $s=$a.Worksheets('#01')
 check ($s.Range('E5').Value2 -eq 12) '0.012 mA and 12 uA merge to 12 uA'
 check ($s.Range('F5').Value2 -eq 0 -and $null -eq $s.Range('E6').Value2) 'measured zero differs from missing chip measurement'
 check ($s.Range('G5').Value2 -eq 'Pass' -and $s.Range('G6').Value2 -eq '-' -and $s.Range('G7').Value2 -eq 0.58) 'direct non-DC scalar and both sentinels'
 check ($s.Range('G5').DisplayFormat.Interior.Color -eq 16247773 -and $s.Range('G6').DisplayFormat.Interior.Color -eq 14277081) 'sentinel fills are light blue and gray'
 check ($a.Worksheets('Records').UsedRange.Rows.Count -eq 19) 'all 18 raw occurrences including duplicates retained; TNO 5000 excluded'
 check ($s.Range('G7').Text -eq '0.58' -and $a.Worksheets('T502 WT1').Range('E7').Value2 -eq 0.58) '580.0MV saved as numeric 0.58 volts on wafer and map'
 $info=$a.Worksheets('Import Info')
 check ($info.Range('C5').Value2 -eq 'WTT2' -and $info.Range('B6').Value2 -eq 'WT2' -and $info.Range('A7').Value2 -eq '#25') 'LOT metadata sorted by wafer and WT'
 check ($info.Range('A1').HorizontalAlignment -eq -4108 -and $s.Range('E5').HorizontalAlignment -eq -4108 -and $info.Range('A1').MergeCells) 'centered title and wafer measurements'
 check ((@($a.Worksheets | Where-Object Name -like '#*' | ForEach-Object Name) -join ',') -eq '#01,#25') 'two-wafer lot has exactly #01 and #25'
 $m=$a.Worksheets('T500 WT1')
 check ($m.Range('B6').Value2 -eq 12 -and $m.Range('V22').Value2 -eq 12) 'wafer 01 and 25 mapped at adjacent compact maps'
 check ($null -eq $s.Range('B2').Value2 -and $null -eq $m.Range('D2').Value2) 'no Low or Mid controls'
 check ($s.Range('E4').Value2 -eq 500 -and $s.Range('E4').Comment.Text() -eq 'ISB example') 'numeric TNO header with item name note'
 check ($s.Range('C5').Value2 -eq 2 -and $s.Range('D5').Value2 -eq 3 -and $null -eq $s.Range('C6').Value2) 'CATLST decoded separately by WT and chip'
 $a.Close($false)
 $a=$x.Workbooks.Open((Get-ChildItem $output -Filter 'DEMO.B_*.xlsx').FullName)
 check ((@($a.Worksheets | Where-Object Name -like '#*' | ForEach-Object Name) -join ',') -eq '#01') 'single-wafer lot has exactly #01' 
 $a.Close($false)
 $s=$b.Worksheets('Config')
 check ($s.Range('A4').Text -eq 'TNO' -and $s.Range('B4').Text -eq 'Unit' -and $s.Range('C4').Text -eq 'Item name' -and $s.Range('D4').Text -eq 'Map borders' -and $s.Columns.Item(3).ColumnWidth -eq 120) 'three-column Config with Item name width 120'
 $btn=$s.Buttons().Item(1)
 check ($btn.Top -ge $s.Range('A3').Top -and ($btn.Top+$btn.Height) -le $s.Range('A4').Top -and $btn.OnAction -like '*ImportAndAnalyze') 'bound import button fits above the table'
 $s.Cells.Item(5,2)='mA'
 $tempdir=New-Item -ItemType Directory -Path (Join-Path ([IO.Path]::GetTempPath()) ([guid]::NewGuid().ToString()))
 $path=Join-Path $dir 'examples/01.asc'
 $result=$x.Run("'"+$b.Name+"'!VerifyBatch",$path,$tempdir.FullName)
 $a=$x.Workbooks.Open((Get-ChildItem $tempdir.FullName -Recurse -Filter '*.xlsx').FullName)
 check ($a.Worksheets('#01').Range('D5').Value2 -eq 0.012) 'editable Config changes unit to mA'
 $a.Close($false)
 $src=[IO.File]::ReadAllText($path)
 $bad=Join-Path $tempdir.FullName 'bad.asc'
 foreach($pair in @(@('X=2 Y=3 CURRENT= 12 UA','X=2 Y=3 CURRENT= 15 UA'),@('X=2 Y=3 CURRENT= 12 UA','X=2 Y=3 TNO=501 CURRENT= 12 UA'),@('STEP=WTT2','STEP=WTT2 WNO=01'+[Environment]::NewLine+'WNO=02'))) {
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
 $a=$x.Workbooks.Open((Get-ChildItem $out -Filter 'DEMO.A_*.xlsx').FullName)
 check ($a.Worksheets('Import Warnings').Range('D2').Value2 -eq 501 -and $a.Worksheets('#01').Range('E5').Value2 -eq 'Pass' -and $a.Worksheets('Import Index').Range('F3').Value2 -eq 5) 'missing TNO skipped; later Vmin data and index shift together'
 check (@($a.Worksheets | Where-Object Name -eq 'T501 WT1').Count -eq 0) 'missing TNO has no empty map'
 $a.Close($false)
 $a=$x.Workbooks.Open((Get-ChildItem $out -Filter 'EMPTY_*.xlsx').FullName)
 check ($a.Worksheets.Count -eq 4 -and $a.Worksheets('Import Warnings').UsedRange.Rows.Count -eq 4 -and $a.Worksheets('Import Info').Range('A5').Value2 -eq '#25') 'zero-match lot retains file metadata and warnings only alongside empty index and records'
 $a.Close($false)
 $result=$x.Run("'"+$b.Name+"'!VerifyBatch",("$partial|"+(Join-Path $dir 'examples/25.asc')),$tempdir.FullName)
 $out=($result -split "\r?\n")[-1]
 $a=$x.Workbooks.Open((Get-ChildItem $out -Filter '*.xlsx').FullName)
 check ($null -eq $a.Worksheets('#01').Range('E5').Value2 -and $null -ne $a.Worksheets('#25').Range('E5').Value2 -and $a.Worksheets('#25').Range('E5').Value2 -eq 0) 'same TNO missing on one wafer remains blank while measured zero survives on another'
 $a.Close($false)

 $s.Range('A56').Value2='501'
 $s.Range('C6').ClearContents()
 $result=$x.Run("'"+$b.Name+"'!VerifyBatch",$path,$tempdir.FullName)
 $out=($result -split "\r?\n")[-1]
 $a=$x.Workbooks.Open((Get-ChildItem $out -Filter '*.xlsx').FullName)
 check ($a.Worksheets('Import Index').UsedRange.Rows.Count -eq 4 -and $null -eq $a.Worksheets('#01').Range('E4').Comment -and $a.Worksheets('#01').Range('E4').Value2 -eq 501) 'row 56 duplicate with optional blank names keeps one numeric TNO'
 $a.Close($false)
 $s.Range('C56').Value2='Named at row 56'
 $result=$x.Run("'"+$b.Name+"'!VerifyBatch",$path,$tempdir.FullName)
 $out=($result -split "\r?\n")[-1]
 $a=$x.Workbooks.Open((Get-ChildItem $out -Filter '*.xlsx').FullName)
 check ($a.Worksheets('#01').Range('E4').Comment.Text() -eq 'Named at row 56') 'compatible duplicate supplies missing item name'
 $a.Close($false)
 $s.Range('C6').Value2='Different name'
 $result=$x.Run("'"+$b.Name+"'!VerifyBatch",$path,$tempdir.FullName)
 check (!$result.StartsWith('ERROR')) 'different descriptions never block import'
 $s.Range('A56').Value2='500'
 $s.Range('B56').Value2='uA'
 $result=$x.Run("'"+$b.Name+"'!VerifyBatch",$path,$tempdir.FullName)
 check ($result.Contains('TNO 500: conflicting CURRENT units in Config rows 5 and 56')) 'incompatible definitions identify the original row'

 $s.Range('A5:C56').ClearContents()
 $s.Range('A5').Value2='110'
 $raw110=Join-Path $tempdir.FullName '110.asc'
 [IO.File]::WriteAllText($raw110,"LOT=FAX841TEST WNO=1 STEP=1`nTNO= 1100 X=1 Y=1 CURRENT= 999 UA`nTNO= 110 X=1 Y=1 OTHER=456 CURRENT=0.1 MA FCNTD: 0 VMIN= -99.99V`nX=2 Y=1 VMIN=99990 mV VDD=0.8`nRESULT=123")
 $result=$x.Run("'"+$b.Name+"'!VerifyBatch",$raw110,$tempdir.FullName)
 $out=($result -split "\r?\n")[-1]
 $a=$x.Workbooks.Open((Get-ChildItem $out -Filter '*.xlsx').FullName)
 $w=$a.Worksheets('#01')
 check ($w.Range('D5').Value2 -eq 100 -and $w.Range('E5').Value2 -eq 0 -and $w.Range('F5').Value2 -eq '-' -and $w.Range('F6').Value2 -eq 'Pass') 'TNO 110 alone selects all three raw measurements and excludes 1100'
 check ($a.Worksheets('Records').UsedRange.Rows.Count -eq 5 -and $a.Worksheets('T110 WT1 VMIN').Name -eq 'T110 WT1 VMIN') 'unrelated numeric fields ignored and mixed measurements have independent maps'
 $map=$a.Worksheets('T110 WT1 VMIN')
 check ($map.Range('A1').Text.StartsWith('FAX841 /') -and $map.Range('B6').Borders.Item(7).LineStyle -eq 1 -and $map.Range('B6').Text -eq '-' -and $map.Range('C6').Text -eq 'Pass') 'six-character map title, chip borders and VMIN statuses'
 check ($w.Range('C4').Text -eq 'CAT' -and $w.Range('D3').Text -eq 'uA' -and $w.Range('E3').Text -eq '' -and $w.Range('F3').Text -eq '') 'CAT starts in C and row 3 contains only current units'
 $a.Close($false)

 $s.Range('A5:C56').ClearContents()
 $s.Range('A5').Value2='502'
 $paths=@()
 for($wno=1;$wno -le 6;$wno++){
  $f=Join-Path $tempdir.FullName ("wafer"+$wno+".asc")
  [IO.File]::WriteAllText($f,$src.Replace('WNO=01',('WNO='+$wno)))
  $paths+=$f
 }
 $result=$x.Run("'"+$b.Name+"'!VerifyBatch",($paths -join '|'),$tempdir.FullName)
 $out=($result -split "\r?\n")[-1]
 $a=$x.Workbooks.Open((Get-ChildItem $out -Filter '*.xlsx').FullName)
 $m=$a.Worksheets('T502 WT1')
 check ($m.Range('U4').Text -eq '#05' -and $m.Range('A8').Text -eq '#06' -and $m.UsedRange.Columns.Count -eq 25 -and $m.UsedRange.Rows.Count -eq 11) 'six measured wafers wrap after five with no spacer rows or columns'
 $a.Close($false)

 check ($b.Worksheets('Config').Range('A1').MergeArea.Columns.Count -eq 4 -and $b.Worksheets('Config').Range('A2').MergeArea.Columns.Count -eq 4 -and $b.Worksheets('Config').Buttons().Item(2).OnAction -like '*SortOpenMaps') 'Config title rows span A:D and Sort Maps button is bound'
 $a=$x.Workbooks.Add(-4167)
 $a.Worksheets(1).Name='Import Info'
 foreach($name in @('T110 WT2','T9 WT3','T110 WT1 VMIN','T9 WT1','T110 WT1 FCNTD')) { $z=$a.Worksheets.Add(); $z.Name=$name }
 $count=$x.Run("'"+$b.Name+"'!SortMapSheets",$a)
 $names=@($a.Worksheets | ForEach-Object Name)
 check ($count -eq 5 -and ($names -join '|') -eq 'T9 WT1|T9 WT3|T110 WT1 FCNTD|T110 WT1 VMIN|T110 WT2|Import Info') 'numeric TNO and WT sort places metadata last'
 $a.Close($false)

 $x.StatusBar='Original status'
 $x.DisplayStatusBar=$false
 $result=$x.Run("'"+$b.Name+"'!VerifyBatch",$path,$tempdir.FullName)
 check ($result -match 'Elapsed time: \d{2}:\d{2}:\d{2}' -and $x.StatusBar -eq 'Original status' -and !$x.DisplayStatusBar) 'completion includes elapsed time and restores original status bar'
 $out=($result -split "\r?\n")[-1]
 $a=$x.Workbooks.Open((Get-ChildItem $out -Filter '*.xlsx').FullName)
 $names=@($a.Worksheets | ForEach-Object Name)
 check (($names[-3..-1] -join '|') -eq 'Import Info|Import Index|Records' -and $names[0] -eq '#01') 'generated workbook opens on wafer data with log tabs last'
 $a.Close($false)
 $result=$x.Run("'"+$b.Name+"'!VerifyBatch",(Join-Path $tempdir.FullName 'missing.asc'),$tempdir.FullName)
 check ($result.StartsWith('ERROR') -and $x.StatusBar -eq 'Original status' -and !$x.DisplayStatusBar) 'failure restores status bar and releases import guard'

 $s.Range('A5:C56').ClearContents()
 $s.Range('A5').Value2='502'
 $files=@((Join-Path $dir 'examples/01.asc'),(Join-Path $dir 'examples/01_step30.asc'),(Join-Path $dir 'examples/25.asc'),(Join-Path $dir 'examples/lotB.asc'))
 $result=$x.Run("'"+$b.Name+"'!VerifyBatch",($files -join '|'),$tempdir.FullName,$true)
 $out=($result -split "\r?\n")[-1]
 $today=Get-Date -Format yyyyMMdd
 $nameA="DEMO.A_WT1-WT2_2pcs_TNOdata_"+$today+".xlsx"
 $nameB="DEMO.B_WT1_1pcs_TNOdata_"+$today+".xlsx"
 check ((Test-Path (Join-Path $out $nameA)) -and (Test-Path (Join-Path $out $nameB))) 'filenames include full lot, observed WT range, unique measured wafer count and current date'
 $opened=@($x.Workbooks | Where-Object {$_.Path -eq $out})
 check (($opened.Count -eq 2) -and (($opened | ForEach-Object Name) -contains $nameA)) 'both completed LOT reports automatically open from final destination'
 foreach($report in $opened) {$report.Close($false)}

 $a=$x.Workbooks.Open((Get-ChildItem $output -Filter 'DEMO.A_*.xlsx').FullName)
 $a.Worksheets('#01').Activate()
 check ($a.Windows(1).FreezePanes -and $a.Windows(1).SplitRow -eq 4 -and $a.Windows(1).SplitColumn -eq 4) 'wafer freezes four header rows and X Y plus both WT CAT columns'
 $a.Worksheets('T500 WT1').Activate()
 check ($a.Windows(1).FreezePanes -and $a.Windows(1).SplitRow -eq 1 -and $a.Windows(1).SplitColumn -eq 0) 'map keeps title row visible'
 $a.Worksheets('Import Info').Activate()
 check ($a.Windows(1).FreezePanes -and $a.Windows(1).SplitRow -eq 4) 'import info freezes summary and table header'
 $a.Worksheets('Records').Activate()
 check ($a.Windows(1).FreezePanes -and $a.Windows(1).SplitRow -eq 1) 'records freezes column headings after reopening'
 $a.Close($false)

 $s.Range('A5:C56').ClearContents()
 $s.Range('A5').Value2='502'
 $long1=Join-Path $tempdir.FullName 'long1.asc'
 $long2=Join-Path $tempdir.FullName 'long2.asc'
 [IO.File]::WriteAllText($long1,$src.Replace('DEMO.A','FAX841ABC'))
 [IO.File]::WriteAllText($long2,$src.Replace('DEMO.A','FAX841XYZ'))
 $result=$x.Run("'"+$b.Name+"'!VerifyBatch",("$long1|$long2"),$tempdir.FullName)
 $out=($result -split "\r?\n")[-1]
 $names=@(Get-ChildItem $out -Filter '*.xlsx' | ForEach-Object Name)
 check ($names.Count -eq 2 -and @($names | Where-Object {$_ -notlike 'FAX841_WT1_1pcs_TNOdata_*.xlsx' -or $_ -match 'ABC|XYZ'}).Count -eq 0) 'filenames use six-character LOT prefixes and same-prefix LOTs receive distinct suffixes'

 $s.Range('A5:C56').ClearContents()
 $s.Range('A5').Value2='502'
 $s.Range('D5').Value2='#25'
 $s.Range('D29').Value2='#01'
 $result=$x.Run("'"+$b.Name+"'!VerifyBatch",((Join-Path $dir 'examples/01.asc')+'|'+(Join-Path $dir 'examples/25.asc')),$tempdir.FullName)
 $out=($result -split "\r?\n")[-1]
 $a=$x.Workbooks.Open((Get-ChildItem $out -Filter '*.xlsx').FullName)
 $m=$a.Worksheets('T502 WT1')
 check ($m.Range('A4').Text -eq '#25' -and $m.Range('U20').Text -eq '#01' -and $null -eq $m.Range('F4').Value2 -and $m.Range('B6').Text -eq 'Pass' -and $m.Range('V22').Text -eq 'Pass') 'custom #25 first and #01 last positions in five-by-five map with missing wafers blank'
 $a.Close($false)
 $s.Range('D6').Value2='#25'
 $result=$x.Run("'"+$b.Name+"'!VerifyBatch",$path,$tempdir.FullName)
 check ($result.Contains('Repeated wafer #25') -and $result.Contains('Config row 6')) 'duplicate custom wafer positions identify Config row'

 for($n=1;$n -le 25;$n++) {$s.Cells.Item($n+4,4).Value2=('#'+$n.ToString('00'))}
 $s.Range('A5:C56').ClearContents()
 $s.Range('A5').Value2='110'
 $symbolFile=Join-Path $tempdir.FullName 'symbols.asc'
 [IO.File]::WriteAllText($symbolFile,"LOT=SYMBOL WNO=1 STEP=1`nTNO=110 X=1 Y=1 CURRENT=****`nX=2 Y=1 CURRENT=**** UA`nX=3 Y=1 CURRENT=----`nX=4 Y=1 CURRENT=0.012 MA`nX=5 Y=1 CURRENT=0 UA`nX=6 Y=1 CURRENT=-2.5 UA`nX=7 Y=1 CURRENT=####")
 $result=$x.Run("'"+$b.Name+"'!VerifyBatch",$symbolFile,$tempdir.FullName)
 check (!$result.StartsWith('ERROR')) 'CURRENT symbol values do not interrupt import'
 $out=($result -split "\r?\n")[-1]
 $a=$x.Workbooks.Open((Get-ChildItem $out -Filter '*.xlsx').FullName)
 $w=$a.Worksheets('#01')
 check ($w.Range('D5').Text -eq '-' -and $w.Range('D6').Text -eq '-' -and $w.Range('D7').Text -eq '-' -and $w.Range('D11').Text -eq '-') 'unavailable CURRENT tokens with and without units render as dash'
 check ($w.Range('D8').Value2 -eq 12 -and $w.Range('D9').Value2 -eq 0 -and $w.Range('D10').Value2 -eq -2.5) 'valid converted zero and negative currents remain numeric'
 check ($a.Worksheets('T110 WT1').Range('B6').Text -eq '-' -and $a.Worksheets('Records').Range('I2').Text.Contains('CURRENT=****')) 'map dash and raw source retain unavailable current evidence'
 $a.Close($false)

 [IO.File]::WriteAllText($symbolFile,"LOT=SYMBOL WNO=1 STEP=1`nTNO=110 X=1 Y=1 CURRENT=**** FCNTD: **** VMIN=****`nX=2 Y=1 FCNTD: #### VMIN=---- MV`nX=3 Y=1 FCNTD: 0 VMIN=580MV`nX=4 Y=1 VMIN=99.99V`nX=5 Y=1 VMIN=-99.99")
 $result=$x.Run("'"+$b.Name+"'!VerifyBatch",$symbolFile,$tempdir.FullName)
 check (!$result.StartsWith('ERROR')) 'symbol values in all three measurement types do not interrupt import'
 $out=($result -split "\r?\n")[-1]
 $a=$x.Workbooks.Open((Get-ChildItem $out -Filter '*.xlsx').FullName)
 $w=$a.Worksheets('#01')
 check ($w.Range('D5').Text -eq '-' -and $w.Range('E5').Text -eq '-' -and $w.Range('F5').Text -eq '-' -and $w.Range('E6').Text -eq '-' -and $w.Range('F6').Text -eq '-') 'CURRENT FCNTD and VMIN placeholders render as dash'
 check ($w.Range('E7').Value2 -eq 0 -and $w.Range('F7').Value2 -eq 0.58 -and $w.Range('F8').Text -eq 'Pass' -and $w.Range('F9').Text -eq '-') 'FCNTD zero VMIN conversion and sentinel values remain correct'
 check ($a.Worksheets('T110 WT1 FCNTD').Range('B6').Text -eq '-' -and $a.Worksheets('T110 WT1 VMIN').Range('B6').Text -eq '-' -and $a.Worksheets('Records').Range('I2').Text.Contains('VMIN=****')) 'FCNTD and VMIN maps preserve placeholders with source evidence'
 $a.Close($false)

} finally {if ($b) {$b.Close($false)}; $x.Quit()}



