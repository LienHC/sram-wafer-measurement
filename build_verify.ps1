param([string]$OutputName='SRAM_Wafer_Measurement_v2.8.11.xlsm')
$ErrorActionPreference='Stop'
$dir=$PSScriptRoot
$x=New-Object -ComObject Excel.Application
$x.Visible=$false
$x.DisplayAlerts=$false
try {
 $b=$x.Workbooks.Add(-4167)
 $b.Styles.Item("Normal").Font.Name="Calibri"
 $b.Styles.Item("Normal").Font.Size=11
 $b.Styles.Item("Normal").HorizontalAlignment=-4108
 $b.Styles.Item("Normal").VerticalAlignment=-4108
 $s=$b.Worksheets(1)
 $s.Name='Config'
 $s.Range('A1').Value2='SRAM | Wafer Measurement'
 $s.Range('A2').Value2='Enter a TNO. Unit applies to CURRENT only (mA or uA). Item name is optional.'
 $labels=@('TNO','Unit','Item name')
 for($i=0;$i -lt 3;$i++) {$s.Cells.Item(4,$i+1)=$labels[$i]}
 $data=@(@('500','uA','ISB example'),@('501','','Fail count example'),@('502','','Minimum voltage example'))
 for($r=0;$r -lt 3;$r++) {for($i=0;$i -lt 3;$i++) {$s.Cells.Item($r+5,$i+1)=$data[$r][$i]}}
 $s.Range('A1:D1').Merge()
 $s.Range('A2:D2').Merge()
 $s.Range('A1:D1').Interior.Color=5059095
 $s.Range('A1:D1').Font.Color=16777215
 $s.Rows.Item(1).RowHeight=32
 $s.Range('A1:D1').Font.Size=16
 $s.Range('A4:C4').Interior.Color=5054999
 $s.Range('A4:C4').Font.Color=16777215
 $s.Range('D4').Value2='Map borders'
 $s.Range('D5:D29').NumberFormat='@'
 $s.Range('D5:D29').ClearContents()
 $s.Columns.Item(4).ColumnWidth=18
 $s.Range('D4').Interior.Color=5054999
 $s.Range('D4').Font.Color=16777215
 $null=$s.Range('D4').AddComment('Optional wafer priority only: D5:D29. LOT ID comes from ASC headers. Leave blank for ascending wafer order. Listed measured wafers come first; remaining measured wafers follow in ascending order. Maps have no empty wafer slots.')
 $s.Range('A:B').ColumnWidth=16
 $s.Columns.Item(3).ColumnWidth=120
 $s.Range('A5:C7').Font.Color=10444800
 $s.Rows.Item(3).RowHeight=34
 $anchor=$s.Range('A3:B3')
 $btn=$s.Buttons().Add($anchor.Left+4,$anchor.Top+4,$anchor.Width-8,26)
 $btn.Placement=2
 $btn.Caption='Import and Analyze'
 $btn.Font.Name="Calibri"
 $btn.Font.Size=11
 $btn.Font.Bold=$true
 $btn.OnAction='ImportAndAnalyze'
 $anchor=$s.Range('D3')
 $sort=$s.Buttons().Add($anchor.Left+4,$anchor.Top+4,$anchor.Width-8,26)
 $sort.Caption='Sort Maps'
 $sort.Font.Name='Calibri'
 $sort.Font.Size=11
 $sort.Font.Bold=$true
 $sort.Placement=2
 $sort.OnAction='SortOpenMaps'
 $store=$b.VBProject.VBComponents.Add(2)
 $store.Name='RecordStore'
 $classCode=[IO.File]::ReadAllText((Join-Path $dir RecordStore.cls))
 $store.CodeModule.AddFromString($classCode.Substring($classCode.IndexOf('Option Explicit')))
 $null=$b.VBProject.VBComponents.Import((Join-Path $dir Measurement.bas))
 $path=Join-Path $dir $OutputName
 $b.SaveAs($path,52)
 $b.Close($false)
 $b=$x.Workbooks.Open($path)
 $x.Visible=$true
 $files=@('01_step30.asc','25.asc','lotB.asc','01.asc') | ForEach-Object {Join-Path $dir "examples/$_"}
 $result=$x.Run("'"+$b.Name+"'!VerifyBatch",($files -join '|'),$dir)
 if ($result.StartsWith("ERROR ")) { throw $result }
 Write-Output $result
} finally {if ($b) {$b.Close($false)}; $x.Quit()}
