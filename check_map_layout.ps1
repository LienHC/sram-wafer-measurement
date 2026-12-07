$ErrorActionPreference='Stop'
$dir=$PSScriptRoot
function check($ok,$message){if(!$ok){throw $message};Write-Output "PASS $message"}
$tempdir=New-Item -ItemType Directory -Path (Join-Path ([IO.Path]::GetTempPath()) ([guid]::NewGuid().ToString()))
$paths=@()
foreach($wno in @(1,25)){
 $p=Join-Path $tempdir.FullName ("shape"+$wno+".asc")
 @("LOT=FAX841SUB WNO=$wno STEP=1",'TNO=110 X=1 Y=2 VMIN=580MV','TNO=1000 X=1 Y=2 CATLST: 0100','X=1 Y=1 CATLST: 0100','X=0 Y=1 CATLST: 0100','X=2 Y=1 CATLST: 0100','X=1 Y=0 CATLST: 0100') | Set-Content $p -Encoding ascii
 $paths+=$p
}
$x=New-Object -ComObject Excel.Application
$x.DisplayAlerts=$false
try{
 $tool=$x.Workbooks.Open((Join-Path $dir 'SRAM_Wafer_Measurement_v2.8.1.xlsm'))
 $x.Visible=$true
 $cfg=$tool.Worksheets('Config')
 $cfg.Range('A5:D56').ClearContents()
 $cfg.Range('A5').Value2='110';$cfg.Range('A6').Value2='111'
 $cfg.Range('C5').Value2='Minimum voltage'
 $res=$x.Run("'"+$tool.Name+"'!VerifyBatch",($paths -join '|'),$tempdir.FullName,$false,65536)
 check (!$res.StartsWith('ERROR')) 'shape fixture imports'
 $out=($res -split "\r?\n")[-1]
 $a=$x.Workbooks.Open((Get-ChildItem $out -Filter '*.xlsx').FullName)
 $m=$a.Worksheets('T110 WT1')
 check ($null -eq $m.Range('C5').Value2 -and $m.Range('C5').Borders.Item(7).LineStyle -eq -4115 -and $m.Range('C5').Borders.Item(9).LineStyle -eq -4115 -and $m.Range('B5').Borders.Item(7).LineStyle -eq 1) 'CAT-only coordinates with blank TNO values retain wafer shape borders'
 check ($null -eq $m.Range('B4').Value2 -and $m.Range('B4').Borders.Item(7).LineStyle -eq 1 -and $m.Range('B4').Borders.Item(8).LineStyle -eq 1) 'outside-wafer cells remain blank while adjacent axes retain solid boundaries'
 check ($m.Range('C4').Value2 -eq 0.58 -and $m.Range('G4').Value2 -eq 0.58 -and $m.Range('A2').Text -eq '#01' -and $m.Range('E2').Text -eq '#25') 'compact adjacent maps retain values and wafer order'
 check ($m.Range('B3').Value2 -eq 0 -and $m.Range('A4').Value2 -eq 2 -and ($m.Range('WM_Data_01').Row+$m.Range('WM_Data_01').Rows.Count-1) -eq 6) 'wafer title begins immediately at row 2 with coordinate row 3'
 check ([math]::Abs($m.Columns.Item(1).ColumnWidth-2.75) -le 0.075 -and [math]::Abs($m.Columns.Item(2).ColumnWidth-3.63) -le 0.075 -and $m.Rows.Item(1).RowHeight -eq 30 -and $m.Rows.Item(2).RowHeight -eq 30 -and $m.Rows.Item(3).RowHeight -eq 15 -and $m.Rows.Item(4).RowHeight -eq 16) 'coordinate columns and header rows are compact'
 check ($m.Range('A1').Font.Size -eq 20 -and $m.Range('A2').Font.Size -eq 26 -and $m.Range('B3').Font.Size -eq 11 -and $m.Range('A4').Font.Size -eq 11 -and $m.Range('C4').Font.Size -eq 10) 'Map first title wafer title axis and chip fonts are 20 26 11 and 10'
 check ($m.Range('A2').MergeArea.Borders.Item(8).LineStyle -eq 1 -and $m.Range('B3').Borders.Item(7).LineStyle -eq 1 -and $m.Range('WM_Lower').Cells.Item(1,1).MergeArea.Borders.Item(7).LineStyle -eq 1) 'Map titles axes and legend use solid grid lines'
 check ($m.Range('A2:D6').Borders.Item(7).LineStyle -eq 1 -and $m.Range('A2:D6').Borders.Item(8).LineStyle -eq 1 -and $m.Range('A2:D6').Borders.Item(9).LineStyle -eq 1 -and $m.Range('A2:D6').Borders.Item(10).LineStyle -eq 1 -and $m.Range('A2:D6').Borders.Item(9).Weight -eq -4138 -and $m.Range('E2:H6').Borders.Item(10).Weight -eq -4138) 'each packed wafer Map has four solid medium outer edges including blank corners'
 $m.Activate()
 check ($a.Windows(1).FreezePanes -and $a.Windows(1).SplitRow -eq 1 -and $a.Windows(1).Zoom -eq 100) 'map title remains frozen with fixed 100 percent zoom'
 $range=$m.UsedRange
 [void]$range.CopyPicture(1,2)
 $chart=$m.ChartObjects().Add(0,0,$range.Width,$range.Height)
 [void]$chart.Chart.Paste()
 $preview=Join-Path $dir 'Map-layout-preview.png'
 check ($chart.Chart.Export($preview,'PNG')) 'map layout preview rendered from native Excel'
 $chart.Delete()
 Write-Output ("Preview: "+$preview)
 $a.Close($false)
 $sparse=Join-Path $tempdir.FullName 'sparse.asc'
 $lines=[Collections.Generic.List[string]]::new();$lines.Add('LOT=FAX841SUB WNO=1 STEP=1');$lines.Add('TNO=110')
 for($y=0;$y -lt 130;$y++){$lines.Add("X=0 Y=$y VMIN=580MV");$lines.Add("X=4 Y=$y VMIN=580MV")}
 [IO.File]::WriteAllLines($sparse,$lines,[Text.Encoding]::ASCII)
 $res=$x.Run("'"+$tool.Name+"'!VerifyBatch",$sparse,$tempdir.FullName,$false,65536)
 check (!$res.StartsWith('ERROR')) 'fragmented 260-span map imports across multiple border batches'
 $out=($res -split "\r?\n")[-1];$a=$x.Workbooks.Open((Get-ChildItem $out -Filter '*.xlsx').FullName,0);$m=$a.Worksheets('T110 WT1')
 foreach($r in @(4,35,36,67,68,99,100,131,132,133)){
  foreach($c in @(2,6)){foreach($edge in @(7,8,9,10)){$expected=if(($c -eq 2 -and $edge -eq 7) -or ($r -eq 4 -and $edge -eq 8) -or ($c -eq 6 -and $edge -eq 10) -or ($r -eq 133 -and $edge -eq 9)){1}else{-4115};check ($m.Cells.Item($r,$c).Borders.Item($edge).LineStyle -eq $expected) ('fragmented wafer shape keeps edge at '+$r+','+$c+','+$edge)}}
  foreach($edge in @(7,8,9,10)){$expected=if(($r -eq 4 -and $edge -eq 8) -or ($r -eq 133 -and $edge -eq 9)){1}else{-4142};check ($m.Cells.Item($r,4).Borders.Item($edge).LineStyle -eq $expected) ('hole remains ungridded at '+$r+',4,'+$edge)}
 }
}finally{if($a){$a.Close($false)};if($tool){$tool.Close($false)};$x.Quit()}
