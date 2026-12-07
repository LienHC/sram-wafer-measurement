$ErrorActionPreference='Stop'
$dir=$PSScriptRoot
function check($ok,$message){if(!$ok){throw $message};Write-Output "PASS $message"}
$temp=Join-Path $env:TEMP ([guid]::NewGuid().ToString());$null=New-Item -ItemType Directory $temp
$paths=@()
foreach($w in @(1,25,3)){
 $p=Join-Path $temp ("wafer$w.asc");$paths+=$p
 $v=if($w -eq 1){@('0','1','2','3','4','5','6','100')}elseif($w -eq 25){@('-5','-4','-3','-2','-1')}else{@()}
 $lines=[Collections.Generic.List[string]]::new();$lines.Add("LOT=DEMO.B WNO=$w STEP=1");$lines.Add('TNO=110')
 for($i=0;$i -lt $v.Count;$i++){$lines.Add("X=$i Y=0 VMIN="+$v[$i]+'V')}
 $lines.Add('X=8 Y=0 VMIN=99.99');$lines.Add('X=9 Y=0 VMIN=-99.99');$lines.Add('X=10 Y=0 VMIN=****')
 [IO.File]::WriteAllLines($p,$lines,[Text.Encoding]::ASCII)
}
$x=New-Object -ComObject Excel.Application;$x.DisplayAlerts=$false;$x.Visible=$true
try{
 $tool=$x.Workbooks.Open((Join-Path $dir 'SRAM Wafer Measurement.xlsm'),0)
 $cfg=$tool.Worksheets('Config');$cfg.Range('A5:D56').ClearContents();$cfg.Range('A5').Value2=110
 $res=$x.Run("'"+$tool.Name+"'!VerifyBatch",($paths -join '|'),$temp,$false,7)
 check (!$res.StartsWith('ERROR')) 'Box Plot fixture imports zero negative outlier and unavailable values'
 $folder=($res -split "\r?\n")[-1];$report=(Get-ChildItem $folder -Filter *.xlsx).FullName;$book=$x.Workbooks.Open($report,0);$map=$book.Worksheets('T110 WT1')
 check ($map.Range('A1').Font.Size -eq 20 -and $map.Range('A1').Font.Bold -and $map.Range('B4').Font.Bold -and $map.Range('B3').Font.Bold -and $map.Range('WM_Lower').Cells.Item(1,1).Font.Bold) 'Map title is 20 points and title axes chip and range text are bold'
 check ($map.Range('A1').MergeArea.Borders.Item(8).Weight -eq -4138 -and $map.Range('A1').MergeArea.Borders.Item(10).LineStyle -eq 1) 'first Map title row has complete solid medium frame'
 check ($map.Buttons().Count -eq 2 -and $map.Buttons().Item(2).Caption -eq 'Box Plot' -and $map.Buttons().Item(1).Font.Bold -and $map.Buttons().Item(2).Font.Bold) 'both Map buttons are bold and Box Plot callback is present'
 $count=$x.Run("'"+$tool.Name+"'!BuildMapBoxPlot",$map)
 check ($count -eq 2) 'only two wafers containing actual numeric values become Box Plot groups'
 $stats=$map.Names.Item("'"+$map.Name+"'!WM_BoxStats").RefersToRange;$data=$stats.Value2
 check ($data[1,2] -eq '#01' -and $data[1,3] -eq 8 -and $data[1,4] -eq 0 -and $data[1,5] -eq 1.75 -and $data[1,6] -eq 3.5 -and $data[1,7] -eq 5.25 -and $data[1,8] -eq 100 -and $data[1,9] -eq 0 -and $data[1,10] -eq 6 -and $data[1,14] -eq 1) 'inclusive quartiles median zero Tukey whiskers and high outlier agree with known data'
 check ($data[2,2] -eq '#25' -and $data[2,3] -eq 5 -and $data[2,5] -eq -4 -and $data[2,6] -eq -3 -and $data[2,7] -eq -2 -and $data[2,9] -eq -5 -and $data[2,10] -eq -1 -and $data[2,14] -eq 0) 'negative measurements produce correct quartiles and whiskers'
 check ($book.Worksheets('Box Plot Data').Visible -eq 0 -and $book.Worksheets('Box Plot Data').Index -eq $book.Sheets.Count) 'auditable statistics are stored on a hidden last sheet'
 $chart=$map.ChartObjects('WM_BoxPlot').Chart
 check ($chart.Axes(2).MinimumScale -lt -5 -and $chart.Axes(2).MaximumScale -gt 100 -and $chart.Axes(1).MaximumScale -eq 2.5) 'Box Plot axes dynamically cover raw extrema and actual group count'
 $labels=$chart.SeriesCollection($chart.SeriesCollection().Count)
 check ($labels.Points(1).DataLabel.Text -eq '#01' -and $labels.Points(2).DataLabel.Text -eq '#25') 'Box Plot labels use measured wafer numbers without missing wafer slots'
 $map.Activate();$x.Goto($map.ChartObjects('WM_BoxPlot').TopLeftCell,$true);$map.ChartObjects('WM_BoxPlot').Activate();$chart.Refresh();Start-Sleep -Milliseconds 300
 check ($chart.Axes(2).MajorUnit -eq 25 -and $chart.Axes(2).TickLabels.NumberFormat -eq '0') 'dynamic rounded axes use clean whole-number tick labels'
 $exported=$chart.Export((Join-Path $dir 'Box-plot-preview.png'),'PNG');check ($exported -and (Get-Item (Join-Path $dir 'Box-plot-preview.png')).Length -gt 3000) 'native Excel Box Plot preview rendered'
 $map.Range('B4').Value2=200.0
 $map.Activate();$x.Run($map.Buttons().Item(2).OnAction)
 check ($map.ChartObjects().Count -eq 1 -and $map.Names.Item("'"+$map.Name+"'!WM_BoxStats").RefersToRange.Cells.Item(1,8).Value2 -eq 200 -and $map.ChartObjects('WM_BoxPlot').Chart.Axes(2).MaximumScale -gt 200) 'actual button refresh replaces one chart and updates range and statistics from current data'
 $book.Save();$book.Close($false);$book=$x.Workbooks.Open($report,0);$map=$book.Worksheets('T110 WT1')
 check ($map.ChartObjects().Count -eq 1 -and $map.Names.Item("'"+$map.Name+"'!WM_BoxStats").RefersToRange.Cells.Item(1,8).Value2 -eq 200) 'saved reopened XLSX retains chart and auditable Box Plot statistics'
 $null=$x.Run("'"+$tool.Name+"'!SortMapSheets",$book)
 check ($map.Buttons().Item(2).OnAction.EndsWith('!CreateMapBoxPlot')) 'Sort Maps reconnects the Box Plot callback'
 $area=$map.Range('WM_Data_01');$area.ClearContents();$area.Cells.Item(1,1).Value2=0.765
 $map.Range('WM_Data_25').ClearContents()
 $count=$x.Run("'"+$tool.Name+"'!BuildMapBoxPlot",$map)
 check ($count -eq 1 -and $map.Names.Item("'"+$map.Name+"'!WM_BoxStats").RefersToRange.Cells.Item(1,3).Value2 -eq 1 -and $map.Names.Item("'"+$map.Name+"'!WM_BoxStats").RefersToRange.Cells.Item(1,5).Value2 -eq 0.765 -and $map.ChartObjects('WM_BoxPlot').Chart.Axes(2).MinimumScale -lt 0.765 -and $map.ChartObjects('WM_BoxPlot').Chart.Axes(2).MaximumScale -gt 0.765) 'single-value data has a valid box and nonzero axis span'
 $map.Range('WM_Data_01').ClearContents();$count=$x.Run("'"+$tool.Name+"'!BuildMapBoxPlot",$map);check ($count -eq 0 -and $map.ChartObjects().Count -eq 0) 'maps without numeric data return cleanly instead of raising a chart error'
 $book.Close($false)
 $allPaths=@()
 for($wafer=1;$wafer -le 25;$wafer++){
  $p=Join-Path $temp ("all$wafer.asc");$allPaths+=$p
  $lines=[Collections.Generic.List[string]]::new();$lines.Add("LOT=DEMO.B WNO=$wafer STEP=1");$lines.Add('TNO=110')
  foreach($v in @(0,1,2,3,4,5,6,100)){$lines.Add("X=$v Y=0 VMIN=$v")}
  [IO.File]::WriteAllLines($p,$lines,[Text.Encoding]::ASCII)
 }
 $res=$x.Run("'"+$tool.Name+"'!VerifyBatch",($allPaths -join '|'),$temp,$false,65536)
 check (!$res.StartsWith('ERROR')) 'twenty-five-wafer Box Plot fixture imports'
 $folder=($res -split "\r?\n")[-1];$book=$x.Workbooks.Open((Get-ChildItem $folder -Filter *.xlsx).FullName,0);$map=$book.Worksheets('T110 WT1')
 $count=$x.Run("'"+$tool.Name+"'!BuildMapBoxPlot",$map)
 check ($count -eq 25 -and $map.ChartObjects('WM_BoxPlot').Chart.SeriesCollection().Count -eq 176) 'all 25 wafer boxes and outliers stay within standard Excel series limits'
 $book.Close($false)
 $p=Join-Path $temp 'manyoutliers.asc';$writer=[IO.StreamWriter]::new($p,$false,[Text.Encoding]::ASCII)
 try{$writer.WriteLine('LOT=DEMO.B WNO=1 STEP=1');$writer.WriteLine('TNO=110');for($i=0;$i -lt 13000;$i++){$v=if($i -lt 10000){0}else{100+$i-10000};$writer.WriteLine('X='+($i%150)+' Y='+[math]::Floor($i/150)+" VMIN=$v")}}finally{$writer.Dispose()}
 $res=$x.Run("'"+$tool.Name+"'!VerifyBatch",$p,$temp,$false,65536)
 check (!$res.StartsWith('ERROR')) 'large zero-IQR Box Plot fixture imports with bounded transfers'
 $folder=($res -split "\r?\n")[-1];$book=$x.Workbooks.Open((Get-ChildItem $folder -Filter *.xlsx).FullName,0);$map=$book.Worksheets('T110 WT1')
 $count=$x.Run("'"+$tool.Name+"'!BuildMapBoxPlot",$map)
 $stats=$map.Names.Item("'"+$map.Name+"'!WM_BoxStats").RefersToRange
 check ($count -eq 1 -and $stats.Cells.Item(1,3).Value2 -eq 13000 -and $stats.Cells.Item(1,11).Value2 -eq 0 -and $stats.Cells.Item(1,14).Value2 -eq 3000 -and $stats.Cells.Item(1,15).Value2 -eq 2000) 'all 13000 values contribute exact statistics while outlier drawing is bounded at 2000'
 check ($map.ChartObjects('WM_BoxPlot').Chart.ChartTitle.Text.Contains('2000/3000 outliers shown')) 'chart discloses outlier sampling when the drawing limit is reached'
 Write-Output ('Tested Excel '+$x.Version+' '+$x.OperatingSystem+'; Excel 2016 native installation not available locally')
}finally{if($book){try{$book.Close($false)}catch{}};if($tool){$tool.Close($false)};$x.Quit()}
