$ErrorActionPreference='Stop';$dir=$PSScriptRoot
function check($ok,$message){if(!$ok){throw $message};Write-Output "PASS $message"}
function stats($sh,$key){return ,$sh.Names.Item("'"+$sh.Name+"'!BP_Stats_"+$key).RefersToRange}
$temp=Join-Path $env:TEMP ([guid]::NewGuid().ToString());$null=New-Item -ItemType Directory $temp
$paths=@()
foreach($w in @(1,25,3)){
 $p=Join-Path $temp ("wafer$w.asc");$paths+=$p
 $lines=[Collections.Generic.List[string]]::new();$lines.Add("LOT=DEMO.B WNO=$w STEP=1")
 foreach($t in @(110,111,112)){
  $lines.Add("TNO=$t")
  $v=if($w -eq 1){@(0,1,2,3,4,5,6,100)}elseif($w -eq 25){@(-5,-4,-3,-2,-1)}else{@()}
  if($t -eq 111){$v=if($w -eq 1){@(0,1,2,3,4,5,6,7)}elseif($w -eq 25){@(10,11,12,13,14)}else{@()}}
  for($i=0;$i -lt $v.Count;$i++){$raw=if($t -eq 110){'CURRENT='+$v[$i]+'UA'}elseif($t -eq 111){'FCNTD: '+$v[$i]}else{'VMIN='+$v[$i]+'V'};$lines.Add("X=$i Y=0 $raw")}
  if($t -eq 110){$lines.Add('X=10 Y=0 CURRENT=****')}elseif($t -eq 111){$lines.Add('X=10 Y=0 FCNTD: ****')}else{$lines.Add('X=8 Y=0 VMIN=99.99');$lines.Add('X=9 Y=0 VMIN=-99.99');$lines.Add('X=10 Y=0 VMIN=****')}
 }
 [IO.File]::WriteAllLines($p,$lines,[Text.Encoding]::ASCII)
}
$x=New-Object -ComObject Excel.Application;$x.DisplayAlerts=$false;$x.Visible=$true
try{
 $tool=$x.Workbooks.Open((Join-Path $dir 'SRAM_Wafer_Measurement_v2.8.1.xlsm'),0)
 $cfg=$tool.Worksheets('Config');$cfg.Range('A5:D56').ClearContents();$cfg.Range('A5').Value2=110;$cfg.Range('A6').Value2=111;$cfg.Range('A7').Value2=112
 $res=$x.Run("'"+$tool.Name+"'!VerifyBatch",($paths -join '|'),$temp,$false,7)
 if($res.StartsWith('ERROR')){throw $res}
 check (!$res.StartsWith('ERROR')) 'List Box Plots are generated during import with Map borders blank'
 $folder=($res -split "\r?\n")[-1];$report=(Get-ChildItem $folder -Filter *.xlsx).FullName;$book=$x.Workbooks.Open($report,0)
 check ($book.Worksheets(1).Name -eq 'Index') 'Index is the output home page'
 foreach($t in @(110,111,112)){
  $map=$book.Worksheets("T$t WT1");$list=$book.Worksheets("List T$t")
  check ($map.Buttons().Count -eq 1 -and $map.Buttons().Item(1).Caption -eq 'Apply Colors' -and $map.ChartObjects().Count -eq 0) 'Map contains no Box Plot button or chart'
  check ($list.ChartObjects().Count -eq 1 -and $list.Buttons().Item(1).Caption -eq 'Refresh Box Plots') 'each List automatically contains its plot and refresh button'
  $kind=if($t -eq 110){'CURRENT'}elseif($t -eq 111){'FCNTD'}else{'VMIN'}
  $axis=if($t -eq 110){'Current(uA)'}elseif($t -eq 111){'Fail Bit Count(ea)'}else{'Vmin(V)'}
  $chart=$list.ChartObjects('BP_WT1_'+$kind).Chart
  check ($chart.Axes(2).AxisTitle.Text -eq $axis -and $chart.Axes(1).HasMajorGridlines) ('axis unit and wafer separator grid are correct for '+$kind)
 }
 $list=$book.Worksheets('List T112');$chart=$list.ChartObjects('BP_WT1_VMIN').Chart;$data=(stats $list 'WT1_VMIN').Value2
 check ($data[1,2] -eq '#01' -and $data[1,3] -eq 8 -and $data[1,4] -eq 0 -and $data[1,5] -eq 1.75 -and $data[1,6] -eq 3.5 -and $data[1,7] -eq 5.25 -and $data[1,8] -eq 100 -and $data[1,9] -eq 0 -and $data[1,10] -eq 6 -and $data[1,14] -eq 1) 'raw inclusive quartiles zero whiskers and outlier remain exact under log display'
 check ($data[2,2] -eq '#25' -and $data[2,3] -eq 5 -and $data[2,6] -eq -3 -and $data[2,9] -eq -5) 'negative values remain in raw statistics'
 check ($chart.ChartTitle.Text.Contains('Signed log10') -and $chart.Axes(2).MaximumScale -lt 10) 'wide mixed-sign data automatically uses signed log coordinates'
 check ($chart.SeriesCollection('Median labels').Points(1).DataLabel.Text -eq '3.5' -and $chart.SeriesCollection('Median labels').Points(2).DataLabel.Text -eq '-3') 'median labels show original values instead of transformed coordinates'
 check ($chart.SeriesCollection('Wafer labels').Points(1).DataLabel.Text -eq '#01' -and $chart.SeriesCollection('Wafer labels').Points(2).DataLabel.Text -eq '#25') 'only numeric wafers become plotted groups'
 $ticks=@();$s=$chart.SeriesCollection('Log tick labels');for($i=1;$i -le $s.Points().Count;$i++){$ticks+=$s.Points($i).DataLabel.Text}
 check (($ticks -contains '0') -and ($ticks -contains '100') -and ($ticks -contains '-1')) 'signed log ticks retain readable original-unit zero positive and negative labels'
 $list.Activate();$x.Goto($list.ChartObjects('BP_WT1_VMIN').TopLeftCell,$true);$list.ChartObjects('BP_WT1_VMIN').Activate();$chart.Refresh();Start-Sleep -Milliseconds 300
 $ok=$chart.Export((Join-Path $dir 'Box-plot-preview.png'),'PNG');check ($ok -and (Get-Item (Join-Path $dir 'Box-plot-preview.png')).Length -gt 3000) 'signed-log List Box Plot preview rendered in native Excel'
 $list=$book.Worksheets('List T110');$list.Range('C3').Value2=200.0;$list.Activate();$x.Run($list.Buttons().Item(1).OnAction)
 check ($list.ChartObjects().Count -eq 1 -and (stats $list 'WT1_CURRENT').Cells.Item(1,8).Value2 -eq 200 -and $book.Worksheets('T110 WT1').Range('B4').Value2 -eq 0) 'refresh uses edited List values and replaces its chart without reading stale Map values'
 $book.Save();$book.Close($false);$book=$x.Workbooks.Open($report,0);$list=$book.Worksheets('List T110')
 check ($list.ChartObjects().Count -eq 1 -and (stats $list 'WT1_CURRENT').Cells.Item(1,8).Value2 -eq 200) 'saved reopened report retains automatically generated plots and raw statistics'
 $null=$x.Run("'"+$tool.Name+"'!SortMapSheets",$book)
 check ($list.Buttons().Item(1).OnAction.EndsWith('!RefreshListBoxPlots')) 'Sort Maps reconnects the List refresh action'
 foreach($w in @(1,3,25)){$list.Names.Item("'"+$list.Name+"'!BP_WT1_CURRENT_W"+$w.ToString('00')).RefersToRange.ClearContents()}
 $area=$list.Names.Item("'"+$list.Name+"'!BP_WT1_CURRENT_W01").RefersToRange;$area.Cells.Item(1,1).Value2=0.765
 $null=$x.Run("'"+$tool.Name+"'!CreateListBoxPlots",$book,'List T110')
 check ((stats $list 'WT1_CURRENT').Cells.Item(1,3).Value2 -eq 1 -and $list.ChartObjects('BP_WT1_CURRENT').Chart.SeriesCollection('Median labels').Points(1).DataLabel.Text -eq '0.765' -and $list.ChartObjects('BP_WT1_CURRENT').Chart.ChartTitle.Text.Contains('Linear')) 'single-value data keeps a valid linear range and exact median label'
 $area.ClearContents();$positive=@(0.001,0.01,0.1,1,10,100);for($i=0;$i -lt $positive.Count;$i++){$area.Cells.Item([int]($i+1),1).Value2=[double]$positive[$i]}
 $null=$x.Run("'"+$tool.Name+"'!CreateListBoxPlots",$book,'List T110');$chart=$list.ChartObjects('BP_WT1_CURRENT').Chart
 check ($chart.ChartTitle.Text.Contains('| Log10 |') -and $chart.SeriesCollection('Median labels').Points(1).DataLabel.Text -eq '0.55' -and (stats $list 'WT1_CURRENT').Cells.Item(1,3).Value2 -eq 6) 'positive values across decades use log10 display with raw median and all records'
 $area.ClearContents();$area.Cells.Item(1,1).Value2=0.0;$null=$x.Run("'"+$tool.Name+"'!CreateListBoxPlots",$book,'List T110')
 check ($list.ChartObjects('BP_WT1_CURRENT').Chart.SeriesCollection('Median labels').Points(1).DataLabel.Text -eq '0' -and $list.ChartObjects('BP_WT1_CURRENT').Chart.ChartTitle.Text.Contains('Linear')) 'all-zero data stays valid and never attempts log zero'
 $area.ClearContents();$list.Activate();$x.Run($list.Buttons().Item(1).OnAction);check ($list.ChartObjects().Count -eq 0 -and $book.Worksheets('Index').Cells.Item(5,10).Hyperlinks.Count -eq 0) 'empty List numeric data removes a stale plot cleanly'
 check ($book.Worksheets('Box Plot Data').Visible -eq 0 -and $book.Worksheets('Box Plot Data').Index -eq $book.Worksheets.Count) 'auditable statistics stay hidden at the end of the report'
 $book.Close($false)
 $cfg.Range('A5:D56').ClearContents();$cfg.Range('A5').Value2=110;$cfg.Range('B5').Value2='mA'
 $p=Join-Path $temp 'milliamp.asc';@('LOT=DEMO.B WNO=1 STEP=1','TNO=110 X=0 Y=0 CURRENT=1000UA','X=1 Y=0 CURRENT=2000UA') | Set-Content $p -Encoding ascii
 $res=$x.Run("'"+$tool.Name+"'!VerifyBatch",$p,$temp,$false,7);if($res.StartsWith('ERROR')){throw $res}
 $folder=($res -split "\r?\n")[-1];$book=$x.Workbooks.Open((Get-ChildItem $folder -Filter *.xlsx).FullName,0);$list=$book.Worksheets('List T110')
 check ($list.ChartObjects('BP_WT1_CURRENT').Chart.Axes(2).AxisTitle.Text -eq 'Current(mA)' -and $list.ChartObjects('BP_WT1_CURRENT').Chart.SeriesCollection('Median labels').Points(1).DataLabel.Text -eq '1.5') 'Current axis unit follows Config conversion from uA to mA and median uses converted data'
 Write-Output ('Tested Office '+$x.Version+' on '+$x.OperatingSystem+'; native Excel 2016 32-bit not available locally')
}finally{if($book){try{$book.Close($false)}catch{}};if($tool){$tool.Close($false)};$x.Quit()}
