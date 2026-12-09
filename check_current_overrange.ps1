$ErrorActionPreference='Stop';$dir=$PSScriptRoot
function check($ok,$message){if(!$ok){throw $message};Write-Output "PASS $message"}
$x=New-Object -ComObject Excel.Application;$x.DisplayAlerts=$false
try{
 $tool=$x.Workbooks.Open((Join-Path $dir 'SRAM_Wafer_Measurement_v2.8.6.xlsm'))
 $folder=Get-ChildItem $dir -Directory -Filter 'Wafer Report *' | Sort-Object LastWriteTime -Descending | Select-Object -First 1
 $demoPath=(Get-ChildItem $folder.FullName -Filter *.xlsx).FullName
 $temp=Join-Path $env:TEMP ([guid]::NewGuid().ToString());New-Item -ItemType Directory $temp | Out-Null
 $paths=@();foreach($wafer in @(1,2,3)){
  $asc=Join-Path $temp "wafer$wafer.asc";$paths+=$asc
  $values=if($wafer -eq 1){@('1UA','2UA','3UA','4UA','5UA','100UA','****','**** UA')}elseif($wafer -eq 2){@('****')}else{@('####')}
  $values=@($values)
  $lines=@("LOT=FAX841SUB WNO=$wafer STEP=1",'TNO=110');for($i=0;$i -lt $values.Count;$i++){$lines+="X=$i Y=0 CURRENT="+$values[$i]};$lines | Set-Content $asc -Encoding ascii
 }
 $cfg=$tool.Worksheets('Config');$cfg.Range('A5:D56').ClearContents();$cfg.Range('A5').Value2='110';$cfg.Range('C5').Value2='Current fail test'
 $res=$x.Run("'"+$tool.Name+"'!VerifyBatch",($paths -join '|'),$temp,$false,7);if($res.StartsWith('ERROR')){throw $res}
 $book=$x.Workbooks.Open((Get-ChildItem (($res -split "\r?\n")[-1]) -Filter *.xlsx).FullName)
 $map=$book.Worksheets('T110 WT1');$list=$book.Worksheets('List T110')
 check ($map.Range('H4').Text -eq '-' -and $list.Range('C9').Text -eq '-' -and $book.Worksheets('#01').Range('D9').Text -eq '-') 'CURRENT stars display as dash on Map List and wafer output'
 check ($map.Range('H4').DisplayFormat.Interior.Color -eq 255 -and $map.Range('H4').DisplayFormat.Font.Color -eq 16777215) 'CURRENT over-range Map cell has red background and white text'
 $map.Activate();for($i=1;$i -le $map.Buttons().Count;$i++){if($map.Buttons().Item($i).Caption -eq 'Apply Colors'){$x.Run($map.Buttons().Item($i).OnAction)}}
 check ($map.Range('H4').DisplayFormat.Interior.Color -eq 255) 'Apply Colors preserves red over-range priority'
 $list.Activate();$x.Run($list.Buttons().Item(1).OnAction)
 $stats=$list.Names.Item("'List T110'!BP_Stats_WT1_CURRENT").RefersToRange
 check ($stats.Cells.Item(1,3).Value2 -eq 8 -and $stats.Cells.Item(1,6).Value2 -eq 3.5 -and $stats.Cells.Item(1,14).Value2 -eq 3) 'mixed wafer N includes two over-range failures while numeric median stays exact'
 check ($stats.Cells.Item(2,3).Value2 -eq 1 -and $stats.Cells.Item(2,6).Value2 -eq $null -and $stats.Rows.Count -eq 2) 'all-fail wafer stays in sample counts without invented numeric statistics; ordinary unavailable symbols stay excluded'
 $audit=$book.Worksheets('Box Plot Data');$r=$stats.Row
 check ($audit.Cells.Item($r,21).Value2 -eq 6 -and $audit.Cells.Item($r,22).Value2 -eq 2 -and $audit.Cells.Item($r,23).Value2 -eq 1) 'numeric sample count over-range count and finite outlier count are separately auditable'
 $chart=$list.ChartObjects().Item(1).Chart;$triangles=0;$circles=0
 for($i=1;$i -le $chart.SeriesCollection().Count;$i++){$series=$chart.SeriesCollection($i);if($series.Name -like 'Over-range *'){$triangles++;check ($series.MarkerStyle -eq 3 -and $series.MarkerForegroundColor -eq 255) 'over-range failures use separate red triangle series'}elseif($series.MarkerStyle -eq 8){$circles++}}
 check ($triangles -eq 2 -and $circles -gt 0) 'original numeric outlier circles remain separate from over-range failures'
 $book.SaveAs((Join-Path $dir 'demo/Current_Overrange_Report.xlsx'),51)
 $book.Close($false);$book=$x.Workbooks.Open($demoPath)
 foreach($s in $book.Worksheets){for($i=1;$i -le $s.Buttons().Count;$i++){$button=$s.Buttons().Item($i);$macro=($button.OnAction -split '!')[-1];$button.OnAction="'SRAM_Wafer_Measurement_v2.8.6.xlsm'!$macro"}}
 $book.Worksheets('Index').Activate();$book.SaveAs((Join-Path $dir 'demo/Combined_LOT_Report.xlsx'),51)
}finally{if($book){$book.Close($false)};if($tool){$tool.Close($false)};$x.Quit()}
