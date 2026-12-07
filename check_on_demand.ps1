param([string]$Workbook='SRAM_Wafer_Measurement_v2.8.2.xlsm')
$ErrorActionPreference='Stop';$dir=$PSScriptRoot
function check($ok,$message){if(!$ok){throw $message};Write-Output "PASS $message"}
$x=New-Object -ComObject Excel.Application;$x.DisplayAlerts=$false
try{
 $tool=$x.Workbooks.Open((Join-Path $dir $Workbook),0)
 $folder=Get-ChildItem $dir -Directory -Filter 'Wafer Report *' | Sort-Object LastWriteTime -Descending | Select-Object -First 1
 $path=(Get-ChildItem $folder.FullName -Filter *.xlsx | Select-Object -First 1).FullName
 $book=$x.Workbooks.Open($path,0)
 $count=0;foreach($s in $book.Worksheets){$count+=$s.ChartObjects().Count}
 check ($count -eq 0 -and @($book.Worksheets | Where-Object Name -eq 'Box Plot Data').Count -eq 0) 'default report creates no Box Plot or statistics sheet'
 $index=$book.Worksheets('Index');$fbcRows=@();for($r=5;$r -le $index.Cells($index.Rows.Count,1).End(-4162).Row;$r++){if($index.Cells.Item($r,6).Text -eq 'FBC'){$fbcRows+=$r}}
 check ($fbcRows.Count -gt 0 -and $index.Columns.Item(8).ColumnWidth -lt 60) 'Index displays FBC and automatically fits column widths'
 $list=$book.Worksheets('L01_List T501');check ($list.Range('A1').Text.Contains('FBC') -and $list.Range('C3').Value2 -eq 0) 'ASC FCNTD parses as FBC with original count values'
 $wafer=$book.Worksheets('L01_#01');$nav=@($wafer.Buttons() | Where-Object Caption -eq 'Back to Index');$wafer.Activate();$x.Run($nav[0].OnAction);check ($book.ActiveSheet.Name -eq 'Index') 'wafer Back to Index button opens output Index'
 $list.Activate();$button=$list.Buttons().Item(1);check ($button.Caption -eq 'Generate / Refresh Box Plots') 'List has a selectable generate-refresh button'
 $x.Run($button.OnAction)
 check ($list.ChartObjects().Count -eq 2) 'clicking the List button generates its two WT plots only'
 $objects=$list.ChartObjects();for($ci=1;$ci -le $objects.Count;$ci++){
  $co=$objects.Item($ci)
  $chart=$co.Chart
  check ($chart.ChartTitle.Text -eq $tool.Worksheets('Config').Range('C6').Text) 'Box Plot title contains only item name'
  check (!$chart.Axes(1).HasTitle -and $chart.Axes(2).TickLabelPosition -eq -4134 -and $chart.Axes(2).CrossesAt -eq 0.5) 'X axis has no title and Y axis labels stay at left boundary'
 }
 check ($index.Cells.Item($fbcRows[0],10).Hyperlinks.Count -eq 1) 'generated FBC plot receives its Index hyperlink'
 $book.Close($false)
 $book=$x.Workbooks.Open($path,0)
 foreach($s in $book.Worksheets){for($bi=1;$bi -le $s.Buttons().Count;$bi++){
  $b=$s.Buttons().Item($bi)
  $macro=if($b.Caption -eq 'Back to Index'){'BackToIndex'}elseif($b.Caption -eq 'Apply Colors'){'ApplyMapColors'}elseif($b.Caption -eq 'Generate / Refresh Box Plots'){'RefreshListBoxPlots'}else{''}
  if($macro){$b.OnAction="'$Workbook'!$macro"}
 }}
 $book.Worksheets('Index').Activate();$book.SaveAs((Join-Path $dir 'demo/Combined_LOT_Report.xlsx'),51)
 Write-Output 'Saved demo with no default plots and versioned action buttons.'
}finally{if($book){$book.Close($false)};if($tool){$tool.Close($false)};$x.Quit()}
