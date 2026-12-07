$ErrorActionPreference='Stop';$dir=$PSScriptRoot
function check($ok,$message){if(!$ok){throw $message};Write-Output "PASS $message"}
$x=New-Object -ComObject Excel.Application;$x.DisplayAlerts=$false
try{
 $tool=$x.Workbooks.Open((Join-Path $dir 'SRAM_Wafer_Measurement_v2.8.4.xlsm'))
 $folder=Get-ChildItem $dir -Directory -Filter 'Wafer Report *' | Sort-Object LastWriteTime -Descending | Select-Object -First 1
 $path=(Get-ChildItem $folder.FullName -Filter *.xlsx).FullName;$book=$x.Workbooks.Open($path)
 foreach($name in @('L01_T500 WT2','L02_T501 WT1')){
  $map=$book.Worksheets($name);$map.Activate();$clicked=$false
  for($i=1;$i -le $map.Buttons().Count;$i++){$button=$map.Buttons().Item($i);if($button.Caption -eq 'Go to List'){$x.Run($button.OnAction);$clicked=$true;break}}
  $expected=if($name -like 'L01*'){'L01_List T500'}else{'L02_List T501'}
  check ($clicked -and $book.ActiveSheet.Name -eq $expected -and $x.ActiveCell.Text.Contains($(if($name -like '*WT2'){'WT2'}else{'WT1'}))) 'Map button opens the matching LOT TNO WT List section'
 }
 $list=$book.Worksheets('L01_List T500');$list.Activate();$x.Run($list.Buttons().Item(1).OnAction)
 for($i=1;$i -le $list.ChartObjects().Count;$i++){$chart=$list.ChartObjects().Item($i);check ($chart.Chart.Axes(2).MinimumScale -eq 0 -and $chart.Left -ge $list.Columns.Item('A:B').Width+12) 'linear Box Plot starts at zero and is right of frozen coordinate columns'}
 $list.Range('C3').Value2=0.001;$list.Range('D3').Value2=1000.0;$x.Run($list.Buttons().Item(1).OnAction)
 check ($list.ChartObjects().Item('BP_WT1_CURRENT').Chart.Axes(2).MinimumScale -eq 0) 'wide-range log display also starts at zero'
 $book.Close($false);$book=$x.Workbooks.Open($path)
 foreach($s in $book.Worksheets){for($i=1;$i -le $s.Buttons().Count;$i++){$button=$s.Buttons().Item($i);$macro=($button.OnAction -split '!')[-1];$button.OnAction="'SRAM_Wafer_Measurement_v2.8.4.xlsm'!$macro"}}
 $book.Worksheets('Index').Activate();$book.SaveAs((Join-Path $dir 'demo/Combined_LOT_Report.xlsx'),51)
}finally{if($book){$book.Close($false)};if($tool){$tool.Close($false)};$x.Quit()}
