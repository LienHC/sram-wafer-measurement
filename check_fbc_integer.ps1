$ErrorActionPreference='Stop';$dir=$PSScriptRoot
$x=New-Object -ComObject Excel.Application;$x.DisplayAlerts=$false
try{
 $tool=$x.Workbooks.Open((Join-Path $dir 'SRAM_Wafer_Measurement_v2.8.3.xlsm'))
 $folder=Get-ChildItem $dir -Directory -Filter 'Wafer Report *' | Sort-Object LastWriteTime -Descending | Select-Object -First 1
 $book=$x.Workbooks.Open((Get-ChildItem $folder.FullName -Filter *.xlsx).FullName)
 $map=$book.Worksheets('L01_T501 WT1');$list=$book.Worksheets('L01_List T501')
 if($map.Range('B4').NumberFormat -ne '0' -or $list.Range('C3').NumberFormat -ne '0'){throw 'FBC format is not integer'}
 Write-Output 'PASS FCNTD parsed as FBC uses integer number format in Map and List'
 $map.Activate();$buttons=$map.Buttons();for($i=1;$i -le $buttons.Count;$i++){if($buttons.Item($i).Caption -eq 'Apply Colors'){$x.Run($buttons.Item($i).OnAction)}}
 if($map.Range('B4').NumberFormat -ne '0'){throw 'Recolor changed integer format'}
 Write-Output 'PASS Apply Colors preserves integer FBC Map format'
 if($book.Worksheets('L01_T500 WT1').Range('B4').NumberFormat -notlike '*0.0*'){throw 'Current formatting changed'}
 Write-Output 'PASS Current Map keeps its existing decimal format'
 foreach($s in $book.Worksheets){for($i=1;$i -le $s.Buttons().Count;$i++){$button=$s.Buttons().Item($i);$macro=($button.OnAction -split '!')[-1];$button.OnAction="'SRAM_Wafer_Measurement_v2.8.3.xlsm'!$macro"}}
 $book.Worksheets('Index').Activate();$book.SaveAs((Join-Path $dir 'demo/Combined_LOT_Report.xlsx'),51)
}finally{if($book){$book.Close($false)};if($tool){$tool.Close($false)};$x.Quit()}
