$ErrorActionPreference='Stop';$dir=$PSScriptRoot
function check($ok,$message){if(!$ok){throw $message};Write-Output "PASS $message"}
function followNav($sheet,$name){for($i=1;$i -le $sheet.Hyperlinks.Count;$i++){$link=$sheet.Hyperlinks.Item($i);if($link.Shape.Name -eq $name){if(![string]::IsNullOrEmpty([string]$link.Address)){throw 'Navigation uses an external address'};$sheet.Activate();[void]$link.Follow();return}};throw "Missing navigation $name"}
$x=New-Object -ComObject Excel.Application;$x.DisplayAlerts=$false
try{
 $folder=Get-ChildItem $dir -Directory -Filter 'Wafer Report *' | Sort-Object LastWriteTime -Descending | Select-Object -First 1
 $temp=Join-Path $env:TEMP ([guid]::NewGuid().ToString());New-Item -ItemType Directory $temp | Out-Null
 $newPath=Join-Path $temp 'New Report.xlsx';$oldPath=Join-Path $temp 'Migrated Report.xlsx'
 Copy-Item (Get-ChildItem $folder.FullName -Filter *.xlsx).FullName $newPath
 Copy-Item (Join-Path $dir 'demo/Combined_LOT_Report.xlsx') $oldPath
 $tool=$x.Workbooks.Open((Join-Path $dir 'SRAM_Wafer_Measurement_v2.8.9.xlsm'));$old=$x.Workbooks.Open($oldPath)
 [void]$x.Run("'"+$tool.Name+"'!SortMapSheets",$old)
 check ($old.Worksheets('L01_T500 WT2').Shapes.Item('Nav_List').OnAction -eq '') 'Sort Maps repairs legacy navigation as macro-free links'
 $old.Save();$old.Close($false);$tool.Close($false);$tool=$null
 foreach($path in @($newPath,$oldPath)){
  $book=$x.Workbooks.Open($path);$before=$x.Workbooks.Count
  foreach($name in @('L01_T500 WT2','L02_T501 WT1')){
   $map=$book.Worksheets($name);check ($map.Shapes.Item('Nav_List').OnAction -eq '' -and $map.Shapes.Item('Nav_Index').OnAction -eq '') 'navigation shapes contain no external macro callback'
   followNav $map 'Nav_List'
   $expected=if($name -like 'L01*'){'L01_List T500'}else{'L02_List T501'}
   check ($x.ActiveWorkbook.FullName -eq $path -and $x.ActiveSheet.Name -eq $expected -and $x.ActiveCell.Text.Contains($(if($name -like '*WT2'){'WT2'}else{'WT1'}))) 'Go to List stays in the originating report and opens its matching LOT WT section'
   followNav $book.Worksheets($expected) 'Nav_Index'
   check ($x.ActiveWorkbook.FullName -eq $path -and $x.ActiveSheet.Name -eq 'Index' -and $x.Workbooks.Count -eq $before) 'Back to Index works with the tool closed and opens no workbook or Config'
  }
  $book.Close($false);$book=$null
 }
 Write-Output 'New and migrated reports verified after saving/reopening, with no VBA tool loaded.'
}finally{if($book){$book.Close($false)};if($old){try{$old.Close($false)}catch{}};if($tool){$tool.Close($false)};$x.Quit()}
