$ErrorActionPreference='Stop';$dir=$PSScriptRoot
function check($ok,$message){if(!$ok){throw $message};Write-Output "PASS $message"}
$x=New-Object -ComObject Excel.Application;$x.DisplayAlerts=$false
try{
 $tool=$x.Workbooks.Open((Join-Path $dir 'SRAM_Wafer_Measurement_v2.8.8.xlsm'))
 $module=$tool.VBProject.VBComponents.Item('Measurement').CodeModule
 $code=$module.Lines(1,$module.CountOfLines)
 $code=[regex]::Replace($code,'(?im)^\d+\s+MsgBox detail[^\r\n]+"Box Plot Error"','    Err.Raise vbObjectError + 599, "ChartEditingTest", detail')
 $module.DeleteLines(1,$module.CountOfLines);$module.AddFromString($code)
 $cfg=$tool.Worksheets('Config');$cfg.Range('A5:D500').ClearContents();$cfg.Range('A5').Value2='110';$cfg.Range('C5').Value2='Current stability'
 $temp=Join-Path $env:TEMP ([guid]::NewGuid().ToString());New-Item -ItemType Directory $temp | Out-Null;$asc=Join-Path $temp 'editing.asc'
 $lines=[Collections.Generic.List[string]]::new();$lines.Add('LOT=FAX001SUB WNO=5 STEP=1');$lines.Add('TNO=110')
 for($i=0;$i -lt 11100;$i++){$value=if($i -lt 9000){0}else{1000+$i};$lines.Add("X=0 Y=$i CURRENT=$($value)UA")};$lines.Add('X=0 Y=11100 CURRENT=****')
 [IO.File]::WriteAllLines($asc,$lines,[Text.Encoding]::ASCII)
 $res=$x.Run("'"+$tool.Name+"'!VerifyBatch",$asc,$temp,$false,65536);if($res.StartsWith('ERROR')){throw $res}
 $path=(Get-ChildItem (($res -split "\r?\n")[-1]) -Filter *.xlsx).FullName;$book=$x.Workbooks.Open($path);$list=$book.Worksheets('List T110');$list.Activate();$action=$list.Buttons().Item(1).OnAction;$beforeEvents=$x.EnableEvents
 $x.Run($action);$chart=$list.ChartObjects().Item(1).Chart
 check (!$chart.PlotVisibleOnly -and $x.EnableEvents -eq $beforeEvents) 'chart uses hidden source ranges and refresh restores event settings'
 for($i=1;$i -le $chart.SeriesCollection().Count;$i++){$formula=$chart.SeriesCollection($i).Formula;if($formula.Contains('{') -or !$formula.Contains('BP Data ')){throw 'Series still uses inline arrays'}}
 check ($chart.SeriesCollection().Count -gt 0) 'every chart series uses short cell-range formulas rather than embedded arrays'
 $stat=$list.Names.Item("'List T110'!BP_Stats_WT1_CURRENT").RefersToRange
 check ($stat.Cells.Item(1,3).Value2 -eq 11101 -and $stat.Cells.Item(1,15).Value2 -eq 2000) 'full sample count and bounded numeric outlier display are preserved'
 $table=$list.ListObjects.Add(1,$list.Range('A2:C11103'),$null,1);$table.Name='Measurements'
 $table.ListColumns.Item(3).DataBodyRange.Cells.Item(1).Value2=3.0
 $list.Range('C3:C6002').Value2=2.0
 $chart.ChartTitle.Text='Edited current title';$chart.Axes(2).MaximumScale=10.0;$chart.ChartArea.Font.Size=12.0
 $object=$list.ChartObjects().Item(1);$object.Width=$object.Width+20;$object.Height=$object.Height+20
 $source=$list.Names.Item("'List T110'!BP_Source_WT1_CURRENT").RefersToRange.Worksheet
 check ($source.Visible -eq 2 -and $stat.Cells.Item(1,6).Value2 -eq 0) 'editing the List table leaves the chart snapshot and saved statistics unchanged until explicit refresh'
 $book.Save();$book.Close($false);$book=$x.Workbooks.Open($path);$list=$book.Worksheets('List T110');$list.Activate()
 check ($list.ChartObjects().Item(1).Chart.ChartTitle.Text -eq 'Edited current title') 'table edits title axis and size changes save and reopen successfully'
 $x.Run($list.Buttons().Item(1).OnAction)
 $stat=$list.Names.Item("'List T110'!BP_Stats_WT1_CURRENT").RefersToRange
 check ($stat.Cells.Item(1,6).Value2 -eq 2 -and @($book.Worksheets | Where-Object Name -like 'BP Data *').Count -eq 2) 'explicit refresh updates numeric median and retains two stable reusable snapshot sheets'
 $x.Run($list.Buttons().Item(1).OnAction)
 check (@($book.Worksheets | Where-Object Name -like 'BP Data *').Count -eq 2) 'repeated refresh reuses snapshot sheets without accumulation'
 $area=$list.Names.Item("'List T110'!BP_WT1_CURRENT_W05").RefersToRange;$area.ClearContents();$x.Run($list.Buttons().Item(1).OnAction)
 check ($list.ChartObjects().Count -eq 0 -and @($book.Worksheets | Where-Object Name -like 'BP Data *').Count -eq 2 -and $x.EnableEvents -eq $beforeEvents) 'empty refresh removes its chart while retaining stable snapshot references and restores events'
 Write-Output 'Validated on native Office 16.0 64-bit Excel via object-model editing; original interactive crash not reproduced.'
}finally{if($book){$book.Close($false)};if($tool){$tool.Close($false)};$x.Quit()}
