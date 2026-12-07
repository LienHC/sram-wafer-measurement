$ErrorActionPreference='Stop'
$dir=$PSScriptRoot
function check($ok,$message){if(!$ok){throw $message};Write-Output "PASS $message"}
$tempdir=New-Item -ItemType Directory -Path (Join-Path ([IO.Path]::GetTempPath()) ([guid]::NewGuid().ToString()))
$p=Join-Path $tempdir.FullName 'bands.asc'
$writer=[IO.StreamWriter]::new($p,$false,[Text.Encoding]::ASCII)
try{
 $writer.WriteLine('LOT=DEMO.C WNO=1 STEP=1')
 $writer.WriteLine('TNO=110')
 for($i=0;$i -lt 7;$i++){$writer.WriteLine("X=$i Y=0 CURRENT="+(($i+1)*10)+"UA")}
 $writer.WriteLine('TNO=111')
 for($i=0;$i -lt 80;$i++){$writer.WriteLine("X="+($i%10)+" Y="+[math]::Floor($i/10)+" FCNTD: $i")}
 $writer.WriteLine('TNO=112')
 for($i=0;$i -lt 8;$i++){$writer.WriteLine("X=$i Y=0 VMIN="+(($i+1)/10)+"V")}
 $writer.WriteLine('X=8 Y=0 VMIN=99.99')
 $writer.WriteLine('X=9 Y=0 VMIN=-99.99')
 $writer.WriteLine('TNO=113 X=0 Y=0 VMIN=99.99')
 $writer.WriteLine('X=1 Y=0 VMIN=-99.99')
 $writer.WriteLine('X=2 Y=0 VMIN=****')

}finally{$writer.Dispose()}
$x=New-Object -ComObject Excel.Application
$x.DisplayAlerts=$false
try{
 $tool=$x.Workbooks.Open((Join-Path $dir 'SRAM_Wafer_Measurement_v2.8.1.xlsm'))
 $x.Visible=$true
 $cfg=$tool.Worksheets('Config');$cfg.Range('A5:D56').ClearContents()
 for($i=0;$i -lt 4;$i++){$cfg.Cells.Item($i+5,1).Value2=(110+$i)}
 $res=$x.Run("'"+$tool.Name+"'!VerifyBatch",$p,$tempdir.FullName,$false,65536)
 check (!$res.StartsWith('ERROR')) 'dynamic color reports import'
 $out=($res -split "\r?\n")[-1]
 $report=(Get-ChildItem $out -Filter '*.xlsx').FullName
 $a=$x.Workbooks.Open($report)
 $fbc=$a.Worksheets('T111 WT1');$cur=$a.Worksheets('T110 WT1');$vmin=$a.Worksheets('T112 WT1');$empty=$a.Worksheets('T113 WT1')
 check ($fbc.Range('WM_Lower').Cells.Item(1,1).Value2 -eq 0 -and $fbc.Range('WM_Upper').Cells.Item(1,1).Value2 -eq 10 -and $fbc.Range('WM_Lower').Cells.Item(8,1).Value2 -eq 70 -and $fbc.Range('WM_Upper').Cells.Item(8,1).Value2 -eq 80) 'eight linked count bands cover 0 through 79 without shared-boundary overlap'
 check ($cur.Range('WM_Lower').Cells.Item(1,1).Value2 -eq 10 -and $cur.Range('WM_Upper').Cells.Item(8,1).Value2 -eq 70 -and $cur.Range('WM_Status').Text.StartsWith('7 numeric')) 'current bands use only actual values and ignore axis coordinates and blank chips'
 check ([math]::Abs($vmin.Range('WM_Lower').Cells.Item(1,1).Value2-0.1) -lt 1e-12 -and [math]::Abs($vmin.Range('WM_Upper').Cells.Item(8,1).Value2-0.8) -lt 1e-12) 'continuous bounds use voltage data without Pass and dash sentinels'
 $labels=$fbc.Range('WM_Colors')
 check ($fbc.Range('B11').DisplayFormat.Interior.Color -eq $labels.Cells.Item(1,1).Interior.Color -and $fbc.Range('K11').DisplayFormat.Interior.Color -eq $labels.Cells.Item(1,1).Interior.Color -and $fbc.Range('B10').DisplayFormat.Interior.Color -eq $labels.Cells.Item(2,1).Interior.Color -and $fbc.Range('K4').DisplayFormat.Interior.Color -eq $labels.Cells.Item(8,1).Interior.Color) 'initial coloring assigns integer boundary values to matching bands'
 check ($vmin.Range('J11').Text -eq 'Pass' -and $vmin.Range('J11').DisplayFormat.Interior.Color -eq 16247773 -and $vmin.Range('K11').DisplayFormat.Interior.Color -eq 14277081 -and $vmin.Range('I11').DisplayFormat.Interior.Color -eq $vmin.Range('WM_Colors').Cells.Item(8,1).Interior.Color) 'VMIN maximum is included and special Pass and dash retain their colors'
 check ($x.WorksheetFunction.CountA($empty.Range('WM_Lower')) -eq 0 -and $x.WorksheetFunction.CountA($empty.Range('WM_Upper')) -eq 0 -and $empty.Range('WM_Status').Text.StartsWith('0 numeric')) 'maps without numeric data have empty bounds and remain usable'

 for($n=1;$n -le 8;$n++){
  $vmin.Range('WM_Lower').Cells.Item([int]$n,1).Value2=[double](($n-1)/10.0)
  $vmin.Range('WM_Upper').Cells.Item([int]$n,1).Value2=[double]($n/10.0)
 }
 $null=$x.Run("'"+$tool.Name+"'!ApplyMapColorBands",$vmin)
 check ($vmin.Range('B11').DisplayFormat.Interior.Color -eq $vmin.Range('WM_Colors').Cells.Item(2,1).Interior.Color -and $vmin.Range('I11').DisplayFormat.Interior.Color -eq $vmin.Range('WM_Colors').Cells.Item(8,1).Interior.Color) 'shared continuous endpoints enter the next band and final maximum stays included'

 $expectedColors=@(@(51,102,255),@(0,204,255),@(0,255,255),@(204,255,255),@(255,255,153),@(255,204,0),@(255,153,0),@(255,102,0))
 for($n=1;$n -le 8;$n++){
  $rgb=$expectedColors[$n-1];$ole=$rgb[0]+256*$rgb[1]+65536*$rgb[2]
  check ($labels.Cells.Item($n,1).Interior.Color -eq $ole) ("requested palette RGB at band "+$n)
 }
 check ($fbc.Range('A2').Interior.Color -eq 11851260 -and $fbc.Range('B3').Interior.Color -eq 14277081 -and $fbc.Range('A4').Interior.Color -eq 14277081) 'wafer title peach and both axes gray match requested RGB values'
 check ($fbc.Range('B11').DisplayFormat.Font.Color -eq 16777215 -and $labels.Cells.Item(1,1).Font.Color -eq 16777215) 'lowest color uses white text in map and legend'
 check ($cur.Range('B11').Text -eq '10.0' -and $vmin.Range('B11').Text -eq '0.1') 'Map decimal display follows magnitude rather than fixed two decimals'
 check ($cur.Range('B11').ShrinkToFit -and $vmin.Range('B11').ShrinkToFit -and $fbc.Range('A2').ShrinkToFit -and $fbc.Range('B3').ShrinkToFit -and $cur.Range('WM_Lower').Cells.Item(1,1).ShrinkToFit) 'data title axis and legend cells enable automatic text fitting'
 $before=$cur.Range('B11').DisplayFormat.Interior.Color
 $fbc.Range('WM_Upper').Cells.Item(1,1).Value2=5.0
 $fbc.Calculate()
 check ($fbc.Range('WM_Lower').Cells.Item(2,1).HasFormula -and $fbc.Range('WM_Upper').Cells.Item(2,1).Formula.Contains('ROUND') -and $fbc.Range('WM_Lower').Cells.Item(2,1).Value2 -eq 5 -and $fbc.Range('WM_Upper').Cells.Item(2,1).Value2 -eq 15 -and $fbc.Range('WM_AppliedUpper').Cells.Item(1,1).Value2 -eq 10) 'editing To to 5 immediately links next From to 5 and keeps applied colors unchanged until Apply'
 $labels.Cells.Item(1,1).MergeArea.Interior.Color=16711935
 $fbc.Activate()
 $x.Run($fbc.Buttons().Item(1).OnAction)
 check ($fbc.Range('B11').DisplayFormat.Interior.Color -eq 16711935 -and $fbc.Range('K11').DisplayFormat.Interior.Color -eq $labels.Cells.Item(2,1).Interior.Color) 'actual button callback applies edited ranges and label fill colors'
 check ($fbc.Range('G11').Value2 -eq 5 -and $fbc.Range('G11').DisplayFormat.Interior.Color -eq $labels.Cells.Item(2,1).Interior.Color) 'raw value 5 belongs to the next color when previous To and next From both equal 5'
 check ($cur.Range('B11').DisplayFormat.Interior.Color -eq $before -and $cur.Range('WM_Lower').Cells.Item(1,1).Value2 -eq 10) 'editing one map leaves another map independent'
 $fbc.Range('WM_Lower').Cells.Item(2,1).Value2=6.0
 $null=$x.Run("'"+$tool.Name+"'!ApplyMapColorBands",$fbc)
 check ($fbc.Range('WM_Status').Text.Contains('1 outside ranges') -and $fbc.Range('G11').DisplayFormat.Interior.Color -eq 16777215) 'unmatched values are reported and stay unfilled'
 $wrapper=@"
Public Function ColorErrorFixture(sh As Worksheet) As String
    On Error GoTo bad
    resetError
    ApplyMapColorBands sh
    ColorErrorFixture = "OK"
    Exit Function
bad:
    ColorErrorFixture = Err.Description
End Function
"@
 $tool.VBProject.VBComponents.Item('Measurement').CodeModule.AddFromString($wrapper)
 $fbc.Range('WM_Upper').Cells.Item(1,1).Value2=7.0
 $err=$x.Run("'"+$tool.Name+"'!ColorErrorFixture",$fbc)
 check ($err.Contains('overlap') -and $fbc.Range('WM_AppliedUpper').Cells.Item(1,1).Value2 -eq 5 -and $fbc.Range('B11').DisplayFormat.Interior.Color -eq 16711935) 'invalid overlapping bounds preserve previously applied colors'
 $fbc.Range('WM_Upper').Cells.Item(1,1).Value2=5.0
 $fbc.Range('WM_Lower').Cells.Item(2,1).Formula='='+$fbc.Range('WM_Upper').Cells.Item(1,1).Address($false,$false)
 $null=$x.Run("'"+$tool.Name+"'!ApplyMapColorBands",$fbc)
 $a.Save()
 $a.Close($false)
 $a=$x.Workbooks.Open($report)
 $fbc=$a.Worksheets('T111 WT1')
 check ($fbc.Range('B11').DisplayFormat.Interior.Color -eq 16711935 -and $fbc.Buttons().Item(1).OnAction.Contains('ApplyMapColors') -and $fbc.Range('WM_AppliedLower').EntireRow.Hidden) 'saved report retains scoped settings button and hidden applied snapshots'
 $fbc.Range('WM_Colors').Cells.Item(1,1).MergeArea.Interior.Color=16737843
 $fbc.Range('WM_Lower').Cells.Item(2,1).Value2=10.0
 $fbc.Range('WM_Upper').Cells.Item(1,1).Value2=10.0
 $null=$x.Run("'"+$tool.Name+"'!ApplyMapColorBands",$fbc)
 $fbc.Activate()
 [void]$fbc.UsedRange.Select()
 [void]$fbc.UsedRange.CopyPicture(1,2)
 Start-Sleep -Milliseconds 300
 $chart=$fbc.ChartObjects().Add(0,0,$fbc.UsedRange.Width,$fbc.UsedRange.Height)
 [void]$chart.Chart.Paste()
 Start-Sleep -Milliseconds 300
 check ($chart.Chart.Export((Join-Path $dir 'Map-color-preview.png'),'PNG')) 'native Excel color panel preview rendered'
 check ((Get-Item (Join-Path $dir 'Map-color-preview.png')).Length -gt 1000) 'color panel preview contains rendered content'
 $chart.Delete()
 $a.Close($false)
 $cfg.Range('A5:D56').ClearContents()
 $cfg.Range('A5').Value2='500'
 $examples=@('01.asc','lotB.asc') | ForEach-Object {Join-Path $dir "examples/$_"}
 $res=$x.Run("'"+$tool.Name+"'!VerifyBatch",($examples -join '|'),$tempdir.FullName,$false,65536)
 check (!$res.StartsWith('ERROR')) 'multiple LOT reports include color panels'
 $out=($res -split "\r?\n")[-1]
 $a=$x.Workbooks.Open((Get-ChildItem $out -Filter '*.xlsx').FullName)
 $map=$a.Worksheets('L01_T500 WT1')
 check ($map.Range('WM_Data_01').Worksheet.Name -eq $map.Name -and $map.Range('WM_Lower').Worksheet.Parent.Name -eq $a.Name) 'copied and renamed maps retain local references to the correct output workbook'
 $null=$x.Run("'"+$tool.Name+"'!ApplyMapColorBands",$map)
 check ($map.Range('WM_Status').Text.StartsWith('1 numeric')) 'recoloring works after LOT sheet prefixing and reopening'
 $renamed=Join-Path $tempdir.FullName 'RenamedTool.xlsm'
 $tool.SaveAs($renamed,52)
 $null=$x.Run("'"+$tool.Name+"'!SortMapSheets",$a)
 $map.Activate()
 $x.Run($map.Buttons().Item(1).OnAction)
 check ($map.Buttons().Item(1).OnAction.Contains('RenamedTool.xlsm')) 'Sort Maps reconnects color buttons after tool filename changes'

 $a.Close($false)
 $legacy=(Resolve-Path (Join-Path $dir '../WaferMeasurement/release-v2.3.0/Combined_LOT_Report_v2.3.0.xlsx')).Path
 $a=$x.Workbooks.Open($legacy,0)
 $oldMap=$a.Worksheets('L01_T500 WT1')
 $null=$x.Run("'"+$tool.Name+"'!ApplyMapColorBands",$oldMap)
 check ($oldMap.Range('WM_Lower').Rows.Count -eq 7) 'existing seven-band reports still recolor with the updated tool'
 $a.Close($false)
 $cfg=$tool.Worksheets('Config');$cfg.Range('A5:D56').ClearContents();$cfg.Range('A5').Value2=114
 $tiny=Join-Path $tempdir.FullName 'tiny.asc'
 @('LOT=DEMO.C WNO=1 STEP=1','TNO=114 X=0 Y=0 CURRENT=0.0000000000001UA','X=1 Y=0 CURRENT=0.0000000000002UA') | Set-Content $tiny -Encoding ascii
 $res=$x.Run("'"+$tool.Name+"'!VerifyBatch",$tiny,$tempdir.FullName,$false,65536)
 check (!$res.StartsWith('ERROR')) 'tiny currents import with display precision protection'
 $out=($res -split "\r?\n")[-1]
 $a=$x.Workbooks.Open((Get-ChildItem $out -Filter '*.xlsx').FullName)
 $tinyMap=$a.Worksheets('T114 WT1')
 check ($tinyMap.Range('B4').Value2 -eq 1e-13 -and $tinyMap.Range('B4').Text -eq '0.0000000000001') 'tiny numeric values retain their meaningful fractional digits'

 $a.Close($false)
 $cfg.Range('A5:D56').ClearContents();$cfg.Range('A5').Value2=115
 $display=Join-Path $tempdir.FullName 'display.asc'
 $samples=@('100.49','123.9','99.94','1.04','0.81','0.765','0','0.00000000000000000001','-0.765')
 $lines=[Collections.Generic.List[string]]::new();$lines.Add('LOT=DEMO.C WNO=1 STEP=1');$lines.Add('TNO=115')
 for($n=0;$n -lt $samples.Count;$n++){$lines.Add("X=$n Y=0 CURRENT="+$samples[$n]+'UA')}
 [IO.File]::WriteAllLines($display,$lines,[Text.Encoding]::ASCII)
 $res=$x.Run("'"+$tool.Name+"'!VerifyBatch",$display,$tempdir.FullName,$false,65536)
 check (!$res.StartsWith('ERROR')) 'mixed-magnitude numeric display fixture imports'
 $out=($res -split "\r?\n")[-1];$a=$x.Workbooks.Open((Get-ChildItem $out -Filter '*.xlsx').FullName,0);$map=$a.Worksheets('T115 WT1')
 $expected=@('100','124','99.9','1.0','0.81','0.765','0','1.0E-20','-0.765')
 for($n=0;$n -lt $expected.Count;$n++){
  $cell=$map.Cells.Item(4,[int]($n+2))
  check ($cell.Text -eq $expected[$n]) ('Map display '+$samples[$n]+' becomes '+$expected[$n])
  check ([math]::Abs($cell.Value2-[double]$samples[$n]) -le [math]::Abs([double]$samples[$n])*1e-14) 'display formatting preserves raw numeric value'
 }
 $a.Save();$a.Close($false);$a=$x.Workbooks.Open((Get-ChildItem $out -Filter '*.xlsx').FullName,0);$map=$a.Worksheets('T115 WT1')
 $map.Range('WM_Upper').Cells.Item(1,1).Value2=5.0;$map.Calculate()
 check ($map.Range('WM_Lower').Cells.Item(2,1).Value2 -eq 5 -and $map.Range('F4').Text -eq '0.81' -and $map.Range('G4').Text -eq '0.765') 'live linked formulas and fractional display survive saving and reopening'
 $a.Close($false)
 $cfg.Range('A5:D56').ClearContents();$cfg.Range('A5').Value2=116
 $small=Join-Path $tempdir.FullName 'onlytiny.asc'
 @('LOT=DEMO.C WNO=1 STEP=1','TNO=116 X=0 Y=0 CURRENT=1E-20UA','X=1 Y=0 CURRENT=2E-20UA') | Set-Content $small -Encoding ascii
 $res=$x.Run("'"+$tool.Name+"'!VerifyBatch",$small,$tempdir.FullName,$false,65536)
 check (!$res.StartsWith('ERROR')) 'all-tiny data uses sufficient ROUND precision without collapsing color ranges'
 $out=($res -split "\r?\n")[-1];$a=$x.Workbooks.Open((Get-ChildItem $out -Filter '*.xlsx').FullName,0);$map=$a.Worksheets('T116 WT1')
 check ($map.Range('WM_Lower').Cells.Item(1,1).Value2 -lt $map.Range('WM_Upper').Cells.Item(1,1).Value2 -and $map.Range('WM_Upper').Cells.Item(8,1).Value2 -ge 2e-20 -and $map.Range('WM_Status').Text.Contains('0 outside ranges')) 'tiny default ranges stay ordered and cover both nonzero values'
}finally{if($a){try{$a.Close($false)}catch{}};if($tool){$tool.Close($false)};$x.Quit()}
