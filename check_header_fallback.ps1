param([string]$Workbook='SRAM_Wafer_Measurement_v2.8.1.xlsm')
$ErrorActionPreference='Stop';$dir=$PSScriptRoot
function check($ok,$message){if(!$ok){throw $message};Write-Output "PASS $message"}
$temp=Join-Path $env:TEMP ([guid]::NewGuid().ToString());$null=New-Item -ItemType Directory $temp
$paths=@();foreach($step in @(30,10,20)){$p=Join-Path $temp "step$step.asc";$paths+=$p;@("LOT=DEMO.HSUB WNO=1 STEP=$step",'TNO=110 X=0 Y=0 CURRENT=12UA') | Set-Content $p -Encoding ascii}
$x=New-Object -ComObject Excel.Application;$x.DisplayAlerts=$false
try{
 $tool=$x.Workbooks.Open((Join-Path $dir $Workbook),0);$cfg=$tool.Worksheets('Config');$cfg.Range('A5:D56').ClearContents();$cfg.Range('A5').Value2=110
 $module=$tool.VBProject.VBComponents.Item('Measurement').CodeModule;$original=$module.Lines(1,$module.CountOfLines)
 $merged=[regex]::Replace($original,'(?im)^(\d+\s+writeWaferHeaders sh,[^\r\n]+)','    sh.Range("C2:F2").Merge'+[Environment]::NewLine+'$1')
 check ($merged -ne $original) 'merged-header fault injection changes the wafer output path'
 $module.DeleteLines(1,$module.CountOfLines);$module.AddFromString($merged)
 $res=$x.Run("'"+$tool.Name+"'!VerifyBatch",($paths -join '|'),$temp,$false,7);if($res.StartsWith('ERROR')){throw $res}
 $folder=($res -split "\r?\n")[-1];$book=$x.Workbooks.Open((Get-ChildItem $folder -Filter *.xlsx).FullName,0);$w=$book.Worksheets('#01')
 check ($w.Range('F2').Comment.Text().Contains('WT1 CURRENT') -and $w.Range('G2').Comment.Text().Contains('WT2 CURRENT') -and $w.Range('H2').Comment.Text().Contains('WT3 CURRENT') -and $w.Range('A1').Text -eq 'DEMO.H#01_WT1_WT2_WT3') 'pre-existing header merges cannot block three-WT measurement headers or corrupt summary'
 $book.Close($false)
 $pattern='(?im)^(\d+)\s+target\.Value2 = data'
 $transient=[regex]::Replace($original,$pattern,'$1 If target.Columns.Count > 2 Then Err.Raise 1004, "Excel.Application", "Injected large header transfer failure" Else target.Value2 = data')
 check ($transient -ne $original) 'transient fault targets the actual WT header transfer'
 $module.DeleteLines(1,$module.CountOfLines);$module.AddFromString($transient)
 $res=$x.Run("'"+$tool.Name+"'!VerifyBatch",($paths -join '|'),$temp,$false,7);if($res.StartsWith('ERROR')){throw $res}
 $folder=($res -split "\r?\n")[-1];$book=$x.Workbooks.Open((Get-ChildItem $folder -Filter *.xlsx).FullName,0);$w=$book.Worksheets('#01')
 check ($w.Range('F3').Value2 -eq 12 -and $w.Range('G3').Value2 -eq 12 -and $w.Range('H3').Value2 -eq 12 -and $w.Range('F2').Comment.Text().Contains('WT1 CURRENT')) 'adaptive header batches recover repeated 1004 errors without losing WT data'
 $book.Close($false)
 $permanent=[regex]::Replace($original,$pattern,'$1 Err.Raise 1004, "Excel.Application", "Injected persistent header failure"')
 $module.DeleteLines(1,$module.CountOfLines);$module.AddFromString($permanent);$before=@(Get-ChildItem $temp -Directory).Count;$x.StatusBar='Original status'
 $res=$x.Run("'"+$tool.Name+"'!VerifyBatch",($paths -join '|'),$temp,$false,7)
 check ($res.StartsWith('ERROR') -and $res.Contains('1004 (0x3EC)') -and $res.Contains('Procedure: writeWaferHeaders') -and $res.Contains('LOT DEMO.H') -and $res.Contains('#01') -and $res.Contains('A2:A4') -and $res -match 'VBA line: [1-9][0-9]+' -and $res.Contains($paths[0])) 'persistent 1004 preserves its code with LOT wafer target range source files and numbered procedure'
 check (@(Get-ChildItem $temp -Directory).Count -eq $before -and $x.StatusBar -eq 'Original status') 'persistent header failure publishes no partial report and restores custom status'
 $module.DeleteLines(1,$module.CountOfLines);$module.AddFromString($original);$x.StatusBar=$false
 $res=$x.Run("'"+$tool.Name+"'!VerifyBatch",($paths -join '|'),$temp,$false,7)
 check (!$res.StartsWith('ERROR')) 'normal import recovers after a permanent header failure'
 $status=$x.StatusBar;check (!($status -is [string] -and $status.ToUpper() -eq 'FALSE')) 'default status restoration never leaves literal FALSE text'
}finally{if($book){try{$book.Close($false)}catch{}};if($tool){$tool.Close($false)};$x.Quit()}
