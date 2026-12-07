$ErrorActionPreference='Stop'
$dir=$PSScriptRoot
function check($ok,$message){if(!$ok){throw $message};Write-Output "PASS $message"}
$x=New-Object -ComObject Excel.Application;$x.DisplayAlerts=$false
try{
 $b=$x.Workbooks.Open((Join-Path $dir 'SRAM_Wafer_Measurement_v2.8.1.xlsm'),0)
 $module=$b.VBProject.VBComponents.Item('Measurement').CodeModule
 $original=$module.Lines(1,$module.CountOfLines)
 $wrapper=@'
Public Function MergedDisplayFixture() As Boolean
    Dim sh As Worksheet
    Set sh = ThisWorkbook.Worksheets.Add
    sh.Range("A1:B1").Merge: sh.Range("A1").Value2 = "first"
    sh.Range("A2:B2").Merge: sh.Range("A2").Value2 = "second"
    tryShrinkToFit sh.Range("A1:A2")
    MergedDisplayFixture = (sh.Range("A1").Value2 = "first" And sh.Range("A2").Value2 = "second" And sh.Range("A1").MergeArea.Rows.Count = 1)
    sh.Protect "fixture"
    tryShrinkToFit sh.Range("D1")
    sh.Unprotect "fixture"
    Application.DisplayAlerts = False
    sh.Delete
End Function
'@
 $module.AddFromString($wrapper)
 check ($x.Run("'"+$b.Name+"'!MergedDisplayFixture")) 'mixed merged ranges preserve separate values and protected ranges do not interrupt formatting'
 $fault=[regex]::Replace($original,'(?m)^(\d+)\s+displayRange\.ShrinkToFit = True','$1 Err.Raise 1004, "Excel.Application", "Unable to set ShrinkToFit"')
 check ($fault -ne $original) 'fault injection targets only the optional ShrinkToFit setter'
 $module.DeleteLines(1,$module.CountOfLines);$module.AddFromString($fault)
 $temp=Join-Path $env:TEMP ([guid]::NewGuid().ToString());$null=New-Item -ItemType Directory $temp
 $files=@('01_step30.asc','25.asc','lotB.asc','01.asc') | ForEach-Object {Join-Path $dir "examples/$_"}
 $res=$x.Run("'"+$b.Name+"'!VerifyBatch",($files -join '|'),$temp,$false,7)
 check (!$res.StartsWith('ERROR') -and $res.Contains('24 source records')) 'every ShrinkToFit call can raise Excel 1004 without aborting a complete multi-LOT report'
 $out=($res -split "\r?\n")[-1];$a=$x.Workbooks.Open((Get-ChildItem $out -Filter *.xlsx).FullName,0)
 check ($a.Worksheets('L01_Records').UsedRange.Rows.Count+$a.Worksheets('L02_Records').UsedRange.Rows.Count -eq 26) 'all 24 audit records remain after optional formatting failures'
 check ($a.Worksheets('L01_#01').Range('E5').Value2 -eq 12 -and $a.Worksheets('L01_List T500').Range('C3').Value2 -eq 12) 'wafer and List values remain intact after display failures'
 $map=$a.Worksheets('L01_T502 WT1')
 check ($map.Range('B4').Text -eq 'Pass' -and $map.Range('E5').Value2 -eq 0.58 -and $map.Range('E5').NumberFormat -like '[[]>=100[]]*') 'Map sentinel and adaptive data formatting survive display failures'
 $map.Activate();check ($a.Windows(1).Zoom -eq 100 -and $a.Windows(1).FreezePanes) 'Map zoom and frozen title remain usable without shrinking'
 $a.Close($false)
 $module.DeleteLines(1,$module.CountOfLines);$module.AddFromString($original)
}finally{if($a){try{$a.Close($false)}catch{}};if($b){$b.Close($false)};$x.Quit()}
