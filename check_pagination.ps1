param([string]$Workbook='SRAM_Wafer_Measurement_v2.8.1.xlsm')
$ErrorActionPreference='Stop'
$dir=$PSScriptRoot
function check($ok,$message) {if(!$ok){throw $message};Write-Output "PASS $message"}
$testDir=New-Item -ItemType Directory -Path (Join-Path ([IO.Path]::GetTempPath()) ([guid]::NewGuid().ToString()))
$x=New-Object -ComObject Excel.Application
$x.DisplayAlerts=$false
try{
 $tool=$x.Workbooks.Open((Join-Path $dir $Workbook))
 $x.Visible=$true
 $module=$tool.VBProject.VBComponents.Item('Measurement').CodeModule
 $wrapper=@'
Public Function PaginationFixture(ByVal destination As String) As String
    Dim rows As New RecordStore, book As Workbook, raw As Worksheet, i As Long, text As String
    On Error GoTo bad
    Set book = Workbooks.Add(xlWBATWorksheet)
    Set raw = book.Worksheets(1): raw.Name = "Records"
    raw.Columns("I").NumberFormat = "@"
    rows.Add Array("Source file", "Line", "WT", "TNO", "X", "Y", "Value", "Unit", "Raw record", "Measurement")
    For i = 1 To 1048580
        text = "X=1 Y=1 FCNTD: 0"
        If i = 1048580 Then text = text & String$(70000, "Z")
        rows.Add Array("pagination.asc", i, 1, 110, 1, 1, 0, "", text, "FCNTD")
    Next
    writeRows raw, rows, 1, 10
    book.SaveAs destination, xlOpenXMLWorkbook
    book.Close False
    PaginationFixture = "OK"
    Exit Function
bad:
    PaginationFixture = "ERROR " & Err.Number & " " & Err.Description
    On Error Resume Next
    If Not book Is Nothing Then book.Close False
End Function
'@
 $module.AddFromString($wrapper)
 $dest=Join-Path $testDir.FullName 'pagination.xlsx'
 $timer=[Diagnostics.Stopwatch]::StartNew()
 $res=$x.Run("'"+$tool.Name+"'!PaginationFixture",$dest)
 Write-Output $res
 check ($res -eq 'OK') '1048580 data records written across actual Excel row limit'
 $a=$x.Workbooks.Open($dest)
 $first=$a.Worksheets('Records')
 $last=$a.Worksheets('Records 2')
 check ($first.UsedRange.Rows.Count -eq 1048576 -and $last.UsedRange.Rows.Count -eq 6) 'page one fills 1048576 rows and second page contains repeated heading plus five data rows'
 check ($first.Cells.Item(1048576,2).Value2 -eq 1048575 -and $last.Range('B2').Value2 -eq 1048576 -and $last.Range('B6').Value2 -eq 1048580) 'boundary source identities remain contiguous without duplicates or omissions'
 check ($last.Range('A1').Text -eq 'Source file' -and $last.UsedRange.Columns.Count -eq 10 -and $last.Range('G6').Value2 -eq 0) 'continuation page retains all columns heading and measured zero'
 $extra=$a.Worksheets('Raw Continuation')
 check ($extra.Range('G2').Text -eq 'Records 2' -and $extra.Range('A2').Value2 -eq 6 -and $extra.Range('C2').Value2 -eq 1048580) 'oversized raw continuation points to correct paginated sheet and row'
 $reconstructed=$last.Range('I6').Value2+$extra.Range('F2').Value2+$extra.Range('F3').Value2
 check ($reconstructed -eq ('X=1 Y=1 FCNTD: 0'+('Z'*70000))) 'long raw text reconstructs exactly beyond the worksheet row limit'
 Write-Output ("Elapsed seconds: "+$timer.Elapsed.TotalSeconds)
 Write-Output ("Report: "+$dest)
}finally{if($a){$a.Close($false)};if($tool){$tool.Close($false)};$x.Quit()}
