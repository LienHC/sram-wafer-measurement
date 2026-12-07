param([string]$Workbook='SRAM_Wafer_Measurement_v2.8.1.xlsm')
$ErrorActionPreference='Stop'
$dir=$PSScriptRoot
function check($ok,$message){if(!$ok){throw $message};Write-Output "PASS $message"}
$testDir=New-Item -ItemType Directory -Path (Join-Path ([IO.Path]::GetTempPath()) ([guid]::NewGuid().ToString()))
$x=New-Object -ComObject Excel.Application
$x.DisplayAlerts=$false
try{
 $b=$x.Workbooks.Open((Join-Path $dir $Workbook))
 $x.Visible=$true
 $cfg=$b.Worksheets('Config')
 $cfg.Range('A5:D56').ClearContents()
 $cfg.Range('A5').Value2='110'
 $before=@(Get-ChildItem $env:TEMP -Filter 'sram_rows_*' -File | ForEach-Object FullName)
 $module=$b.VBProject.VBComponents.Item('Measurement').CodeModule
 $wrapper=@'
Public Function StoreRoundTrip() As Boolean
    Dim store As New RecordStore, result As Variant, text As String
    text = ChrW(28204) & ChrW(35430) & vbTab & vbCrLf & ChrW(1) & "t" & vbNullChar & String$(70000, "A")
    store.Add Array(text, -0.0000000000000123, Empty, "", "Pass", "-", "C:\temp\literal")
    store.ResetRead
    If Not store.ReadNext(result) Then Exit Function
    StoreRoundTrip = (result(0) = text And result(1) = -0.0000000000000123 And IsEmpty(result(2)) And result(3) = "" And result(4) = "Pass" And result(5) = "-" And result(6) = "C:\temp\literal")
    store.ResetRead
    If Not store.ReadNext(result) Then StoreRoundTrip = False
    store.CloseStore
End Function
'@
 $module.AddFromString($wrapper)
 $module.AddFromString('Public Function StreamingOfficeBitness() As String' + [Environment]::NewLine + 'StreamingOfficeBitness = officeBitness()' + [Environment]::NewLine + 'End Function')
 Write-Output ('Tested Office architecture: '+$x.Run("'"+$b.Name+"'!StreamingOfficeBitness"))
 check ($x.Run("'"+$b.Name+"'!StoreRoundTrip")) 'disk record store round-trips Unicode control characters long text empty fields and numeric values'
 $asc=Join-Path $testDir.FullName 'chips.asc'
 $writer=[IO.StreamWriter]::new($asc,$false,[Text.Encoding]::ASCII)
 try{
  $writer.WriteLine('LOT=FAX841A WNO=1 STEP=1')
  $writer.WriteLine('TNO=110')
  for($i=1;$i -le 4500;$i++){
   $cx=($i-1)%75
   $cy=[math]::Floor(($i-1)/75)
   $writer.WriteLine("X=$cx Y=$cy FCNTD: $i")
  }
 }finally{$writer.Dispose()}
 $res=$x.Run("'"+$b.Name+"'!VerifyBatch",$asc,$testDir.FullName,$false,65536)
 check (!$res.StartsWith('ERROR')) '4500 unique chips import with bounded wafer arrays'
 $out=($res -split "\r?\n")[-1]
 $a=$x.Workbooks.Open((Get-ChildItem $out -Filter '*.xlsx').FullName)
 $w=$a.Worksheets('#01')
 foreach($i in @(1999,2000,2001,3999,4000,4001,4500)){
  check ($w.Cells.Item(4+$i,4).Value2 -eq $i -and $w.Cells.Item(4+$i,1).Value2 -eq (($i-1)%75) -and $w.Cells.Item(4+$i,2).Value2 -eq [math]::Floor(($i-1)/75)) ("wafer batch boundary preserves chip identity and value at record "+$i)
 }
 $a.Close($false)
 $bad=Join-Path $testDir.FullName 'bad.asc'
 @('LOT=FAX841A WNO=1 STEP=1','TNO=110 X=1 Y=1 FCNTD: INVALID') | Set-Content $bad -Encoding ascii
 $res=$x.Run("'"+$b.Name+"'!VerifyBatch",$bad,$testDir.FullName,$false,65536)
 check ($res.StartsWith('ERROR')) 'malformed input reports failure'
 $after=@(Get-ChildItem $env:TEMP -Filter 'sram_rows_*' -File | Where-Object {$_.FullName -notin $before})
 check ($after.Count -eq 0) 'disk stores cleaned after normal execution and parse failure'
 $wide=Join-Path $testDir.FullName 'wide.asc'
 @('LOT=FAX841A WNO=1 STEP=1','TNO=110 X=0 Y=0 FCNTD: 7','X=199 Y=199 FCNTD: 9') | Set-Content $wide -Encoding ascii
 $res=$x.Run("'"+$b.Name+"'!VerifyBatch",$wide,$testDir.FullName,$false,65536)
 check (!$res.StartsWith('ERROR')) 'large map rectangle imports in bounded row bands'
 $out=($res -split "\r?\n")[-1]
 $a=$x.Workbooks.Open((Get-ChildItem $out -Filter '*.xlsx').FullName)
 $map=$a.Worksheets('T110 WT1')
 check ($map.Cells.Item(4,201).Value2 -eq 9 -and $map.Cells.Item(203,2).Value2 -eq 7 -and $map.Cells.Item(103,1).Value2 -eq 100 -and $null -eq $map.Cells.Item(104,2).Value2) 'map values axes and blanks remain correct across bounded map bands'
 $a.Close($false)

}finally{if($a){try{$a.Close($false)}catch{}};if($b){$b.Close($false)};$x.Quit()}
