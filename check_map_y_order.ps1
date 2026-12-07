$ErrorActionPreference='Stop';$dir=$PSScriptRoot
$x=New-Object -ComObject Excel.Application;$x.DisplayAlerts=$false
try{
 $tool=$x.Workbooks.Open((Join-Path $dir 'SRAM_Wafer_Measurement_v2.8.5.xlsm'))
 $folder=Get-ChildItem $dir -Directory -Filter 'Wafer Report *' | Sort-Object LastWriteTime -Descending | Select-Object -First 1
 $demoPath=(Get-ChildItem $folder.FullName -Filter *.xlsx).FullName
 $temp=Join-Path $env:TEMP ([guid]::NewGuid().ToString());New-Item -ItemType Directory $temp | Out-Null
 $asc=Join-Path $temp 'ascending.asc'
 @('LOT=FAX841SUB WNO=10 STEP=1','TNO=110 X=1 Y=-2 FCNTD: 12','X=1 Y=0 FCNTD: 20','X=1 Y=3 FCNTD: 30','TNO=1000 X=0 Y=1 CATLST: 0100') | Set-Content $asc -Encoding ascii
 $cfg=$tool.Worksheets('Config');$cfg.Range('A5:D56').ClearContents();$cfg.Range('A5').Value2='110'
 $res=$x.Run("'"+$tool.Name+"'!VerifyBatch",$asc,$temp,$false,7);if($res.StartsWith('ERROR')){throw $res}
 $book=$x.Workbooks.Open((Get-ChildItem (($res -split "\r?\n")[-1]) -Filter *.xlsx).FullName)
 $map=$book.Worksheets('T110 WT1')
 for($i=0;$i -le 5;$i++){if($map.Cells.Item(4+$i,1).Value2 -ne -2+$i){throw 'Y labels not ascending'}}
 Write-Output 'PASS Map Y coordinates ascend from -2 to 3 from top to bottom'
 if($map.Range('C4').Value2 -ne 12 -or $map.Range('C6').Value2 -ne 20 -or $map.Range('C9').Value2 -ne 30){throw 'Chip values misaligned'}
 Write-Output 'PASS chip values stay aligned to original X Y coordinates'
 if($map.Range('B7').Value2 -ne $null -or $map.Range('B7').Borders.Item(9).LineStyle -ne -4115){throw 'Blank shape border misaligned'}
 Write-Output 'PASS CAT-only blank cell retains dashed wafer shape borders at matching Y'
 $book.Close($false);$book=$x.Workbooks.Open($demoPath)
 foreach($s in $book.Worksheets){for($i=1;$i -le $s.Buttons().Count;$i++){$button=$s.Buttons().Item($i);$macro=($button.OnAction -split '!')[-1];$button.OnAction="'SRAM_Wafer_Measurement_v2.8.5.xlsm'!$macro"}}
 $book.Worksheets('Index').Activate();$book.SaveAs((Join-Path $dir 'demo/Combined_LOT_Report.xlsx'),51)
}finally{if($book){$book.Close($false)};if($tool){$tool.Close($false)};$x.Quit()}
