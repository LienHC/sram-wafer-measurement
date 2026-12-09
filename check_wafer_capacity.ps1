$ErrorActionPreference='Stop';$dir=$PSScriptRoot
function check($ok,$message){if(!$ok){throw $message};Write-Output "PASS $message"}
$x=New-Object -ComObject Excel.Application;$x.DisplayAlerts=$false
try{
 $temp=Join-Path $env:TEMP ([guid]::NewGuid().ToString());New-Item -ItemType Directory $temp | Out-Null
 $fixtures=@(@('FAX001',5,20),@('FAX002',5,10),@('FAX003',6,10),@('FAX001',5,10),@('FAX001',5,30));$paths=@()
 foreach($f in $fixtures){$p=Join-Path $temp ($f[0]+'_'+$f[1]+'_'+$f[2]+'.asc');$paths+=$p;$lines=@("LOT=$($f[0])SUB WNO=$($f[1]) STEP=WT$($f[2])");for($t=110;$t -lt 260;$t++){$lines+="TNO=$t X=0 Y=0 CURRENT=$($f[2])UA"};$lines | Set-Content $p -Encoding ascii}
 foreach($version in @('2.8.6','2.8.7')){
  $tool=$x.Workbooks.Open((Join-Path $dir "SRAM_Wafer_Measurement_v$version.xlsm"));$cfg=$tool.Worksheets('Config');$cfg.Range('A5:D500').ClearContents();$data=New-Object 'object[,]' 150,1;for($i=0;$i -lt 150;$i++){$data[$i,0]=[double](110+$i)};$cfg.Range('A5:A154').Value2=$data
  $module=$tool.VBProject.VBComponents.Item('Measurement').CodeModule;$original=$module.Lines(1,$module.CountOfLines)
  $legacy='    b.SaveAs fs.BuildPath(parent, "legacy-" & lotNumber & ".xls"), xlExcel8'+[Environment]::NewLine+'    b.Close False: Set b = Workbooks.Open(fs.BuildPath(parent, "legacy-" & lotNumber & ".xls"))'+[Environment]::NewLine
  $pattern=if($version -eq '2.8.6'){'(?im)^\d+\s+b\.Styles\("Normal"\)\.Font\.Name[^\r\n]*'}else{'(?im)^\s*ensureModernReportBook b, stage, lotNumber, temporaryBooks[^\r\n]*'}
  $rx=[regex]::new($pattern);$modified=$rx.Replace($original,[System.Text.RegularExpressions.MatchEvaluator]{param($m) $legacy+$m.Value},1)
  check ($modified -ne $original) 'legacy-capacity injection targets the actual workbook creation path'
  if($version -eq '2.8.7'){
   $modified=[regex]::Replace($modified,'(?im)^(\d+\s+writeWaferHeaders sh,[^\r\n]*)','$1'+[Environment]::NewLine+'    Err.Raise vbObjectError + 501, "CapacityProbe", "Capacity OK: " & sh.Cells(4, sh.Columns.Count).End(xlToLeft).Column')
  }
  $module.DeleteLines(1,$module.CountOfLines);$module.AddFromString($modified)
  $res=$x.Run("'"+$tool.Name+"'!VerifyBatch",($paths -join '|'),$temp,$false,7)
  if($version -eq '2.8.6'){
   check ($res.StartsWith('ERROR') -and $res.Contains('VBA line: 9880') -and $res.Contains('Wafer output exceeds')) 'v2.8.6 reproduces line 9880 when a legacy sheet has only 256 columns'
  }else{
   check ($res.Contains('Capacity OK: 455')) 'upgraded workbook writes all 455 headers before any Map generation'
   $cfg.Range('A5:A154').ClearContents();$cfg.Range('A5').Value2='110'
   $modified=$rx.Replace($original,[System.Text.RegularExpressions.MatchEvaluator]{param($m) $legacy+$m.Value},1)
   $module.DeleteLines(1,$module.CountOfLines);$module.AddFromString($modified)
   $res=$x.Run("'"+$tool.Name+"'!VerifyBatch",($paths -join '|'),$temp,$false,7)
   if($res.StartsWith('ERROR')){throw $res}
   $folder=($res -split "\r?\n")[-1];$outputs=@(Get-ChildItem $folder -File)
   check ($outputs.Count -eq 1 -and $outputs[0].Extension -eq '.xlsx') 'modern capacity conversion publishes exactly one report without scratch workbooks'
   $book=$x.Workbooks.Open($outputs[0].FullName)
   foreach($name in @('L01_#05','L02_#05','L03_#06')){check ($book.Worksheets($name).Cells.Columns.Count -eq 16384) 'each LOT output has full modern worksheet capacity'}
   check ($book.Worksheets('L01_#05').Range('A1').Text -eq 'FAX001#05_WT1_WT2_WT3') 'three WTs remain grouped within FAX001 wafer 05'
   check ($book.Worksheets('L02_#05').Range('D3').Value2 -eq 10 -and $book.Worksheets('L03_#06').Range('D3').Value2 -eq 10) 'other LOTs sharing wafer numbers retain independent values'
   $book.Close($false);$book=$null
  }
  $module.DeleteLines(1,$module.CountOfLines);$module.AddFromString($original);$tool.Close($false);$tool=$null
 }
}finally{if($book){$book.Close($false)};if($tool){$tool.Close($false)};$x.Quit()}

