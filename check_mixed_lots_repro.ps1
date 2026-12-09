$ErrorActionPreference='Stop';$dir=$PSScriptRoot
$x=New-Object -ComObject Excel.Application;$x.DisplayAlerts=$false
try{
 $tool=$x.Workbooks.Open((Join-Path $dir 'SRAM_Wafer_Measurement_v2.8.6.xlsm'))
 $cfg=$tool.Worksheets('Config');$cfg.Range('A5:D56').ClearContents();$cfg.Range('A5').Value2='110';$cfg.Range('A6').Value2='111';$cfg.Range('A7').Value2='112';$cfg.Range('A8').Value2='999'
 $temp=Join-Path $env:TEMP ([guid]::NewGuid().ToString());New-Item -ItemType Directory $temp | Out-Null
 $paths=@();$fixtures=@(@('FAX001',5,20),@('FAX002',5,10),@('FAX003',6,10),@('FAX001',5,10),@('FAX001',5,30))
 foreach($f in $fixtures){$p=Join-Path $temp ($f[0]+'_'+$f[1]+'_'+$f[2]+'.asc');$paths+=$p
 @("LOT=$($f[0])SUB WNO=$($f[1]) STEP=WT$($f[2])",'TNO=110 X=0 Y=0 CURRENT=12UA','X=1 Y=1 CURRENT=****','TNO=111 X=0 Y=0 FCNTD: 5','TNO=112 X=0 Y=0 VMIN=580MV','TNO=1000 X=0 Y=0 CATLST: 0100') | Set-Content $p -Encoding ascii
 }
 $res=$x.Run("'"+$tool.Name+"'!VerifyBatch",($paths -join '|'),$temp,$false,7);Write-Output $res
 if($res.StartsWith('ERROR')){throw $res}
 $book=$x.Workbooks.Open((Get-ChildItem (($res -split "\r?\n")[-1]) -Filter *.xlsx).FullName)
 foreach($s in $book.Worksheets){if($s.Name -match '#'){$s.Name+': '+$s.Range('A1').Text}}
}finally{if($book){$book.Close($false)};if($tool){$tool.Close($false)};$x.Quit()}
