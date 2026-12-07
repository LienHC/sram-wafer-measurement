param([string]$Workbook='SRAM_Wafer_Measurement_v2.8.1.xlsm')
$ErrorActionPreference='Stop'
$dir=$PSScriptRoot
function check($ok,$message){if(!$ok){throw $message};Write-Output "PASS $message"}
$x=New-Object -ComObject Excel.Application;$x.DisplayAlerts=$false
try{
 $tool=$x.Workbooks.Open((Join-Path $dir $Workbook),0)
 $files=@('01_step30.asc','25.asc','lotB.asc','01.asc') | ForEach-Object {Join-Path $dir "examples/$_"}
 $temp=Join-Path $env:TEMP ([guid]::NewGuid().ToString());$null=New-Item -ItemType Directory $temp
 $res=$x.Run("'"+$tool.Name+"'!VerifyBatch",($files -join '|'),$temp,$false,7)
 check (!$res.StartsWith('ERROR')) 'wafer-column Lists import across chunk boundaries'
 $folder=($res -split "\r?\n")[-1];$b=$x.Workbooks.Open((Get-ChildItem $folder -Filter *.xlsx).FullName,0)
 $rank=-1
 foreach($sheet in $b.Worksheets){
  $logical=$sheet.Name -replace '^L\d+_',''
  $next=if($logical -eq 'Index'){-1}elseif($logical.StartsWith('#')){0}elseif($logical -match '^T\d+ WT'){1}elseif($logical.StartsWith('List T')){2}else{3}
  check ($next -ge $rank) ('tab category order at '+$sheet.Name);$rank=$next
 }
 foreach($prefix in @('L01_','L02_')){
  foreach($t in @(500,501,502)){
   $sh=$b.Worksheets($prefix+'List T'+$t);$last=$sh.Cells($sh.Rows.Count,1).End(-4162).Row
   $wt=0;$kind='';$waferColumns=@{}
   for($r=1;$r -le $last;$r++){
    $first=$sh.Cells.Item($r,1).Text
    if($first -match ' / WT(\d+) (CURRENT|FCNTD|VMIN)'){$wt=[int]$Matches[1];$kind=$Matches[2];continue}
    if($first -eq 'X'){
     check ($sh.Cells.Item($r,2).Text -eq 'Y') 'List uses X Y followed by wafer columns'
     $waferColumns=@{};$cols=$sh.Cells($r,$sh.Columns.Count).End(-4159).Column
     for($c=3;$c -le $cols;$c++){$waferColumns[$c]=$sh.Cells.Item($r,$c).Text;check ($waferColumns[$c] -match '^#\d{2}$') 'List headings identify wafers only'}
     continue
    }
    foreach($c in $waferColumns.Keys){
     $source=$b.Worksheets($prefix+$waferColumns[$c]);$sourceCol=0;$sourceRow=0
     for($sc=3;$sc -le $source.Cells(2,$source.Columns.Count).End(-4159).Column;$sc++){
      if($source.Cells.Item(2,$sc).Value2 -eq $t -and $source.Cells.Item(2,$sc).Comment.Text().Contains("WT$wt $kind")){$sourceCol=$sc;break}
     }
     for($sr=3;$sr -le $source.Cells($source.Rows.Count,1).End(-4162).Row;$sr++){
      if($source.Cells.Item($sr,1).Value2 -eq $sh.Cells.Item($r,1).Value2 -and $source.Cells.Item($sr,2).Value2 -eq $sh.Cells.Item($r,2).Value2){$sourceRow=$sr;break}
     }
     $expected=if($sourceCol -gt 0 -and $sourceRow -gt 0){$source.Cells.Item($sourceRow,$sourceCol).Value2}else{$null}
     check ($sh.Cells.Item($r,$c).Value2 -eq $expected) ("T$t WT$wt $kind "+$waferColumns[$c]+' matches wafer source including missing values')
    }
   }
   $sh.Activate();check ($x.ActiveWindow.SplitRow -eq 2 -and $x.ActiveWindow.SplitColumn -eq 2 -and $x.ActiveWindow.FreezePanes) 'List freezes first title header and X Y'
  }
 }
 $w=$b.Worksheets('L01_#01')
 check ($w.Range('A1').MergeArea.Address() -eq '$A$1:$C$1' -and $w.Range('A1').Text -eq 'DEMO.A#01_WT1_WT2') 'compact wafer title merges A1 C1 with LOT wafer and WT'
 check ($w.AutoFilterMode -and $w.AutoFilter.Range.Row -eq 2) 'compact wafer row two has filter dropdowns'
 check ($w.Range('A3').Value2 -ne $null -and $w.Columns.Item(1).ColumnWidth -ge 8 -and $w.Columns.Item(3).ColumnWidth -ge 9) 'data starts at row three and axis CAT columns allow filter arrows'
 check ($w.Range('E2').Comment.Text().Contains('CURRENT (uA)')) 'current unit is retained in TNO comment rather than a separate row'
 $s=$b.Worksheets('L01_List T500');check ($s.Range('C2').Text -eq '#01' -and $s.Range('D2').Text -eq '#25' -and $s.Range('C3').Value2 -eq 12 -and $s.Range('D3').Value2 -eq 12) 'same coordinates align wafer 01 and 25 side by side'
 $x.Visible=$true;$s.Activate();[void]$s.UsedRange.CopyPicture(1,2);$chart=$s.ChartObjects().Add(0,0,$s.UsedRange.Width,$s.UsedRange.Height);[void]$chart.Chart.Paste();check ($chart.Chart.Export((Join-Path $dir 'List-preview.png'),'PNG')) 'native Excel wafer-column List preview rendered';$chart.Delete()
 $module=$tool.VBProject.VBComponents.Item('Measurement').CodeModule
 $wrapper=@"
Public Function ProgressFixture() As Boolean
    Dim saved As Variant, first As String, order As Variant, i As Long
    ThisWorkbook.Worksheets("Config").Range("D5:D29").ClearContents
    order = waferOrder()
    For i = 1 To 25
        If order(i) <> i Then Exit Function
    Next
    saved = Application.StatusBar
    running = True: lastFraction = 0: lastProgress = 0
    runStarted = CDbl(Date) + Timer / 86400#
    progress 0.8, "Map stage", True
    first = CStr(Application.StatusBar)
    Application.StatusBar = "FALSE"
    progress 0.5, "Writing stage"
    ProgressFixture = (InStr(first, "80%") > 0 And VarType(Application.StatusBar) = vbString And InStr(CStr(Application.StatusBar), "80%") > 0 And InStr(1, CStr(Application.StatusBar), "False", vbTextCompare) = 0)
    running = False: restoreStatus saved
End Function
"@
 $module.AddFromString($wrapper);check ($x.Run("'"+$tool.Name+"'!ProgressFixture")) 'blank Map priority sorts wafers ascending and progress recovers from FALSE without moving backward'
 $b.Close($false)
 $paths=@()
 foreach($wafer in @(1,25)){
  $asc=Join-Path $temp ("paging$wafer.asc");$paths+=$asc
  $start=if($wafer -eq 1){0}else{10}
  $lines=[Collections.Generic.List[string]]::new();$lines.Add("LOT=DEMO.P WNO=$wafer STEP=1");$lines.Add('TNO=110')
  for($cx=$start;$cx -lt $start+20;$cx++){$voltage=0.58+$cx/1000.0;$lines.Add("X=$cx Y=0 CURRENT="+$cx+"UA VMIN="+$voltage+'V')}
  [IO.File]::WriteAllLines($asc,$lines,[Text.Encoding]::ASCII)
 }
 $cfg=$tool.Worksheets('Config');$cfg.Range('A5:D56').ClearContents();$cfg.Range('A5').Value2=110
 $original=$module.Lines(1,$module.CountOfLines)
 $from=$original.IndexOf('Private Sub createItemLists(');$to=$original.IndexOf('Private Function mapBorderSpans(',$from)
 $limited=$original.Substring(0,$from)+[regex]::Replace($original.Substring($from,$to-$from),'(?i)sh\.Rows\.Count','15')+$original.Substring($to)
 check ($limited -ne $original) 'row limit injection changes the active List routine'
 $module.DeleteLines(1,$module.CountOfLines);$module.AddFromString($limited)
 $res=$x.Run("'"+$tool.Name+"'!VerifyBatch",($paths -join '|'),$temp,$false,7)
 check (!$res.StartsWith('ERROR')) 'small injected row limit exercises multi-block List continuation pages'
 $folder=($res -split "\r?\n")[-1];$b=$x.Workbooks.Open((Get-ChildItem $folder -Filter *.xlsx).FullName,0)
 $counts=@{CURRENT=0;VMIN=0};$pages=0
 foreach($sh in $b.Worksheets){
  if($sh.Name -notlike 'List T110*'){continue};$pages++;$kind=''
  check ($sh.UsedRange.Rows.Count -le 15) 'List continuation stays inside injected row limit'
  for($r=1;$r -le $sh.Cells($sh.Rows.Count,1).End(-4162).Row;$r++){
   $first=$sh.Cells.Item($r,1).Text
   if($first -match ' / WT1 (CURRENT|VMIN)'){$kind=$Matches[1];continue}
   if($first -eq 'X'){check ($sh.Cells.Item($r,3).Text -eq '#01' -and $sh.Cells.Item($r,4).Text -eq '#25') 'continuation repeats correct wafer headings';continue}
   $cx=[int]$sh.Cells.Item($r,1).Value2;$counts[$kind]++
   foreach($c in @(3,4)){
    $has=if($c -eq 3){$cx -lt 20}else{$cx -ge 10}
    $actual=$sh.Cells.Item($r,$c).Value2
    if($has){$expected=if($kind -eq 'CURRENT'){$cx}else{0.58+$cx/1000.0};check ([math]::Abs($actual-$expected) -lt 1e-12) 'continuation preserves aligned numeric values'}else{check ($null -eq $actual) 'missing wafer record stays blank on continuation'}
   }
  }
 }
 check ($pages -gt 1 -and $counts.CURRENT -eq 30 -and $counts.VMIN -eq 30) 'all thirty coordinate rows per measurement survive block and page boundaries'
 $plots=0
 foreach($sh in $b.Worksheets){if($sh.Name -notlike 'List T110*'){continue};foreach($key in @('WT1_CURRENT','WT1_VMIN')){try{$stats=$sh.Names.Item("'"+$sh.Name+"'!BP_Stats_"+$key).RefersToRange}catch{continue};$plots++;check ($stats.Cells.Item(1,3).Value2 -eq 20 -and $stats.Cells.Item(2,3).Value2 -eq 20) 'automatic List plots aggregate every continuation page for each wafer'}}
 check ($plots -eq 2) 'continuation sheets contain one complete plot per WT and type instead of page-local partial plots'
 $map=$b.Worksheets('T110 WT1 VMIN')
 check ([math]::Abs($map.Range('WM_Lower').Cells.Item(1,1).Value2-0.58) -lt 1e-12 -and $map.Range('WM_Upper').Cells.Item(8,1).Value2 -ge 0.609 -and $map.Range('WM_Status').Text.Contains('0 outside ranges')) 'formula-driven ranges start at 0.58 and cover all raw precision values'
 $module.DeleteLines(1,$module.CountOfLines);$module.AddFromString($original)
}finally{if($b){$b.Close($false)};if($tool){$tool.Close($false)};$x.Quit()}
