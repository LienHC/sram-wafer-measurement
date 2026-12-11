$ErrorActionPreference = 'Stop'
$root = $PSScriptRoot
$temp = Join-Path ([IO.Path]::GetTempPath()) ([guid]::NewGuid().ToString())
[void](New-Item -ItemType Directory $temp)

function Assert-Check($condition, $message) {
    if (!$condition) { throw $message }
}

function Find-Navigation($sheet, $caption) {
    foreach ($link in $sheet.Hyperlinks) {
        if ($link.TextToDisplay -eq $caption) {
            Assert-Check ($link.Type -eq 0 -and !$link.Address) "$caption uses a worksheet-local cell link"
            return $link
        }
    }
    throw "$caption is missing from $($sheet.Name)"
}

$asc = Join-Path $temp 'Unit_inputs.asc'
@'
LOT=UNIT01 WNO=1 STEP=1
TNO=500
X=0 Y=0 CURRENT=0.0012 A
X=1 Y=0 CURRENT=1.2mA
X=2 Y=0 CURRENT=1.2e3UA
X=3 Y=0 CURRENT=**** A
X=4 Y=0 CURRENT=#### A
TNO=501
X=0 Y=0 CURRENT=-0.002 A
X=1 Y=0 CURRENT=-2ma
X=2 Y=0 CURRENT=-2000ua
TNO=502
X=0 Y=0 VMIN=0.58 V
X=1 Y=0 VMIN=580 mV
X=2 Y=0 VMIN=5.8e5uV
X=3 Y=0 VMIN=****
X=4 Y=0 VMIN=99.99 V
X=5 Y=0 VMIN=-99990 mV
'@ | Set-Content -LiteralPath $asc -Encoding ascii

$excel = $null
$tool = $null
$report = $null
try {
    $excel = New-Object -ComObject Excel.Application
    $excel.DisplayAlerts = $false
    $excel.AskToUpdateLinks = $false
    $tool = $excel.Workbooks.Open((Join-Path $root 'SRAM_Wafer_Measurement_v2.8.10.xlsm'))
    $config = $tool.Worksheets.Item('Config')
    $config.Range('A5:C29').ClearContents()
    $config.Range('A5').Value2 = 500.0
    $config.Range('A6').Value2 = 501.0
    $config.Range('B6').Value2 = 'mA'
    $config.Range('A7').Value2 = 502.0
    $macro = "'" + $tool.Name + "'!"
    $result = $excel.Run(($macro + 'VerifyBatch'), $asc, $temp, $false, 7)
    Assert-Check ($result -like '1 report*') $result
    $path = (Get-ChildItem $temp -Recurse -Filter '*.xlsx' | Select-Object -First 1).FullName
    $report = $excel.Workbooks.Open($path, 0)
    $records = $report.Worksheets.Item('Records')
    $expected = @(1200,1200,1200,'CURRENT_OVER_RANGE','-',-2,-2,-2,0.58,0.58,0.58,'-',99.99,-99.99)
    for ($i = 0; $i -lt $expected.Count; $i++) {
        $row = $i + 2
        $actual = $records.Cells.Item($row,7).Value2
        if ($expected[$i] -is [string]) {
            Assert-Check ($actual -ceq $expected[$i]) "Incorrect special value on Records row $row"
        } else {
            Assert-Check (($actual -is [double]) -and ([Math]::Abs($actual - $expected[$i]) -lt 1e-9)) "Incorrect conversion on Records row $row"
        }
        $unit = if ($i -lt 5) { 'uA' } elseif ($i -lt 8) { 'mA' } else { 'V' }
        Assert-Check ($records.Cells.Item($row,8).Value2 -ceq $unit) "Incorrect unit on Records row $row"
    }
    Write-Output 'PASS CURRENT and VMIN conversions and special values'

    $map = $report.Worksheets.Item('T500 WT1')
    $before = (Find-Navigation $map 'Back to Index').Range.Address()
    [void]$excel.Run(($macro + 'SortMapSheets'), $report)
    Assert-Check ((Find-Navigation $map 'Back to Index').Range.Address() -eq $before) 'Repeated Sort Maps should reuse the navigation cell'
    $report.Save()
    $report.Close($false)
    $report = $null
    $tool.Close($false)
    $tool = $null

    $report = $excel.Workbooks.Open($path, 0)
    $workbookCount = $excel.Workbooks.Count
    $map = $report.Worksheets.Item('T500 WT1')
    $map.Activate()
    [void](Find-Navigation $map 'Go to List').Follow()
    Assert-Check ($excel.ActiveWorkbook.FullName -eq $path -and $excel.ActiveSheet.Name -eq 'List T500') 'Go to List should open the matching List in the report'
    [void](Find-Navigation $excel.ActiveSheet 'Back to Index').Follow()
    Assert-Check ($excel.ActiveWorkbook.FullName -eq $path -and $excel.ActiveSheet.Name -eq 'Index' -and $excel.Workbooks.Count -eq $workbookCount) 'Back to Index should open Index without opening another workbook'
    Write-Output 'PASS navigation after reopen with the VBA workbook closed'
} finally {
    if ($report) { $report.Close($false) }
    if ($tool) { $tool.Close($false) }
    if ($excel) { $excel.Quit() }
    Remove-Item -LiteralPath $temp -Recurse -Force
}
