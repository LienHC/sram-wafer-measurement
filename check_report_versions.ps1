$ErrorActionPreference = 'Stop'
$temp = Join-Path ([IO.Path]::GetTempPath()) ([guid]::NewGuid().ToString())
[void](New-Item -ItemType Directory $temp)
$excel = $null
$tool = $null
$collision = $null

function Import-Report($outputParent = $temp) {
    $result = $excel.Run($macro, $source, $outputParent, $false, 7)
    if ($result -notlike '1 report*') { throw $result }
    $folder = ($result -split '\r?\n')[-1]
    $files = @(Get-ChildItem -LiteralPath $folder -File -Filter '*.xlsx')
    if ($files.Count -ne 1) { throw "Expected one report in $folder" }
    return $files[0]
}

try {
    $excel = New-Object -ComObject Excel.Application
    $excel.DisplayAlerts = $false
    $tool = $excel.Workbooks.Open((Join-Path $PSScriptRoot 'SRAM_Wafer_Measurement_v2.8.12.xlsm'))
    $macro = "'" + $tool.Name + "'!VerifyBatch"
    $source = Join-Path $PSScriptRoot 'examples/01.asc'
    $otherFolder = Join-Path $temp 'Open workbooks'
    [void](New-Item -ItemType Directory $otherFolder)
    $legacyName = 'DEMO.A_WT1_1pcs_TNOdata_' + (Get-Date -Format yyyyMMdd) + '.xlsx'
    $collision = $excel.Workbooks.Add(-4167)
    $collision.SaveAs((Join-Path $otherFolder $legacyName), 51)
    $first = Import-Report
    if ($collision.Name -ne $legacyName) { throw 'Open legacy workbook was changed' }
    $collision.Close($false)
    $collision = $null
    $hash = (Get-FileHash -LiteralPath $first.FullName).Hash
    $second = Import-Report
    if ($first.Name -notmatch '_v001\.xlsx$' -or $second.Name -ne ($first.Name -replace '_v001\.xlsx$', '_v002.xlsx')) {
        throw 'Repeated imports did not get v001 and v002'
    }
    if ((Get-FileHash -LiteralPath $first.FullName).Hash -ne $hash) { throw 'First report was modified' }
    Remove-Item -LiteralPath $first.DirectoryName -Recurse
    $third = Import-Report
    if ($third.Name -ne ($first.Name -replace '_v001\.xlsx$', '_v003.xlsx')) { throw 'Version was reused after an earlier report was removed' }
    $isolated = Join-Path $temp 'New output'
    [void](New-Item -ItemType Directory $isolated)
    $collision = $excel.Workbooks.Add(-4167)
    $collision.SaveAs((Join-Path $otherFolder $first.Name), 51)
    $next = Import-Report $isolated
    if ($next.Name -ne $second.Name -or $collision.Name -ne $first.Name) {
        throw 'The output did not skip a version open from another folder'
    }
    Write-Output 'PASS repeated imports and open-workbook filename collision handling'
} finally {
    if ($collision) { $collision.Close($false) }
    if ($tool) { $tool.Close($false) }
    if ($excel) { $excel.Quit() }
    Remove-Item -LiteralPath $temp -Recurse -Force
}
