$ErrorActionPreference = 'Stop'
$temp = Join-Path ([IO.Path]::GetTempPath()) ([guid]::NewGuid().ToString())
[void](New-Item -ItemType Directory $temp)
$excel = $null
$tool = $null

function Import-Report {
    $result = $excel.Run($macro, $source, $temp, $false, 7)
    if ($result -notlike '1 report*') { throw $result }
    $folder = ($result -split '\r?\n')[-1]
    $files = @(Get-ChildItem -LiteralPath $folder -File -Filter '*.xlsx')
    if ($files.Count -ne 1) { throw "Expected one report in $folder" }
    return $files[0]
}

try {
    $excel = New-Object -ComObject Excel.Application
    $excel.DisplayAlerts = $false
    $tool = $excel.Workbooks.Open((Join-Path $PSScriptRoot 'SRAM_Wafer_Measurement_v2.8.11.xlsm'))
    $macro = "'" + $tool.Name + "'!VerifyBatch"
    $source = Join-Path $PSScriptRoot 'examples/01.asc'
    $first = Import-Report
    $hash = (Get-FileHash -LiteralPath $first.FullName).Hash
    $second = Import-Report
    if ($first.Name -notmatch '_v001\.xlsx$' -or $second.Name -ne ($first.Name -replace '_v001\.xlsx$', '_v002.xlsx')) {
        throw 'Repeated imports did not get v001 and v002'
    }
    if ((Get-FileHash -LiteralPath $first.FullName).Hash -ne $hash) { throw 'First report was modified' }
    Remove-Item -LiteralPath $first.DirectoryName -Recurse
    $third = Import-Report
    if ($third.Name -ne ($first.Name -replace '_v001\.xlsx$', '_v003.xlsx')) { throw 'Version was reused after an earlier report was removed' }
    Write-Output 'PASS versions increase for identical input and preserve published reports'
} finally {
    if ($tool) { $tool.Close($false) }
    if ($excel) { $excel.Quit() }
    Remove-Item -LiteralPath $temp -Recurse -Force
}
