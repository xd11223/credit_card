# Export this project document through a separate, hidden native Word instance.
$ErrorActionPreference = 'Stop'
$signoffRoot = Split-Path -Parent $PSScriptRoot
$signoffStem = '信用卡代收平台功能範圍暨驗收簽署書_v1.0_2026-11-26'
$signoffInput = Join-Path $signoffRoot ('output/docx/' + $signoffStem + '.docx')
$signoffOutput = Join-Path $signoffRoot ('output/pdf/' + $signoffStem + '.pdf')
if (-not (Test-Path -LiteralPath $signoffInput)) { throw 'Build DOCX first.' }
$signoffWord = New-Object -ComObject Word.Application
$signoffWord.Visible = $false
$signoffWord.DisplayAlerts = 0
$signoffDoc = $null
try {
    $signoffDoc = $signoffWord.Documents.Open($signoffInput, $false, $true)
    $signoffDoc.Repaginate()
    $signoffDoc.ExportAsFixedFormat($signoffOutput, 17)
    Write-Output ('PDF pages: ' + $signoffDoc.ComputeStatistics(2))
} finally {
    if ($null -ne $signoffDoc) { $signoffDoc.Close(0) }
    $signoffWord.Quit()
}
