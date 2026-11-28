#Requires -Version 5.1
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
. "$PSScriptRoot\..\lib\PptxCore.ps1"

$testDir = 'C:\Users\franc\Documents\test_generateur_pptx'
if (-not (Test-Path -LiteralPath (Join-Path $testDir 'pp1p.pptx'))) {
    Write-Host 'Skip: test files not found'
    exit 0
}

$sources = @(
    [PSCustomObject]@{ Path = (Join-Path $testDir 'pp1p.pptx'); Page = 1 }
    [PSCustomObject]@{ Path = (Join-Path $testDir 'pp2p.pptx'); Page = 2 }
    [PSCustomObject]@{ Path = (Join-Path $testDir 'pp3p.pptx'); Page = 3 }
    [PSCustomObject]@{ Path = (Join-Path $testDir 'pp4p.pptx'); Page = 1 }
)

$result = Invoke-PptxSlideCompilation `
    -TemplatePath (Join-Path $testDir 'ppMaquette.pptx') `
    -OutputPath (Join-Path $testDir 'pp1p_compile_fixtest.pptx') `
    -Sources $sources

if ($result.FinalSlideCount -ne 4) {
    throw "Expected 4 slides, got $($result.FinalSlideCount)"
}

Write-Host "OK: $($result.FinalSlideCount) slides"
