#Requires -Version 5.1
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

Add-Type -AssemblyName System.IO.Compression.FileSystem
. "$PSScriptRoot\..\lib\PptxCore.ps1"

$testDir = 'C:\Users\franc\Documents\test_generateur_pptx'
$outputPath = Join-Path $testDir 'pp2p_compile_test.pptx'
if (Test-Path -LiteralPath $outputPath) {
    Remove-Item -LiteralPath $outputPath -Force
}

$sources = @(
    [PSCustomObject]@{ Path = (Join-Path $testDir 'pp2p.pptx'); Page = 1 }
    [PSCustomObject]@{ Path = (Join-Path $testDir 'pp3p.pptx'); Page = 1 }
    [PSCustomObject]@{ Path = (Join-Path $testDir 'pp4p.pptx'); Page = 1 }
    [PSCustomObject]@{ Path = (Join-Path $testDir 'pp4p.pptx'); Page = 2 }
)

$result = Invoke-PptxSlideCompilation `
    -TemplatePath (Join-Path $testDir 'ppMaquette.pptx') `
    -OutputPath $outputPath `
    -Sources $sources

$result.Messages | ForEach-Object { Write-Host $_ }

function Get-LayoutTargets {
    param([string]$PptxPath)
    $temp = Join-Path ([System.IO.Path]::GetTempPath()) ("pptx-layout-" + [Guid]::NewGuid().ToString('N'))
    New-Item -ItemType Directory -Path $temp -Force | Out-Null
    try {
        [System.IO.Compression.ZipFile]::ExtractToDirectory($PptxPath, $temp)
        $targets = @()
        foreach ($slide in @(Get-PptxNumberedFiles -Directory (Join-Path $temp 'ppt\slides') -Prefix 'slide' -Extension '.xml')) {
            $relsPath = Get-PptxRelsPathForPart -PartFullPath $slide.Path
            $rels = Get-PptxXmlDocument -Path $relsPath
            $layoutRel = $rels.SelectSingleNode("//*[local-name()='Relationship'][@Type='$script:PptxSlideLayoutRelationshipType']")
            $targets += [PSCustomObject]@{
                Slide = $slide.Name
                Layout = [System.IO.Path]::GetFileName((Resolve-PptxRelationshipTargetPath -OwnerPartPath $slide.Path -Target $layoutRel.GetAttribute('Target')))
            }
        }
        return $targets
    }
    finally {
        Remove-Item -LiteralPath $temp -Recurse -Force -ErrorAction SilentlyContinue
    }
}

Write-Host '=== GENERATED LAYOUTS ==='
Get-LayoutTargets -PptxPath $outputPath | Format-Table -AutoSize

$referencePath = Join-Path $testDir 'pp2p_compile_OK.pptx'
if (Test-Path -LiteralPath $referencePath) {
    Write-Host '=== EXPECTED LAYOUTS (reference) ==='
    Get-LayoutTargets -PptxPath $referencePath | Format-Table -AutoSize
}
else {
    Write-Host "Skip reference comparison: $referencePath not found"
}

$genLayouts = @(Get-PptxNumberedFiles -Directory (Join-Path ([System.IO.Path]::GetTempPath()) 'x') -Prefix 'x' -Extension '.x' 2>$null)
$temp = Join-Path ([System.IO.Path]::GetTempPath()) ("pptx-count-" + [Guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $temp -Force | Out-Null
[System.IO.Compression.ZipFile]::ExtractToDirectory($outputPath, $temp)
$layoutCount = @(Get-PptxNumberedFiles -Directory (Join-Path $temp 'ppt\slideLayouts') -Prefix 'slideLayout' -Extension '.xml').Count
Remove-Item -LiteralPath $temp -Recurse -Force
Write-Host "Generated layout count: $layoutCount"
Write-Host "Generated slide count: $($result.FinalSlideCount) (expected 4)"

if ($result.FinalSlideCount -ne 4) {
    throw "Expected 4 slides, got $($result.FinalSlideCount)"
}

if ($layoutCount -lt 2) {
    throw 'Expected at least 2 layouts on template master.'
}

Write-Host 'Test completed'
