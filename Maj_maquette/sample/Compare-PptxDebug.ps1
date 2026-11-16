#Requires -Version 5.1
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

Add-Type -AssemblyName System.IO.Compression.FileSystem

$testDir = 'C:\Users\franc\Documents\test_generateur_pptx'
$generated = Join-Path $testDir 'pp2p_compile.pptx'
$expected = Join-Path $testDir 'pp2p_compile_OK.pptx'
$debugRoot = Join-Path $testDir '_compare_debug'

if (Test-Path -LiteralPath $debugRoot) {
    Remove-Item -LiteralPath $debugRoot -Recurse -Force
}

foreach ($label in @('generated', 'expected')) {
    $source = if ($label -eq 'generated') { $generated } else { $expected }
    if (-not (Test-Path -LiteralPath $source)) {
        Write-Host "Missing: $source"
        continue
    }
    $target = Join-Path $debugRoot $label
    New-Item -ItemType Directory -Path $target -Force | Out-Null
    [System.IO.Compression.ZipFile]::ExtractToDirectory($source, $target)
}

function Get-PptxTreeSummary {
    param([string]$Root)
    Get-ChildItem -LiteralPath $Root -Recurse -File |
        ForEach-Object {
            $relative = $_.FullName.Substring($Root.Length).TrimStart('\')
            [PSCustomObject]@{
                Path = $relative
                Size = $_.Length
            }
        } | Sort-Object Path
}

Write-Host '=== GENERATED FILES ==='
Get-PptxTreeSummary -Root (Join-Path $debugRoot 'generated') | Format-Table -AutoSize

Write-Host '=== EXPECTED FILES ==='
Get-PptxTreeSummary -Root (Join-Path $debugRoot 'expected') | Format-Table -AutoSize

$genRoot = Join-Path $debugRoot 'generated'
$expRoot = Join-Path $debugRoot 'expected'
$genFiles = @(Get-PptxTreeSummary -Root $genRoot)
$expFiles = @(Get-PptxTreeSummary -Root $expRoot)

Write-Host '=== ONLY IN GENERATED ==='
Compare-Object -ReferenceObject ($expFiles.Path) -DifferenceObject ($genFiles.Path) |
    Where-Object SideIndicator -eq '=>' | ForEach-Object InputObject

Write-Host '=== ONLY IN EXPECTED ==='
Compare-Object -ReferenceObject ($expFiles.Path) -DifferenceObject ($genFiles.Path) |
    Where-Object SideIndicator -eq '<=' | ForEach-Object InputObject

Write-Host '=== SIZE DIFFERENCES (common files) ==='
foreach ($file in $genFiles) {
    $other = $expFiles | Where-Object Path -eq $file.Path | Select-Object -First 1
    if ($null -ne $other -and $other.Size -ne $file.Size) {
        Write-Host "$($file.Path): generated=$($file.Size) expected=$($other.Size)"
    }
}
