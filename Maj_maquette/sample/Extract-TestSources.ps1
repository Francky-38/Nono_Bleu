#Requires -Version 5.1
Add-Type -AssemblyName System.IO.Compression.FileSystem
$testDir = 'C:\Users\franc\Documents\test_generateur_pptx'
$debug = Join-Path $testDir '_sources_debug'
if (Test-Path $debug) { Remove-Item $debug -Recurse -Force }
foreach ($name in @('pp2p','pp3p','pp4p','ppMaquette')) {
    $dest = Join-Path $debug $name
    New-Item -ItemType Directory -Path $dest -Force | Out-Null
    [System.IO.Compression.ZipFile]::ExtractToDirectory((Join-Path $testDir "$name.pptx"), $dest)
}
