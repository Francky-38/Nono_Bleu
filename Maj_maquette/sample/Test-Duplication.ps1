. "$PSScriptRoot\..\lib\PptxCore.ps1"

New-SamplePptxFile -OutputPath "$PSScriptRoot\base.pptx" -SlideCount 2
$result = Invoke-PptxSlideDuplication -InputPath "$PSScriptRoot\base.pptx" `
    -OutputPath "$PSScriptRoot\expanded.pptx" -AdditionalSlides 3

$result | Format-List

Add-Type -AssemblyName System.IO.Compression.FileSystem
$tempDirectory = Join-Path $env:TEMP ("pptx-test-" + [Guid]::NewGuid().ToString('N'))
[System.IO.Compression.ZipFile]::ExtractToDirectory($result.OutputPath, $tempDirectory)
$slideCount = (Get-ChildItem -Path (Join-Path $tempDirectory 'ppt\slides\slide*.xml')).Count
Write-Host "Slides in expanded file: $slideCount"
Remove-Item -LiteralPath $tempDirectory -Recurse -Force
