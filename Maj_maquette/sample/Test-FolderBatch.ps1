#Requires -Version 5.1
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

Add-Type -AssemblyName System.IO.Compression.FileSystem
. "$PSScriptRoot\..\lib\PptxCore.ps1"

$sampleDir = Join-Path $PSScriptRoot 'folder-batch-test'
$subDir = Join-Path $sampleDir 'partie1'

Remove-Item -LiteralPath $sampleDir -Recurse -Force -ErrorAction SilentlyContinue
New-Item -ItemType Directory -Path $subDir -Force | Out-Null

New-SamplePptxFile -OutputPath (Join-Path $sampleDir 'MAQUETTE.pptx') -SlideCount 1
New-SamplePptxFile -OutputPath (Join-Path $subDir 'P1 source test.pptx') -SlideCount 3

$result = Invoke-PptxFolderBatchRemaster -RootFolder $sampleDir

if ($result.ProcessedCount -ne 1) {
    throw "Expected 1 processed file, got $($result.ProcessedCount)"
}

if ($result.FailedCount -ne 0) {
    throw "Expected 0 failed files, got $($result.FailedCount)"
}

$slideCount = Get-PptxSlideCount -InputPath (Join-Path $subDir 'P1 source test.pptx')
if ($slideCount -ne 3) {
    throw "Expected 3 slides after remaster, got $slideCount"
}

$tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ("pptx-folder-verify-" + [Guid]::NewGuid().ToString('N'))
$workDirectory = Join-Path $tempRoot 'work'
New-Item -ItemType Directory -Path $workDirectory -Force | Out-Null

try {
    [System.IO.Compression.ZipFile]::ExtractToDirectory((Join-Path $subDir 'P1 source test.pptx'), $workDirectory)

    $masters = @(Get-PptxNumberedFiles -Directory (Join-Path $workDirectory 'ppt\slideMasters') -Prefix 'slideMaster' -Extension '.xml')
    if ($masters.Count -ne 1) {
        throw "Expected 1 master, got $($masters.Count)"
    }

    if (-not (Test-PptxSlideMasterName -MasterPartPath $masters[0].Path -Name 'Masque_mdl')) {
        throw 'Remastered file does not use Masque_mdl master.'
    }

    foreach ($slide in @(Get-PptxNumberedFiles -Directory (Join-Path $workDirectory 'ppt\slides') -Prefix 'slide' -Extension '.xml')) {
        $relsPath = Get-PptxRelsPathForPart -PartFullPath $slide.Path
        $relsDocument = Get-PptxXmlDocument -Path $relsPath
        $layoutRelationship = $relsDocument.SelectSingleNode("//*[local-name()='Relationship'][@Type='$script:PptxSlideLayoutRelationshipType']")
        $layoutPath = Resolve-PptxRelationshipTargetPath -OwnerPartPath $slide.Path -Target $layoutRelationship.GetAttribute('Target')
        if ((Get-PptxCsldName -PartPath $layoutPath) -ne 'Disposition_mdl') {
            throw "Slide $($slide.Name) does not use Disposition_mdl."
        }
    }

}
finally {
    if (Test-Path -LiteralPath $tempRoot) {
        Remove-Item -LiteralPath $tempRoot -Recurse -Force -ErrorAction SilentlyContinue
    }
}

Write-Host 'Folder batch test OK'
