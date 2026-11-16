#Requires -Version 5.1
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

. "$PSScriptRoot\..\lib\PptxCore.ps1"

$sampleDir = Join-Path $PSScriptRoot 'compile-test'
New-Item -ItemType Directory -Path $sampleDir -Force | Out-Null

New-SamplePptxFile -OutputPath (Join-Path $sampleDir 'template.pptx') -SlideCount 1
New-SamplePptxFile -OutputPath (Join-Path $sampleDir 'src1.pptx') -SlideCount 2
New-SamplePptxFile -OutputPath (Join-Path $sampleDir 'src2.pptx') -SlideCount 2
New-SamplePptxFile -OutputPath (Join-Path $sampleDir 'src3.pptx') -SlideCount 2
New-SamplePptxFile -OutputPath (Join-Path $sampleDir 'src4.pptx') -SlideCount 2

$sources = @(
    [PSCustomObject]@{ Path = (Join-Path $sampleDir 'src1.pptx'); Page = 2 }
    [PSCustomObject]@{ Path = (Join-Path $sampleDir 'src2.pptx'); Page = 1 }
    [PSCustomObject]@{ Path = (Join-Path $sampleDir 'src3.pptx'); Page = 2 }
    [PSCustomObject]@{ Path = (Join-Path $sampleDir 'src4.pptx'); Page = 1 }
)

$result = Invoke-PptxSlideCompilation `
    -TemplatePath (Join-Path $sampleDir 'template.pptx') `
    -OutputPath (Join-Path $sampleDir 'P1 compiled.pptx') `
    -Sources $sources

$result.Messages | ForEach-Object { Write-Host $_ }

$slideCount = Get-PptxSlideCount -InputPath (Join-Path $sampleDir 'P1 compiled.pptx')
Write-Host "Slide count: $slideCount"

if ($slideCount -ne 4) {
    throw "Expected 4 slides, got $slideCount"
}

$tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ("pptx-verify-" + [Guid]::NewGuid().ToString('N'))
$workDirectory = Join-Path $tempRoot 'work'
New-Item -ItemType Directory -Path $workDirectory -Force | Out-Null

try {
    [System.IO.Compression.ZipFile]::ExtractToDirectory((Join-Path $sampleDir 'P1 compiled.pptx'), $workDirectory)

    $masters = @(Get-PptxNumberedFiles -Directory (Join-Path $workDirectory 'ppt\slideMasters') -Prefix 'slideMaster' -Extension '.xml')
    $layouts = @(Get-PptxNumberedFiles -Directory (Join-Path $workDirectory 'ppt\slideLayouts') -Prefix 'slideLayout' -Extension '.xml')

    if ($masters.Count -ne 1) {
        throw "Expected 1 master, got $($masters.Count)"
    }

    if ($layouts.Count -ne 1) {
        throw "Expected 1 layout, got $($layouts.Count)"
    }

    if (-not (Test-PptxSlideMasterName -MasterPartPath $masters[0].Path -Name 'Masque_mdl')) {
        throw 'Compiled file does not keep Masque_mdl master.'
    }

    if ((Get-PptxCsldName -PartPath $layouts[0].Path) -ne 'Disposition_mdl') {
        throw 'Compiled file does not keep Disposition_mdl layout.'
    }

    foreach ($slide in @(Get-PptxNumberedFiles -Directory (Join-Path $workDirectory 'ppt\slides') -Prefix 'slide' -Extension '.xml')) {
        $relsPath = Get-PptxRelsPathForPart -PartFullPath $slide.Path
        $relsDocument = Get-PptxXmlDocument -Path $relsPath
        $layoutRelationship = $relsDocument.SelectSingleNode("//*[local-name()='Relationship'][@Type='$script:PptxSlideLayoutRelationshipType']")
        if ($null -eq $layoutRelationship) {
            throw "Slide $($slide.Name) has no layout relationship."
        }

        $layoutPath = Resolve-PptxRelationshipTargetPath -OwnerPartPath $slide.Path -Target $layoutRelationship.GetAttribute('Target')
        $layoutMasterPath = Get-PptxLayoutMasterPath -LayoutPartPath $layoutPath
        if ($layoutMasterPath -ne $masters[0].Path) {
            throw "Slide $($slide.Name) does not use a layout from Masque_mdl."
        }

        if ((Get-PptxCsldName -PartPath $layoutPath) -ne 'Disposition_mdl') {
            throw "Slide $($slide.Name) does not use Disposition_mdl."
        }
    }

    Test-PptxPartRelationshipIntegrity -PartPath $masters[0].Path -WorkDirectory $workDirectory
    Test-PptxPartRelationshipIntegrity -PartPath $layouts[0].Path -WorkDirectory $workDirectory
}
finally {
    if (Test-Path -LiteralPath $tempRoot) {
        Remove-Item -LiteralPath $tempRoot -Recurse -Force -ErrorAction SilentlyContinue
    }
}

Write-Host 'Test OK'
