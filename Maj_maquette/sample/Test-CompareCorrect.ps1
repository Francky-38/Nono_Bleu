#Requires -Version 5.1
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

Add-Type -AssemblyName System.IO.Compression.FileSystem
. "$PSScriptRoot\..\lib\PptxCore.ps1"

$testDir = 'C:\Users\franc\Documents\test_generateur_pptx'
$outputPath = Join-Path $testDir 'P1 compile_fixtest.pptx'
$referencePath = Join-Path $testDir 'compil correcte.pptx'

if (-not (Test-Path -LiteralPath $referencePath)) {
    Write-Host 'Skip: reference file not found'
    exit 0
}

if (Test-Path -LiteralPath $outputPath) {
    Remove-Item -LiteralPath $outputPath -Force
}

$sources = @(
    [PSCustomObject]@{ Path = (Join-Path $testDir 'pp1p.pptx'); Page = 1 }
    [PSCustomObject]@{ Path = (Join-Path $testDir 'pp2p.pptx'); Page = 2 }
    [PSCustomObject]@{ Path = (Join-Path $testDir 'pp3p.pptx'); Page = 3 }
    [PSCustomObject]@{ Path = (Join-Path $testDir 'pp4p.pptx'); Page = 1 }
)

Invoke-PptxSlideCompilation -TemplatePath (Join-Path $testDir 'ppMaquette.pptx') -OutputPath $outputPath -Sources $sources | Out-Null

function Get-PptxExtractPath {
    param([string]$PptxPath)
    $temp = Join-Path ([System.IO.Path]::GetTempPath()) ("pptx-compare-" + [Guid]::NewGuid().ToString('N'))
    New-Item -ItemType Directory -Path $temp -Force | Out-Null
    [System.IO.Compression.ZipFile]::ExtractToDirectory($PptxPath, $temp)
    return $temp
}

function Get-PptxRelationshipIdByType {
    param(
        [string]$RelsPath,
        [string]$RelationshipType
    )

    $document = Get-PptxXmlDocument -Path $RelsPath
    $relationship = @($document.SelectNodes("//*[local-name()='Relationship'][@Type='$RelationshipType']")) | Select-Object -First 1
    if ($null -eq $relationship) {
        return $null
    }

    return $relationship.GetAttribute('Id')
}

function Get-PptxPresentationReferenceId {
    param(
        [string]$PresentationPath,
        [string]$NodeLocalName
    )

    $document = Get-PptxXmlDocument -Path $PresentationPath
    $node = $document.SelectSingleNode("//*[local-name()='$NodeLocalName']")
    if ($null -eq $node) {
        return $null
    }

    foreach ($attribute in $node.Attributes) {
        if ($attribute.LocalName -eq 'id' -and $attribute.NamespaceURI -eq $script:PptxOfficeRelationshipNamespace) {
            return $attribute.Value
        }
    }

    return $null
}

$genRoot = Get-PptxExtractPath -PptxPath $outputPath

try {
    $presentationPath = Join-Path $genRoot 'ppt\presentation.xml'
    $presentationRelsPath = Join-Path $genRoot 'ppt\_rels\presentation.xml.rels'

    foreach ($pair in @(
            @{ Node = 'notesMasterId'; Type = $script:PptxNotesMasterRelationshipType }
            @{ Node = 'handoutMasterId'; Type = $script:PptxHandoutMasterRelationshipType }
            @{ Node = 'sldMasterId'; Type = $script:PptxSlideMasterRelationshipType }
        )) {
        $referenceId = Get-PptxPresentationReferenceId -PresentationPath $presentationPath -NodeLocalName $pair.Node
        $relationshipId = Get-PptxRelationshipIdByType -RelsPath $presentationRelsPath -RelationshipType $pair.Type
        if ($referenceId -ne $relationshipId) {
            throw "$($pair.Node) reference '$referenceId' does not match rels '$relationshipId'"
        }
    }

    $masterPath = Join-Path $genRoot 'ppt\slideMasters\slideMaster1.xml'
    $masterRelsPath = Join-Path $genRoot 'ppt\slideMasters\_rels\slideMaster1.xml.rels'
    $masterDocument = Get-PptxXmlDocument -Path $masterPath
    $masterRelsDocument = Get-PptxXmlDocument -Path $masterRelsPath

    $layoutTargets = @()
    foreach ($relationship in @($masterRelsDocument.SelectNodes("//*[local-name()='Relationship'][@Type='$script:PptxSlideLayoutRelationshipType']"))) {
        $layoutTargets += $relationship.GetAttribute('Target')
    }

    if ($layoutTargets.Count -lt 2) {
        throw 'Expected at least 2 slide layouts on master.'
    }

    foreach ($layoutIdNode in @($masterDocument.SelectNodes('//*[local-name()="sldLayoutId"]'))) {
        $relationshipId = $null
        foreach ($attribute in $layoutIdNode.Attributes) {
            if ($attribute.LocalName -eq 'id' -and $attribute.NamespaceURI -eq $script:PptxOfficeRelationshipNamespace) {
                $relationshipId = $attribute.Value
                break
            }
        }

        $relationship = @($masterRelsDocument.SelectNodes("//*[local-name()='Relationship'][@Id='$relationshipId']")) | Select-Object -First 1
        if ($null -eq $relationship -or $relationship.GetAttribute('Type') -ne $script:PptxSlideLayoutRelationshipType) {
            throw "Invalid sldLayoutId reference: $relationshipId"
        }
    }

    $masterDocument = Get-PptxXmlDocument -Path (Join-Path $genRoot 'ppt\slideMasters\slideMaster1.xml')
    $expectedMetadata = Get-PptxOutputFileNameMetadata -OutputPath $outputPath
    foreach ($field in @(
            @{ Title = 'titre'; Expected = $expectedMetadata.Titre }
            @{ Title = 'section'; Expected = $expectedMetadata.Section }
        )) {
        $shape = @($masterDocument.SelectNodes('//*[local-name()="sp"][.//*[local-name()="cNvPr"][@title="' + $field.Title + '"]]')) | Select-Object -First 1
        if ($null -eq $shape) {
            throw "Master shape with title='$($field.Title)' not found."
        }

        $textNode = $shape.SelectSingleNode('.//*[local-name()="txBody"]//*[local-name()="t"]')
        if ($null -eq $textNode -or $textNode.InnerText -ne $field.Expected) {
            throw "Expected master $($field.Title) text '$($field.Expected)', got '$($textNode.InnerText)'."
        }
    }

    Write-Host 'Compare test OK'
}
finally {
    Remove-Item -LiteralPath $genRoot -Recurse -Force -ErrorAction SilentlyContinue
}
