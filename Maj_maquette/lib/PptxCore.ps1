#Requires -Version 5.1

Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

$script:PptxSlideRelationshipType = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide'
$script:PptxSlideLayoutRelationshipType = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout'
$script:PptxSlideMasterRelationshipType = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster'
$script:PptxNotesMasterRelationshipType = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesMaster'
$script:PptxHandoutMasterRelationshipType = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/handoutMaster'
$script:PptxThemeRelationshipType = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme'
$script:PptxNotesSlideRelationshipType = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide'
$script:PptxDefaultTemplateMasterName = 'Masque_mdl'
$script:PptxDefaultTemplateLayoutName = 'Disposition_mdl'
$script:PptxSlideContentType = 'application/vnd.openxmlformats-officedocument.presentationml.slide+xml'
$script:PptxNotesSlideContentType = 'application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml'
$script:PptxPresentationNamespace = 'http://schemas.openxmlformats.org/presentationml/2006/main'
$script:PptxRelationshipNamespace = 'http://schemas.openxmlformats.org/package/2006/relationships'
$script:PptxOfficeRelationshipNamespace = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
$script:PptxContentTypesNamespace = 'http://schemas.openxmlformats.org/package/2006/content-types'

function Get-PptxWorkPaths {
    param([string]$WorkDirectory)

    return [PSCustomObject]@{
        WorkDirectory      = $WorkDirectory
        ContentTypesPath   = Join-Path $WorkDirectory '[Content_Types].xml'
        PresentationPath   = Join-Path $WorkDirectory 'ppt\presentation.xml'
        PresentationRelsPath = Join-Path $WorkDirectory 'ppt\_rels\presentation.xml.rels'
        SlidesDirectory    = Join-Path $WorkDirectory 'ppt\slides'
        SlideRelsDirectory = Join-Path $WorkDirectory 'ppt\slides\_rels'
        NotesDirectory     = Join-Path $WorkDirectory 'ppt\notesSlides'
        NotesRelsDirectory = Join-Path $WorkDirectory 'ppt\notesSlides\_rels'
    }
}

function Get-PptxNumberedFiles {
    param(
        [string]$Directory,
        [string]$Prefix,
        [string]$Extension
    )

    if (-not (Test-Path -LiteralPath $Directory)) {
        return @()
    }

    $pattern = "^$([regex]::Escape($Prefix))(\d+)$"
    $results = New-Object System.Collections.Generic.List[object]

    foreach ($file in Get-ChildItem -LiteralPath $Directory -File) {
        $baseName = [System.IO.Path]::GetFileNameWithoutExtension($file.Name)
        if ($baseName -match $pattern) {
            [void]$results.Add([PSCustomObject]@{
                Number = [int]$Matches[1]
                Path   = $file.FullName
                Name   = $file.Name
            })
        }
    }

    return @($results | Sort-Object -Property Number)
}

function Get-PptxXmlDocument {
    param([string]$Path)

    $document = New-Object System.Xml.XmlDocument
    $document.PreserveWhitespace = $true
    $document.Load($Path)
    return $document
}

function Save-PptxXmlDocument {
    param(
        [System.Xml.XmlDocument]$Document,
        [string]$Path
    )

    $settings = New-Object System.Xml.XmlWriterSettings
    $settings.Encoding = New-Object System.Text.UTF8Encoding $false
    $settings.Indent = $false
    $settings.OmitXmlDeclaration = $false

    $writer = [System.Xml.XmlWriter]::Create($Path, $settings)
    try {
        $Document.Save($writer)
    }
    finally {
        $writer.Close()
    }
}

function Compress-PptxWorkDirectory {
    param(
        [Parameter(Mandatory = $true)]
        [string]$WorkDirectory,
        [Parameter(Mandatory = $true)]
        [string]$OutputPath
    )

    $workFull = [System.IO.Path]::GetFullPath($WorkDirectory)
    Repair-PptxSlideLayoutRelationshipIds -WorkDirectory $workFull
    if (Test-Path -LiteralPath $OutputPath) {
        Remove-Item -LiteralPath $OutputPath -Force
    }

    $files = @(Get-ChildItem -LiteralPath $workFull -Recurse -File)
    $ordered = @(
        $files |
            Sort-Object -Property @{
                Expression = {
                    if ($_.Name -eq '[Content_Types].xml') { '0' } else { '1' + $_.FullName }
                }
            }
    )

    $zip = [System.IO.Compression.ZipFile]::Open($OutputPath, [System.IO.Compression.ZipArchiveMode]::Create)
    try {
        foreach ($file in $ordered) {
            $relative = $file.FullName.Substring($workFull.Length).TrimStart('\', '/').Replace('\', '/')
            [void][System.IO.Compression.ZipFileExtensions]::CreateEntryFromFile(
                $zip,
                $file.FullName,
                $relative,
                [System.IO.Compression.CompressionLevel]::Optimal
            )
        }
    }
    finally {
        $zip.Dispose()
    }
}

function Find-PptxExistingNotesMasterPath {
    param(
        [Parameter(Mandatory = $true)]
        [string]$WorkDirectory
    )

    $masters = @(Get-PptxNumberedFiles -Directory (Join-Path $WorkDirectory 'ppt\notesMasters') -Prefix 'notesMaster' -Extension '.xml')
    if ($masters.Count -lt 1) {
        return $null
    }

    return [string]$masters[0].Path
}

function Get-PptxNextRelationshipId {
    param([System.Xml.XmlDocument]$RelsDocument)

    $maxId = 0
    $nodes = $RelsDocument.SelectNodes('//*[local-name()="Relationship"]')
    foreach ($node in $nodes) {
        $idValue = $node.GetAttribute('Id')
        if ($idValue -match '^rId(\d+)$') {
            $number = [int]$Matches[1]
            if ($number -gt $maxId) {
                $maxId = $number
            }
        }
    }

    return "rId$($maxId + 1)"
}

function Get-PptxNextSlideId {
    param([System.Xml.XmlDocument]$PresentationDocument)

    $maxId = 255
    $nodes = $PresentationDocument.SelectNodes('//*[local-name()="sldId"]')
    foreach ($node in $nodes) {
        $idValue = $node.GetAttribute('id')
        if (-not [string]::IsNullOrWhiteSpace($idValue)) {
            $number = [int]$idValue
            if ($number -gt $maxId) {
                $maxId = $number
            }
        }
    }

    return ($maxId + 1)
}

function Add-PptxContentTypeOverride {
    param(
        [System.Xml.XmlDocument]$ContentTypesDocument,
        [string]$PartName,
        [string]$ContentType
    )

    $existing = $ContentTypesDocument.SelectSingleNode("//*[local-name()='Override'][@PartName='$PartName']")
    if ($null -ne $existing) {
        return
    }

    $root = $ContentTypesDocument.DocumentElement
    $override = $ContentTypesDocument.CreateElement('Override', $script:PptxContentTypesNamespace)
    [void]$override.SetAttribute('PartName', $PartName)
    [void]$override.SetAttribute('ContentType', $ContentType)
    [void]$root.AppendChild($override)
}

function Reset-PptxSlideCreationIds {
    param(
        [Parameter(Mandatory = $true)]
        [string]$SlidePath
    )

    if (-not (Test-Path -LiteralPath $SlidePath)) {
        return
    }

    $content = [System.IO.File]::ReadAllText($SlidePath, [System.Text.Encoding]::UTF8)

    $content = [regex]::Replace($content, '(<p14:creationId[^>]*\sval=")(\d+)(")', {
        param($match)
        $newValue = [Math]::Abs([Guid]::NewGuid().GetHashCode())
        if ($newValue -eq 0) { $newValue = 1 }
        return $match.Groups[1].Value + $newValue.ToString() + $match.Groups[3].Value
    })

    [System.IO.File]::WriteAllText($SlidePath, $content, (New-Object System.Text.UTF8Encoding $false))
}

function Get-PptxSlideNumberFromTarget {
    param([string]$Target)

    if ($Target -match 'slides/slide(\d+)\.xml') {
        return [int]$Matches[1]
    }

    return $null
}

function Get-PptxLayoutNumberFromTarget {
    param([string]$Target)

    if ($Target -match 'slideLayout(\d+)\.xml') {
        return [int]$Matches[1]
    }

    return $null
}

function Set-PptxXmlRelationshipIdByType {
    param(
        [System.Xml.XmlDocument]$Document,
        [System.Xml.XmlDocument]$RelsDocument,
        [string]$NodeLocalName,
        [string]$RelationshipType
    )

    $relationship = @($RelsDocument.SelectNodes("//*[local-name()='Relationship'][@Type='$RelationshipType']")) | Select-Object -First 1
    if ($null -eq $relationship) {
        return
    }

    $node = $Document.SelectSingleNode("//*[local-name()='$NodeLocalName']")
    if ($null -eq $node) {
        return
    }

    $relationshipAttribute = $null
    foreach ($attribute in $node.Attributes) {
        if ($attribute.LocalName -eq 'id' -and $attribute.NamespaceURI -eq $script:PptxOfficeRelationshipNamespace) {
            $relationshipAttribute = $attribute
            break
        }
    }

    if ($null -eq $relationshipAttribute) {
        $relationshipAttribute = $Document.CreateAttribute('r', 'id', $script:PptxOfficeRelationshipNamespace)
        [void]$node.Attributes.Append($relationshipAttribute)
    }

    $relationshipAttribute.Value = $relationship.GetAttribute('Id')
}

function Update-PptxXmlRelationshipReferenceIds {
    param(
        [System.Xml.XmlDocument]$Document,
        [hashtable]$OldIdToNewId
    )

    if ($null -eq $OldIdToNewId -or $OldIdToNewId.Count -eq 0) {
        return
    }

    foreach ($node in @($Document.SelectNodes('//*'))) {
        foreach ($attribute in @($node.Attributes)) {
            if ($attribute.NamespaceURI -ne $script:PptxOfficeRelationshipNamespace) {
                continue
            }

            if ($attribute.LocalName -notin @('id', 'embed', 'link')) {
                continue
            }

            $oldValue = $attribute.Value
            if ($OldIdToNewId.ContainsKey($oldValue)) {
                $attribute.Value = $OldIdToNewId[$oldValue]
            }
        }
    }
}

function Test-PptxPartRelationshipIntegrity {
    param(
        [Parameter(Mandatory = $true)]
        [string]$PartPath,
        [Parameter(Mandatory = $true)]
        [string]$WorkDirectory
    )

    if (-not (Test-Path -LiteralPath $PartPath)) {
        throw "Part introuvable : $PartPath"
    }

    $relsPath = Get-PptxRelsPathForPart -PartFullPath $PartPath
    if (-not (Test-Path -LiteralPath $relsPath)) {
        return
    }

    $partDocument = Get-PptxXmlDocument -Path $PartPath
    $relsDocument = Get-PptxXmlDocument -Path $relsPath
    $relationshipIds = @{}
    foreach ($relationship in @($relsDocument.SelectNodes('//*[local-name()="Relationship"]'))) {
        $relationshipIds[$relationship.GetAttribute('Id')] = $relationship
    }

    foreach ($node in @($partDocument.SelectNodes('//*'))) {
        foreach ($attribute in @($node.Attributes)) {
            if ($attribute.NamespaceURI -ne $script:PptxOfficeRelationshipNamespace) {
                continue
            }

            if ($attribute.LocalName -notin @('id', 'embed', 'link')) {
                continue
            }

            $relationshipId = $attribute.Value
            if (-not $relationshipIds.ContainsKey($relationshipId)) {
                throw "Référence relationship introuvable dans $(Split-Path -Leaf $PartPath) : $relationshipId"
            }

            $targetPath = Resolve-PptxRelationshipTargetPath -OwnerPartPath $PartPath -Target $relationshipIds[$relationshipId].GetAttribute('Target')
            if ($null -eq $targetPath -or -not (Test-Path -LiteralPath $targetPath)) {
                throw "Cible relationship introuvable pour $relationshipId dans $(Split-Path -Leaf $PartPath) : $targetPath"
            }
        }
    }
}

function Sync-PptxSlideMasterManifest {
    param(
        [Parameter(Mandatory = $true)]
        [string]$MasterPath
    )

    $masterRelsPath = Get-PptxRelsPathForPart -PartFullPath $MasterPath
    $masterRelsDocument = Get-PptxXmlDocument -Path $masterRelsPath
    $masterDocument = Get-PptxXmlDocument -Path $MasterPath

    $layoutRelationships = New-Object System.Collections.Generic.List[object]
    $otherRelationships = New-Object System.Collections.Generic.List[object]
    $oldLayoutTargetByRelationshipId = @{}
    $oldIdToNewId = @{}

    foreach ($node in @($masterRelsDocument.SelectNodes('//*[local-name()="Relationship"]'))) {
        $entry = [PSCustomObject]@{
            OldId  = $node.GetAttribute('Id')
            Type   = $node.GetAttribute('Type')
            Target = $node.GetAttribute('Target')
        }

        if ($entry.Type -eq $script:PptxSlideLayoutRelationshipType) {
            $layoutNumber = Get-PptxLayoutNumberFromTarget -Target $entry.Target
            if ($null -ne $layoutNumber) {
                $entry | Add-Member -NotePropertyName LayoutNumber -NotePropertyValue $layoutNumber
            }

            $oldLayoutTargetByRelationshipId[$node.GetAttribute('Id')] = ($entry.Target -replace '\\', '/').ToLowerInvariant()
            [void]$layoutRelationships.Add($entry)
        }
        else {
            [void]$otherRelationships.Add($entry)
        }
    }

    $relsRoot = $masterRelsDocument.DocumentElement
    while ($relsRoot.HasChildNodes) {
        [void]$relsRoot.RemoveChild($relsRoot.FirstChild)
    }

    $relationshipIdCounter = 1
    $newRelationshipIdByLayoutTarget = @{}

    foreach ($entry in @($layoutRelationships | Sort-Object LayoutNumber)) {
        $relationshipId = "rId$relationshipIdCounter"
        $relationshipIdCounter++
        $normalizedTarget = ($entry.Target -replace '\\', '/').ToLowerInvariant()
        $newRelationshipIdByLayoutTarget[$normalizedTarget] = $relationshipId
        $oldIdToNewId[$entry.OldId] = $relationshipId

        $relationship = $masterRelsDocument.CreateElement('Relationship', $script:PptxRelationshipNamespace)
        [void]$relationship.SetAttribute('Id', $relationshipId)
        [void]$relationship.SetAttribute('Type', $script:PptxSlideLayoutRelationshipType)
        [void]$relationship.SetAttribute('Target', $entry.Target)
        [void]$relsRoot.AppendChild($relationship)
    }

    foreach ($entry in $otherRelationships) {
        $relationshipId = "rId$relationshipIdCounter"
        $relationshipIdCounter++
        $oldIdToNewId[$entry.OldId] = $relationshipId

        $relationship = $masterRelsDocument.CreateElement('Relationship', $script:PptxRelationshipNamespace)
        [void]$relationship.SetAttribute('Id', $relationshipId)
        [void]$relationship.SetAttribute('Type', $entry.Type)
        [void]$relationship.SetAttribute('Target', $entry.Target)
        [void]$relsRoot.AppendChild($relationship)
    }

    Update-PptxXmlRelationshipReferenceIds -Document $masterDocument -OldIdToNewId $oldIdToNewId

    foreach ($layoutIdNode in @($masterDocument.SelectNodes('//*[local-name()="sldLayoutId"]'))) {
        $oldRelationshipId = $null
        foreach ($attribute in $layoutIdNode.Attributes) {
            if ($attribute.LocalName -eq 'id' -and $attribute.NamespaceURI -eq $script:PptxOfficeRelationshipNamespace) {
                $oldRelationshipId = $attribute.Value
                break
            }
        }

        if ([string]::IsNullOrWhiteSpace($oldRelationshipId)) {
            continue
        }

        if (-not $oldLayoutTargetByRelationshipId.ContainsKey($oldRelationshipId)) {
            continue
        }

        $layoutTarget = $oldLayoutTargetByRelationshipId[$oldRelationshipId]
        if (-not $newRelationshipIdByLayoutTarget.ContainsKey($layoutTarget)) {
            continue
        }

        foreach ($attribute in $layoutIdNode.Attributes) {
            if ($attribute.LocalName -eq 'id' -and $attribute.NamespaceURI -eq $script:PptxOfficeRelationshipNamespace) {
                $attribute.Value = $newRelationshipIdByLayoutTarget[$layoutTarget]
                break
            }
        }
    }

    Save-PptxXmlDocument -Document $masterRelsDocument -Path $masterRelsPath
    Save-PptxXmlDocument -Document $masterDocument -Path $MasterPath
}

function Sync-PptxPresentationManifest {
    param(
        [System.Xml.XmlDocument]$PresentationDocument,
        [System.Xml.XmlDocument]$PresentationRelsDocument,
        [int]$FinalSlideCount
    )

    $relationshipNodes = @($PresentationRelsDocument.SelectNodes('//*[local-name()="Relationship"]'))
    $masterRelationships = New-Object System.Collections.Generic.List[object]
    $slideRelationships = New-Object System.Collections.Generic.List[object]
    $otherRelationships = New-Object System.Collections.Generic.List[object]

    foreach ($node in $relationshipNodes) {
        $entry = [PSCustomObject]@{
            Type       = $node.GetAttribute('Type')
            Target     = $node.GetAttribute('Target')
            TargetMode = $node.GetAttribute('TargetMode')
        }

        if ($entry.Type -eq 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster') {
            [void]$masterRelationships.Add($entry)
        }
        elseif ($entry.Type -eq $script:PptxSlideRelationshipType) {
            $slideNumber = Get-PptxSlideNumberFromTarget -Target $entry.Target
            if ($null -ne $slideNumber) {
                $entry | Add-Member -NotePropertyName SlideNumber -NotePropertyValue $slideNumber
                [void]$slideRelationships.Add($entry)
            }
        }
        else {
            [void]$otherRelationships.Add($entry)
        }
    }

    $orderedSlides = @($slideRelationships | Sort-Object SlideNumber)
    if ($orderedSlides.Count -ne $FinalSlideCount) {
        throw "Incohérence manifeste : $($orderedSlides.Count) slide(s) référencée(s) pour $FinalSlideCount attendue(s)."
    }

    $existingSlideIds = @{}
    $existingSldIdNodes = @($PresentationDocument.SelectNodes('//*[local-name()="sldId"]'))
    foreach ($sldIdNode in $existingSldIdNodes) {
        $relationshipId = $null
        $numericSlideId = $null

        foreach ($attribute in $sldIdNode.Attributes) {
            if ($attribute.LocalName -eq 'id' -and $attribute.NamespaceURI -eq $script:PptxOfficeRelationshipNamespace) {
                $relationshipId = $attribute.Value
            }
            elseif ($attribute.LocalName -eq 'id' -and [string]::IsNullOrEmpty($attribute.NamespaceURI)) {
                $numericSlideId = [int]$attribute.Value
            }
        }

        if ([string]::IsNullOrWhiteSpace($relationshipId) -or $null -eq $numericSlideId) {
            continue
        }

        $relationship = $relationshipNodes | Where-Object { $_.GetAttribute('Id') -eq $relationshipId } | Select-Object -First 1
        if ($null -eq $relationship) {
            continue
        }

        $slideNumber = Get-PptxSlideNumberFromTarget -Target $relationship.GetAttribute('Target')
        if ($null -ne $slideNumber) {
            $existingSlideIds[$slideNumber] = $numericSlideId
        }
    }

    $nextSlideId = Get-PptxNextSlideId -PresentationDocument $PresentationDocument
    $relationshipIdCounter = 1
    $slideRelationshipMap = @{}

    $relsRoot = $PresentationRelsDocument.DocumentElement
    while ($relsRoot.HasChildNodes) {
        [void]$relsRoot.RemoveChild($relsRoot.FirstChild)
    }

    foreach ($entry in $masterRelationships) {
        $relationshipId = "rId$relationshipIdCounter"
        $relationshipIdCounter++
        $relationship = $PresentationRelsDocument.CreateElement('Relationship', $script:PptxRelationshipNamespace)
        [void]$relationship.SetAttribute('Id', $relationshipId)
        [void]$relationship.SetAttribute('Type', $entry.Type)
        [void]$relationship.SetAttribute('Target', $entry.Target)
        if (-not [string]::IsNullOrWhiteSpace($entry.TargetMode)) {
            [void]$relationship.SetAttribute('TargetMode', $entry.TargetMode)
        }
        [void]$relsRoot.AppendChild($relationship)
    }

    foreach ($entry in $orderedSlides) {
        $relationshipId = "rId$relationshipIdCounter"
        $relationshipIdCounter++
        $slideRelationshipMap[$entry.SlideNumber] = $relationshipId

        $relationship = $PresentationRelsDocument.CreateElement('Relationship', $script:PptxRelationshipNamespace)
        [void]$relationship.SetAttribute('Id', $relationshipId)
        [void]$relationship.SetAttribute('Type', $script:PptxSlideRelationshipType)
        [void]$relationship.SetAttribute('Target', $entry.Target)
        [void]$relsRoot.AppendChild($relationship)
    }

    foreach ($entry in $otherRelationships) {
        $relationshipId = "rId$relationshipIdCounter"
        $relationshipIdCounter++

        $relationship = $PresentationRelsDocument.CreateElement('Relationship', $script:PptxRelationshipNamespace)
        [void]$relationship.SetAttribute('Id', $relationshipId)
        [void]$relationship.SetAttribute('Type', $entry.Type)
        [void]$relationship.SetAttribute('Target', $entry.Target)
        if (-not [string]::IsNullOrWhiteSpace($entry.TargetMode)) {
            [void]$relationship.SetAttribute('TargetMode', $entry.TargetMode)
        }
        [void]$relsRoot.AppendChild($relationship)
    }

    $slideIdList = $PresentationDocument.SelectSingleNode('//*[local-name()="sldIdLst"]')
    if ($null -eq $slideIdList) {
        throw 'Structure PPTX invalide : élément sldIdLst introuvable.'
    }

    while ($slideIdList.HasChildNodes) {
        [void]$slideIdList.RemoveChild($slideIdList.FirstChild)
    }

    foreach ($entry in $orderedSlides) {
        $slideNumber = $entry.SlideNumber
        $slideIdValue = if ($existingSlideIds.ContainsKey($slideNumber)) {
            $existingSlideIds[$slideNumber]
        }
        else {
            $assigned = $nextSlideId
            $nextSlideId++
            $assigned
        }

        $slideReference = $PresentationDocument.CreateElement('p', 'sldId', $script:PptxPresentationNamespace)
        [void]$slideReference.SetAttribute('id', $slideIdValue.ToString())

        $relationshipAttribute = $PresentationDocument.CreateAttribute('r', 'id', $script:PptxOfficeRelationshipNamespace)
        $relationshipAttribute.Value = $slideRelationshipMap[$slideNumber]
        [void]$slideReference.Attributes.Append($relationshipAttribute)

        [void]$slideIdList.AppendChild($slideReference)
    }

    Set-PptxXmlRelationshipIdByType -Document $PresentationDocument -RelsDocument $PresentationRelsDocument `
        -NodeLocalName 'sldMasterId' -RelationshipType $script:PptxSlideMasterRelationshipType
    Set-PptxXmlRelationshipIdByType -Document $PresentationDocument -RelsDocument $PresentationRelsDocument `
        -NodeLocalName 'notesMasterId' -RelationshipType $script:PptxNotesMasterRelationshipType
    Set-PptxXmlRelationshipIdByType -Document $PresentationDocument -RelsDocument $PresentationRelsDocument `
        -NodeLocalName 'handoutMasterId' -RelationshipType $script:PptxHandoutMasterRelationshipType
}

function Update-PptxAppProperties {
    param(
        [string]$AppPropertiesPath,
        [int]$FinalSlideCount,
        [int]$AdditionalSlides,
        [string]$DuplicatedSlideTitle
    )

    if (-not (Test-Path -LiteralPath $AppPropertiesPath)) {
        return
    }

    $document = Get-PptxXmlDocument -Path $AppPropertiesPath
    $namespaceUri = 'http://schemas.openxmlformats.org/officeDocument/2006/extended-properties'
    $vtNamespaceUri = 'http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes'

    $slidesNode = $document.SelectSingleNode('//*[local-name()="Slides"]')
    if ($null -ne $slidesNode) {
        $slidesNode.InnerText = $FinalSlideCount.ToString()
    }

    $headingCountNodes = @($document.SelectNodes('//*[local-name()="HeadingPairs"]//*[local-name()="i4"]'))
    if ($headingCountNodes.Count -gt 0) {
        $headingCountNodes[$headingCountNodes.Count - 1].InnerText = $FinalSlideCount.ToString()
    }

    if ([string]::IsNullOrWhiteSpace($DuplicatedSlideTitle)) {
        Save-PptxXmlDocument -Document $document -Path $AppPropertiesPath
        return
    }

    $titlesVector = $document.SelectSingleNode('//*[local-name()="TitlesOfParts"]//*[local-name()="vector"]')
    if ($null -eq $titlesVector) {
        Save-PptxXmlDocument -Document $document -Path $AppPropertiesPath
        return
    }

    for ($i = 1; $i -le $AdditionalSlides; $i++) {
        $titleValue = $document.CreateElement('lpstr', $vtNamespaceUri)
        $titleValue.InnerText = $DuplicatedSlideTitle
        [void]$titlesVector.AppendChild($titleValue)
    }

    $newSize = @($titlesVector.SelectNodes('*[local-name()="lpstr"]')).Count
    [void]$titlesVector.SetAttribute('size', $newSize.ToString())

    Save-PptxXmlDocument -Document $document -Path $AppPropertiesPath
}

function Get-PptxOutputFileNameMetadata {
    param(
        [Parameter(Mandatory = $true)]
        [string]$OutputPath,
        [switch]$AllowAnyName
    )

    $baseName = [System.IO.Path]::GetFileNameWithoutExtension($OutputPath)
    $baseName = $baseName -replace '^_+', ''

    if ($baseName -match '^P(\d+) (.+)$') {
        return [PSCustomObject]@{
            Titre         = $Matches[2].Trim()
            Section       = "Poste $($Matches[1])"
            ApplyToMaster = $true
        }
    }

    if ($baseName -match '^PASSERELLE$') {
        return [PSCustomObject]@{
            Titre         = ''
            Section       = 'PASSERELLE'
            ApplyToMaster = $true
        }
    }

    if ($baseName -match '^PASSERELLE (.+)$') {
        return [PSCustomObject]@{
            Titre         = $Matches[1].Trim()
            Section       = 'PASSERELLE'
            ApplyToMaster = $true
        }
    }

    if ($baseName -match '^CFA$') {
        return [PSCustomObject]@{
            Titre         = ''
            Section       = 'CFA'
            ApplyToMaster = $true
        }
    }

    if ($baseName -match '^CFA (.+)$') {
        return [PSCustomObject]@{
            Titre         = $Matches[1].Trim()
            Section       = 'CFA'
            ApplyToMaster = $true
        }
    }

    if ($AllowAnyName) {
        return [PSCustomObject]@{
            Titre         = ''
            Section       = ''
            ApplyToMaster = $false
        }
    }

    throw @"
Nom de fichier de sortie invalide : '$baseName'.
Formats attendus :
  P<numéro> <texte>          (ex. P1 Mon titre, _P2 Mon titre, __P3 Mon titre)
  PASSERELLE                 (section = PASSERELLE, titre vide)
  PASSERELLE <texte>         (ex. PASSERELLE Mon titre)
  CFA                        (section = CFA, titre vide)
  CFA <texte>                (ex. CFA Mon titre)
"@
}

function Set-PptxMasterShapeTextByTitle {
    param(
        [Parameter(Mandatory = $true)]
        [string]$MasterPath,

        [Parameter(Mandatory = $true)]
        [hashtable]$TextsByTitle
    )

    $document = Get-PptxXmlDocument -Path $MasterPath
    $updatedTitles = New-Object System.Collections.Generic.List[string]

    foreach ($shape in @($document.SelectNodes('//*[local-name()="sp"]'))) {
        $cNvPr = $shape.SelectSingleNode('.//*[local-name()="cNvPr"]')
        if ($null -eq $cNvPr) {
            continue
        }

        $shapeTitle = $cNvPr.GetAttribute('title')
        if ([string]::IsNullOrWhiteSpace($shapeTitle)) {
            continue
        }

        if (-not $TextsByTitle.ContainsKey($shapeTitle)) {
            continue
        }

        $textNodes = @($shape.SelectNodes('.//*[local-name()="txBody"]//*[local-name()="t"]'))
        if ($textNodes.Count -eq 0) {
            continue
        }

        $textNodes[0].InnerText = [string]$TextsByTitle[$shapeTitle]
        for ($index = 1; $index -lt $textNodes.Count; $index++) {
            $textNodes[$index].InnerText = ''
        }

        [void]$updatedTitles.Add($shapeTitle)
    }

    if ($updatedTitles.Count -gt 0) {
        Save-PptxXmlDocument -Document $document -Path $MasterPath
    }

    return @($updatedTitles.ToArray())
}

function Get-PptxSlideTitle {
    param([string]$SlidePath)

    if (-not (Test-Path -LiteralPath $SlidePath)) {
        return ''
    }

    $content = [System.IO.File]::ReadAllText($SlidePath, [System.Text.Encoding]::UTF8)
    $match = [regex]::Match($content, '<p:ph[^>]*type="title"[^>]*/>.*?<a:t>([^<]*)</a:t>', [System.Text.RegularExpressions.RegexOptions]::Singleline)
    if ($match.Success) {
        return $match.Groups[1].Value
    }

    $fallback = [regex]::Match($content, '<a:t>([^<]+)</a:t>')
    if ($fallback.Success) {
        return $fallback.Groups[1].Value
    }

    return ''
}

function Get-PptxOrderedSlideFileNumbers {
    param(
        [Parameter(Mandatory = $true)]
        [string]$WorkDirectory
    )

    $paths = Get-PptxWorkPaths -WorkDirectory $WorkDirectory
    $presentationDocument = Get-PptxXmlDocument -Path $paths.PresentationPath
    $presentationRelsDocument = Get-PptxXmlDocument -Path $paths.PresentationRelsPath

    $slideRelMap = @{}
    foreach ($node in @($presentationRelsDocument.SelectNodes('//*[local-name()="Relationship"]'))) {
        if ($node.GetAttribute('Type') -ne $script:PptxSlideRelationshipType) {
            continue
        }

        $slideNumber = Get-PptxSlideNumberFromTarget -Target $node.GetAttribute('Target')
        if ($null -ne $slideNumber) {
            $slideRelMap[$node.GetAttribute('Id')] = $slideNumber
        }
    }

    $ordered = New-Object System.Collections.Generic.List[int]
    foreach ($sldIdNode in @($presentationDocument.SelectNodes('//*[local-name()="sldId"]'))) {
        $relationshipId = $null
        foreach ($attribute in $sldIdNode.Attributes) {
            if ($attribute.LocalName -eq 'id' -and $attribute.NamespaceURI -eq $script:PptxOfficeRelationshipNamespace) {
                $relationshipId = $attribute.Value
                break
            }
        }

        if ($null -ne $relationshipId -and $slideRelMap.ContainsKey($relationshipId)) {
            [void]$ordered.Add($slideRelMap[$relationshipId])
        }
    }

    return @($ordered | ForEach-Object { $_ })
}

function Get-PptxSlideCount {
    param(
        [Parameter(Mandatory = $true)]
        [string]$InputPath
    )

    if (-not (Test-Path -LiteralPath $InputPath -PathType Leaf)) {
        throw "Fichier introuvable : $InputPath"
    }

    $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ("pptx-count-" + [Guid]::NewGuid().ToString('N'))
    $workDirectory = Join-Path $tempRoot 'work'
    New-Item -ItemType Directory -Path $workDirectory -Force | Out-Null

    try {
        [System.IO.Compression.ZipFile]::ExtractToDirectory((Resolve-Path -LiteralPath $InputPath).Path, $workDirectory)
        return @(Get-PptxOrderedSlideFileNumbers -WorkDirectory $workDirectory).Count
    }
    finally {
        if (Test-Path -LiteralPath $tempRoot) {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force -ErrorAction SilentlyContinue
        }
    }
}

function Resolve-PptxPartNameFromPath {
    param(
        [Parameter(Mandatory = $true)]
        [string]$WorkDirectory,
        [Parameter(Mandatory = $true)]
        [string]$FullPath
    )

    $workFull = [System.IO.Path]::GetFullPath($WorkDirectory)
    $partFull = [System.IO.Path]::GetFullPath($FullPath)
    if (-not $partFull.StartsWith($workFull, [StringComparison]::OrdinalIgnoreCase)) {
        throw "Chemin hors du dossier de travail : $FullPath"
    }

    return $partFull.Substring($workFull.Length).TrimStart('\', '/').Replace('\', '/')
}

function Resolve-PptxRelationshipTargetPath {
    param(
        [Parameter(Mandatory = $true)]
        [string]$OwnerPartPath,
        [Parameter(Mandatory = $true)]
        [string]$Target
    )

    if ($Target -match '^(https?|mailto):') {
        return $null
    }

    $ownerDirectory = Split-Path -Parent $OwnerPartPath
    return [System.IO.Path]::GetFullPath((Join-Path $ownerDirectory ($Target -replace '/', [System.IO.Path]::DirectorySeparatorChar)))
}

function ConvertTo-PptxRelativeTarget {
    param(
        [Parameter(Mandatory = $true)]
        [string]$FromDirectory,
        [Parameter(Mandatory = $true)]
        [string]$ToPartFullPath
    )

    $fromDirectoryFull = [System.IO.Path]::GetFullPath($FromDirectory)
    if (-not $fromDirectoryFull.EndsWith('\')) {
        $fromDirectoryFull += '\'
    }

    $toPartFull = [System.IO.Path]::GetFullPath($ToPartFullPath)
    $relativeUri = ([Uri]$fromDirectoryFull).MakeRelativeUri([Uri]$toPartFull).ToString()
    return [Uri]::UnescapeDataString($relativeUri) -replace '\\', '/'
}

function Get-PptxRelsPathForPart {
    param(
        [Parameter(Mandatory = $true)]
        [string]$PartFullPath
    )

    $partDirectory = Split-Path -Parent $PartFullPath
    $partName = Split-Path -Leaf $PartFullPath
    return Join-Path $partDirectory "_rels\$partName.rels"
}

function Get-PptxContentTypeForPartName {
    param([string]$PartName)

    $normalized = $PartName.ToLowerInvariant()
    if ($normalized -match '/ppt/slides/slide\d+\.xml$') {
        return $script:PptxSlideContentType
    }
    if ($normalized -match '/ppt/notesslides/notesslide\d+\.xml$') {
        return $script:PptxNotesSlideContentType
    }
    if ($normalized -match '/ppt/slidelayouts/slidelayout\d+\.xml$') {
        return 'application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml'
    }
    if ($normalized -match '/ppt/slidemasters/slidemaster\d+\.xml$') {
        return 'application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml'
    }
    if ($normalized -match '/ppt/notesmasters/notesmaster\d+\.xml$') {
        return 'application/vnd.openxmlformats-officedocument.presentationml.notesMaster+xml'
    }
    if ($normalized -match '/ppt/handoutmasters/handoutmaster\d+\.xml$') {
        return 'application/vnd.openxmlformats-officedocument.presentationml.handoutMaster+xml'
    }
    if ($normalized -match '/ppt/theme/theme\d+\.xml$') {
        return 'application/vnd.openxmlformats-officedocument.theme+xml'
    }
    if ($normalized -match '/ppt/charts/chart\d+\.xml$') {
        return 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml'
    }
    if ($normalized -match '/ppt/embeddings/oleobject\d+\.bin$') {
        return 'application/vnd.openxmlformats-officedocument.oleObject'
    }
    if ($normalized -match '/ppt/diagrams/(data|layout|colors)\d+\.xml$') {
        return 'application/vnd.openxmlformats-officedocument.drawingml.diagramData+xml'
    }

    return $null
}

function Add-PptxContentTypeForPart {
    param(
        [System.Xml.XmlDocument]$ContentTypesDocument,
        [string]$PartName
    )

    $contentType = Get-PptxContentTypeForPartName -PartName $PartName
    if ($null -ne $contentType) {
        Add-PptxContentTypeOverride -ContentTypesDocument $ContentTypesDocument -PartName $PartName -ContentType $contentType
    }
}

function Get-PptxNextNumberedPartPath {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Directory,
        [Parameter(Mandatory = $true)]
        [string]$Prefix,
        [Parameter(Mandatory = $true)]
        [string]$Extension
    )

    if (-not (Test-Path -LiteralPath $Directory)) {
        New-Item -ItemType Directory -Path $Directory -Force | Out-Null
    }

    $existing = @(Get-PptxNumberedFiles -Directory $Directory -Prefix $Prefix -Extension $Extension)
    $nextNumber = if ($existing.Count -gt 0) {
        ($existing | Select-Object -ExpandProperty Number | Measure-Object -Maximum).Maximum + 1
    }
    else {
        1
    }

    return Join-Path $Directory ($Prefix + $nextNumber + $Extension)
}

function Get-PptxUniqueDestPartPath {
    param(
        [Parameter(Mandatory = $true)]
        [string]$SourceWorkDirectory,
        [Parameter(Mandatory = $true)]
        [string]$DestWorkDirectory,
        [Parameter(Mandatory = $true)]
        [string]$SourceFullPath,
        [hashtable]$CopiedPartsMap
    )

    if ($CopiedPartsMap.ContainsKey($SourceFullPath)) {
        return $CopiedPartsMap[$SourceFullPath]
    }

    $relativePart = Resolve-PptxPartNameFromPath -WorkDirectory $SourceWorkDirectory -FullPath $SourceFullPath
    $candidate = Join-Path $DestWorkDirectory ($relativePart -replace '/', [System.IO.Path]::DirectorySeparatorChar)

    if (Test-Path -LiteralPath $candidate) {
        $sourceHash = (Get-FileHash -LiteralPath $SourceFullPath -Algorithm SHA256).Hash
        $destHash = (Get-FileHash -LiteralPath $candidate -Algorithm SHA256).Hash
        if ($sourceHash -eq $destHash) {
            return $candidate
        }

        if ($relativePart -match '^ppt/slideLayouts/slideLayout\d+\.xml$') {
            return Get-PptxNextNumberedPartPath -Directory (Join-Path $DestWorkDirectory 'ppt\slideLayouts') -Prefix 'slideLayout' -Extension '.xml'
        }
        if ($relativePart -match '^ppt/slideMasters/slideMaster\d+\.xml$') {
            return Get-PptxNextNumberedPartPath -Directory (Join-Path $DestWorkDirectory 'ppt\slideMasters') -Prefix 'slideMaster' -Extension '.xml'
        }
        if ($relativePart -match '^ppt/notesSlides/notesSlide\d+\.xml$') {
            return Get-PptxNextNumberedPartPath -Directory (Join-Path $DestWorkDirectory 'ppt\notesSlides') -Prefix 'notesSlide' -Extension '.xml'
        }
        if ($relativePart -match '^ppt/theme/theme\d+\.xml$') {
            return Get-PptxNextNumberedPartPath -Directory (Join-Path $DestWorkDirectory 'ppt\theme') -Prefix 'theme' -Extension '.xml'
        }
        if ($relativePart -match '^ppt/charts/chart\d+\.xml$') {
            return Get-PptxNextNumberedPartPath -Directory (Join-Path $DestWorkDirectory 'ppt\charts') -Prefix 'chart' -Extension '.xml'
        }
        if ($relativePart -match '^ppt/embeddings/oleObject\d+\.bin$') {
            return Get-PptxNextNumberedPartPath -Directory (Join-Path $DestWorkDirectory 'ppt\embeddings') -Prefix 'oleObject' -Extension '.bin'
        }
        if ($relativePart -match '^ppt/media/(.+\.(png|jpg|jpeg|gif|bmp|tiff|emf|wmf|svg|mp4|wav|mp3))$') {
            $extension = [System.IO.Path]::GetExtension($relativePart)
            $mediaDirectory = Join-Path $DestWorkDirectory 'ppt\media'
            $maxNumber = 0
            foreach ($file in Get-ChildItem -LiteralPath $mediaDirectory -File -ErrorAction SilentlyContinue) {
                if ($file.BaseName -match '^(?:image|media|img)(\d+)$') {
                    $number = [int]$Matches[1]
                    if ($number -gt $maxNumber) {
                        $maxNumber = $number
                    }
                }
            }
            return Join-Path $mediaDirectory ("image$($maxNumber + 1)$extension")
        }

        $directory = Split-Path -Parent $candidate
        $extension = [System.IO.Path]::GetExtension($candidate)
        $baseName = [System.IO.Path]::GetFileNameWithoutExtension($candidate)
        $suffix = 1
        do {
            $alternate = Join-Path $directory ($baseName + '_import' + $suffix + $extension)
            $suffix++
        } while (Test-Path -LiteralPath $alternate)
        return $alternate
    }

    return $candidate
}

function Get-PptxXmlLocalAttribute {
    param(
        $Node,
        [string]$LocalName
    )

    if ($null -eq $Node -or $null -eq $Node.Attributes) {
        return ''
    }
    foreach ($attribute in $Node.Attributes) {
        if ($attribute.LocalName -eq $LocalName) {
            return [string]$attribute.Value
        }
    }
    return ''
}

function Get-PptxNormalizedPartName {
    param([AllowNull()][string]$Name)
    if ([string]::IsNullOrWhiteSpace($Name)) {
        return ''
    }
    return $Name.Trim()
}

function Test-PptxPartNamesEqual {
    param(
        [AllowNull()][string]$Left,
        [AllowNull()][string]$Right
    )

    $a = Get-PptxNormalizedPartName -Name $Left
    $b = Get-PptxNormalizedPartName -Name $Right
    if ([string]::IsNullOrWhiteSpace($a) -or [string]::IsNullOrWhiteSpace($b)) {
        return $false
    }
    return $a.Equals($b, [StringComparison]::OrdinalIgnoreCase)
}

function Get-PptxCsldName {
    param(
        [Parameter(Mandatory = $true)]
        [string]$PartPath
    )

    if (-not (Test-Path -LiteralPath $PartPath)) {
        return ''
    }

    $document = Get-PptxXmlDocument -Path $PartPath
    $node = $document.SelectSingleNode('//*[local-name()="cSld"]')
    if ($null -eq $node) {
        return ''
    }

    return (Get-PptxXmlLocalAttribute -Node $node -LocalName 'name')
}

function Get-PptxThemeName {
    param(
        [Parameter(Mandatory = $true)]
        [string]$ThemePartPath
    )

    if (-not (Test-Path -LiteralPath $ThemePartPath)) {
        return ''
    }

    $document = Get-PptxXmlDocument -Path $ThemePartPath
    $node = $document.SelectSingleNode('//*[local-name()="theme"]')
    if ($null -eq $node) {
        return ''
    }

    return (Get-PptxXmlLocalAttribute -Node $node -LocalName 'name')
}

function Get-PptxSlideMasterThemeName {
    param(
        [Parameter(Mandatory = $true)]
        [string]$MasterPartPath
    )

    $relsPath = Get-PptxRelsPathForPart -PartFullPath $MasterPartPath
    if (-not (Test-Path -LiteralPath $relsPath)) {
        return ''
    }

    $document = Get-PptxXmlDocument -Path $relsPath
    $relationship = $document.SelectSingleNode("//*[local-name()='Relationship'][@Type='$script:PptxThemeRelationshipType']")
    if ($null -eq $relationship) {
        return ''
    }

    $themePath = Resolve-PptxRelationshipTargetPath -OwnerPartPath $MasterPartPath -Target $relationship.GetAttribute('Target')
    if ($null -eq $themePath) {
        return ''
    }

    return Get-PptxThemeName -ThemePartPath $themePath
}

function Get-PptxSlideMasterDisplayName {
    param(
        [Parameter(Mandatory = $true)]
        [string]$MasterPartPath
    )

    $themeName = Get-PptxSlideMasterThemeName -MasterPartPath $MasterPartPath
    if (-not [string]::IsNullOrWhiteSpace($themeName)) {
        return $themeName
    }

    return Get-PptxCsldName -PartPath $MasterPartPath
}

function Test-PptxSlideMasterName {
    param(
        [Parameter(Mandatory = $true)]
        [string]$MasterPartPath,
        [Parameter(Mandatory = $true)]
        [string]$Name
    )

    if (Test-PptxPartNamesEqual -Left (Get-PptxCsldName -PartPath $MasterPartPath) -Right $Name) {
        return $true
    }

    if (Test-PptxPartNamesEqual -Left (Get-PptxSlideMasterThemeName -MasterPartPath $MasterPartPath) -Right $Name) {
        return $true
    }

    return $false
}

function Get-PptxSlideMasterInventory {
    param(
        [Parameter(Mandatory = $true)]
        [string]$WorkDirectory
    )

    $items = New-Object System.Collections.Generic.List[object]
    $mastersDirectory = Join-Path $WorkDirectory 'ppt\slideMasters'
    foreach ($master in Get-PptxNumberedFiles -Directory $mastersDirectory -Prefix 'slideMaster' -Extension '.xml') {
        $csld = Get-PptxCsldName -PartPath $master.Path
        $theme = Get-PptxSlideMasterThemeName -MasterPartPath $master.Path
        $label = $csld
        if ([string]::IsNullOrWhiteSpace($label)) {
            $label = $theme
        }
        if ([string]::IsNullOrWhiteSpace($label)) {
            $label = $master.Name
        }
        [void]$items.Add([PSCustomObject]@{
            Master   = $master
            CsldName = $csld
            ThemeName = $theme
            Label    = $label
        })
    }
    return @($items.ToArray())
}

function Find-PptxSlideMasterByName {
    param(
        [Parameter(Mandatory = $true)]
        [string]$WorkDirectory,
        [Parameter(Mandatory = $true)]
        [string]$Name
    )

    $inventory = @(Get-PptxSlideMasterInventory -WorkDirectory $WorkDirectory)
    foreach ($item in $inventory) {
        if (Test-PptxSlideMasterName -MasterPartPath $item.Master.Path -Name $Name) {
            return $item.Master
        }
    }

    if ($inventory.Count -eq 1) {
        return $inventory[0].Master
    }

    return $null
}

function Find-PptxSlideLayoutByName {
    param(
        [Parameter(Mandatory = $true)]
        [string]$WorkDirectory,
        [Parameter(Mandatory = $true)]
        [string]$Name
    )

    $layoutsDirectory = Join-Path $WorkDirectory 'ppt\slideLayouts'
    $layouts = @(Get-PptxNumberedFiles -Directory $layoutsDirectory -Prefix 'slideLayout' -Extension '.xml')
    foreach ($layout in $layouts) {
        if (Test-PptxPartNamesEqual -Left (Get-PptxCsldName -PartPath $layout.Path) -Right $Name) {
            return $layout
        }
    }

    if ($layouts.Count -eq 1) {
        return $layouts[0]
    }

    return $null
}

function Get-PptxLayoutMasterPath {
    param(
        [Parameter(Mandatory = $true)]
        [string]$LayoutPartPath
    )

    $relsPath = Get-PptxRelsPathForPart -PartFullPath $LayoutPartPath
    if (-not (Test-Path -LiteralPath $relsPath)) {
        return $null
    }

    $document = Get-PptxXmlDocument -Path $relsPath
    $relationship = $document.SelectSingleNode("//*[local-name()='Relationship'][@Type='$script:PptxSlideMasterRelationshipType']")
    if ($null -eq $relationship) {
        return $null
    }

    return Resolve-PptxRelationshipTargetPath -OwnerPartPath $LayoutPartPath -Target $relationship.GetAttribute('Target')
}

function Remove-PptxContentTypeOverrideForPart {
    param(
        [System.Xml.XmlDocument]$ContentTypesDocument,
        [string]$WorkDirectory,
        [string]$PartFullPath
    )

    $partName = '/' + (Resolve-PptxPartNameFromPath -WorkDirectory $WorkDirectory -FullPath $PartFullPath)
    $overrideNode = $ContentTypesDocument.SelectSingleNode("//*[local-name()='Override'][@PartName='$partName']")
    if ($null -ne $overrideNode) {
        [void]$overrideNode.ParentNode.RemoveChild($overrideNode)
    }
}

function Remove-PptxPartWithRels {
    param(
        [string]$PartFullPath,
        [System.Xml.XmlDocument]$ContentTypesDocument,
        [string]$WorkDirectory
    )

    if (-not (Test-Path -LiteralPath $PartFullPath)) {
        return
    }

    Remove-PptxContentTypeOverrideForPart -ContentTypesDocument $ContentTypesDocument `
        -WorkDirectory $WorkDirectory -PartFullPath $PartFullPath

    $relsPath = Get-PptxRelsPathForPart -PartFullPath $PartFullPath
    if (Test-Path -LiteralPath $relsPath) {
        Remove-Item -LiteralPath $relsPath -Force
    }

    Remove-Item -LiteralPath $PartFullPath -Force
}

function Get-PptxSlideLayoutType {
    param(
        [Parameter(Mandatory = $true)]
        [string]$LayoutPartPath
    )

    if (-not (Test-Path -LiteralPath $LayoutPartPath)) {
        return ''
    }

    $document = Get-PptxXmlDocument -Path $LayoutPartPath
    $node = $document.SelectSingleNode('//*[local-name()="sldLayout"]')
    if ($null -eq $node) {
        return ''
    }

    return $node.GetAttribute('type')
}

function Get-PptxSlideLayoutInfo {
    param(
        [Parameter(Mandatory = $true)]
        [string]$LayoutPartPath
    )

    return [PSCustomObject]@{
        Path = $LayoutPartPath
        Name = Get-PptxCsldName -PartPath $LayoutPartPath
        Type = Get-PptxSlideLayoutType -LayoutPartPath $LayoutPartPath
    }
}

function Get-PptxLayoutsForMaster {
    param(
        [Parameter(Mandatory = $true)]
        [string]$WorkDirectory,
        [Parameter(Mandatory = $true)]
        [string]$MasterPartPath
    )

    $masterRelsPath = Get-PptxRelsPathForPart -PartFullPath $MasterPartPath
    if (-not (Test-Path -LiteralPath $masterRelsPath)) {
        return @()
    }

    $results = New-Object System.Collections.Generic.List[object]
    $masterRelsDocument = Get-PptxXmlDocument -Path $masterRelsPath
    foreach ($relationship in @($masterRelsDocument.SelectNodes('//*[local-name()="Relationship"]'))) {
        if ($relationship.GetAttribute('Type') -ne $script:PptxSlideLayoutRelationshipType) {
            continue
        }

        $layoutPath = Resolve-PptxRelationshipTargetPath -OwnerPartPath $MasterPartPath -Target $relationship.GetAttribute('Target')
        if ($null -eq $layoutPath -or -not (Test-Path -LiteralPath $layoutPath)) {
            continue
        }

        $layoutInfo = Get-PptxSlideLayoutInfo -LayoutPartPath $layoutPath
        $layoutInfo | Add-Member -NotePropertyName RelationshipId -NotePropertyValue $relationship.GetAttribute('Id')
        [void]$results.Add($layoutInfo)
    }

    return @($results | ForEach-Object { $_ })
}

function Get-PptxSourceSlideLayoutPath {
    param(
        [Parameter(Mandatory = $true)]
        [string]$SourceWorkDirectory,
        [Parameter(Mandatory = $true)]
        [ValidateRange(1, 100000)]
        [int]$SourceSlideIndex
    )

    $orderedSlides = @(Get-PptxOrderedSlideFileNumbers -WorkDirectory $SourceWorkDirectory)
    if ($SourceSlideIndex -gt $orderedSlides.Count) {
        throw "Page $SourceSlideIndex introuvable dans le fichier source ($($orderedSlides.Count) slide(s) disponible(s))."
    }

    $sourceSlideFileNumber = $orderedSlides[$SourceSlideIndex - 1]
    $sourceSlidePath = Join-Path $SourceWorkDirectory ("ppt\slides\slide$sourceSlideFileNumber.xml")
    $sourceSlideRelsPath = Get-PptxRelsPathForPart -PartFullPath $sourceSlidePath
    if (-not (Test-Path -LiteralPath $sourceSlideRelsPath)) {
        throw "Relations introuvables pour la slide source $SourceSlideIndex."
    }

    $sourceSlideRelsDocument = Get-PptxXmlDocument -Path $sourceSlideRelsPath
    $layoutRelationship = $sourceSlideRelsDocument.SelectSingleNode("//*[local-name()='Relationship'][@Type='$script:PptxSlideLayoutRelationshipType']")
    if ($null -eq $layoutRelationship) {
        throw "Disposition introuvable pour la slide source $SourceSlideIndex."
    }

    return Resolve-PptxRelationshipTargetPath -OwnerPartPath $sourceSlidePath -Target $layoutRelationship.GetAttribute('Target')
}

function Find-PptxLayoutOnMaster {
    param(
        [Parameter(Mandatory = $true)]
        [string]$WorkDirectory,
        [Parameter(Mandatory = $true)]
        [string]$MasterPartPath,
        [string]$LayoutName,
        [string]$LayoutType
    )

    $layouts = @(Get-PptxLayoutsForMaster -WorkDirectory $WorkDirectory -MasterPartPath $MasterPartPath)
    if ($layouts.Count -eq 0) {
        return $null
    }

    if (-not [string]::IsNullOrWhiteSpace($LayoutName)) {
        $matchByName = @($layouts | Where-Object { $_.Name -eq $LayoutName })
        if ($matchByName.Count -gt 0) {
            return $matchByName[0]
        }
    }

    if (-not [string]::IsNullOrWhiteSpace($LayoutType)) {
        $matchByType = @($layouts | Where-Object { $_.Type -eq $LayoutType })
        if ($matchByType.Count -gt 0) {
            return $matchByType[0]
        }
    }

    return $null
}

function Get-PptxNextSldLayoutId {
    param(
        [System.Xml.XmlDocument]$MasterDocument
    )

    [uint32]$maxId = 2147483648
    foreach ($node in @($MasterDocument.SelectNodes('//*[local-name()="sldLayoutId"]'))) {
        $idValue = $node.GetAttribute('id')
        if (-not [string]::IsNullOrWhiteSpace($idValue)) {
            [uint32]$number = $idValue
            if ($number -gt $maxId) {
                $maxId = $number
            }
        }
    }

    return ($maxId + 1)
}

function Import-PptxLayoutToMaster {
    param(
        [Parameter(Mandatory = $true)]
        [string]$SourceWorkDirectory,
        [Parameter(Mandatory = $true)]
        [string]$SourceLayoutPath,
        [Parameter(Mandatory = $true)]
        [string]$DestWorkDirectory,
        [Parameter(Mandatory = $true)]
        [string]$DestMasterPath,
        [System.Xml.XmlDocument]$ContentTypesDocument
    )

    $layoutsDirectory = Join-Path $DestWorkDirectory 'ppt\slideLayouts'
    $layoutsRelsDirectory = Join-Path $DestWorkDirectory 'ppt\slideLayouts\_rels'
    if (-not (Test-Path -LiteralPath $layoutsRelsDirectory)) {
        New-Item -ItemType Directory -Path $layoutsRelsDirectory -Force | Out-Null
    }

    $destLayoutPath = Get-PptxNextNumberedPartPath -Directory $layoutsDirectory -Prefix 'slideLayout' -Extension '.xml'
    Copy-Item -LiteralPath $SourceLayoutPath -Destination $destLayoutPath -Force

    $sourceLayoutRelsPath = Get-PptxRelsPathForPart -PartFullPath $SourceLayoutPath
    $destLayoutRelsPath = Get-PptxRelsPathForPart -PartFullPath $destLayoutPath
    if (Test-Path -LiteralPath $sourceLayoutRelsPath) {
        Copy-Item -LiteralPath $sourceLayoutRelsPath -Destination $destLayoutRelsPath -Force
        $layoutRelsDocument = Get-PptxXmlDocument -Path $destLayoutRelsPath
        $masterRelationship = $layoutRelsDocument.SelectSingleNode("//*[local-name()='Relationship'][@Type='$script:PptxSlideMasterRelationshipType']")
        if ($null -ne $masterRelationship) {
            $newMasterTarget = ConvertTo-PptxRelativeTarget -FromDirectory (Split-Path -Parent $destLayoutPath) -ToPartFullPath $DestMasterPath
            [void]$masterRelationship.SetAttribute('Target', $newMasterTarget)
            Save-PptxXmlDocument -Document $layoutRelsDocument -Path $destLayoutRelsPath
        }
    }

    $partName = '/' + (Resolve-PptxPartNameFromPath -WorkDirectory $DestWorkDirectory -FullPath $destLayoutPath)
    Add-PptxContentTypeForPart -ContentTypesDocument $ContentTypesDocument -PartName $partName

    $masterRelsPath = Get-PptxRelsPathForPart -PartFullPath $DestMasterPath
    $masterRelsDocument = Get-PptxXmlDocument -Path $masterRelsPath
    $relationshipId = Get-PptxNextRelationshipId -RelsDocument $masterRelsDocument
    $layoutTarget = ConvertTo-PptxRelativeTarget -FromDirectory (Split-Path -Parent $DestMasterPath) -ToPartFullPath $destLayoutPath

    $relationship = $masterRelsDocument.CreateElement('Relationship', $script:PptxRelationshipNamespace)
    [void]$relationship.SetAttribute('Id', $relationshipId)
    [void]$relationship.SetAttribute('Type', $script:PptxSlideLayoutRelationshipType)
    [void]$relationship.SetAttribute('Target', $layoutTarget)
    [void]$masterRelsDocument.DocumentElement.AppendChild($relationship)
    Save-PptxXmlDocument -Document $masterRelsDocument -Path $masterRelsPath

    $masterDocument = Get-PptxXmlDocument -Path $DestMasterPath
    $layoutIdList = $masterDocument.SelectSingleNode('//*[local-name()="sldLayoutIdLst"]')
    if ($null -eq $layoutIdList) {
        throw 'Structure PPTX invalide : sldLayoutIdLst introuvable dans le masque slide.'
    }

    $layoutReference = $masterDocument.CreateElement('p', 'sldLayoutId', $script:PptxPresentationNamespace)
    [void]$layoutReference.SetAttribute('id', (Get-PptxNextSldLayoutId -MasterDocument $masterDocument).ToString())
    $layoutRelationshipAttribute = $masterDocument.CreateAttribute('r', 'id', $script:PptxOfficeRelationshipNamespace)
    $layoutRelationshipAttribute.Value = $relationshipId
    [void]$layoutReference.Attributes.Append($layoutRelationshipAttribute)
    [void]$layoutIdList.AppendChild($layoutReference)
    Save-PptxXmlDocument -Document $masterDocument -Path $DestMasterPath

    return $destLayoutPath
}

function Resolve-PptxTemplateLayoutForSourceSlide {
    param(
        [Parameter(Mandatory = $true)]
        [string]$SourceWorkDirectory,
        [Parameter(Mandatory = $true)]
        [ValidateRange(1, 100000)]
        [int]$SourceSlideIndex,
        [Parameter(Mandatory = $true)]
        [string]$DestWorkDirectory,
        [Parameter(Mandatory = $true)]
        [string]$TemplateMasterPath,
        [System.Xml.XmlDocument]$ContentTypesDocument
    )

    $sourceLayoutPath = Get-PptxSourceSlideLayoutPath -SourceWorkDirectory $SourceWorkDirectory -SourceSlideIndex $SourceSlideIndex
    $sourceLayoutInfo = Get-PptxSlideLayoutInfo -LayoutPartPath $sourceLayoutPath
    $existingLayout = Find-PptxLayoutOnMaster -WorkDirectory $DestWorkDirectory -MasterPartPath $TemplateMasterPath `
        -LayoutName $sourceLayoutInfo.Name -LayoutType $sourceLayoutInfo.Type

    if ($null -ne $existingLayout) {
        return $existingLayout.Path
    }

    return Import-PptxLayoutToMaster -SourceWorkDirectory $SourceWorkDirectory -SourceLayoutPath $sourceLayoutPath `
        -DestWorkDirectory $DestWorkDirectory -DestMasterPath $TemplateMasterPath -ContentTypesDocument $ContentTypesDocument
}

function Remove-PptxLayoutFromMaster {
    param(
        [Parameter(Mandatory = $true)]
        [string]$MasterPath,

        [Parameter(Mandatory = $true)]
        [string]$LayoutPath
    )

    $masterRelsPath = Get-PptxRelsPathForPart -PartFullPath $MasterPath
    $masterRelsDocument = Get-PptxXmlDocument -Path $masterRelsPath
    $masterDocument = Get-PptxXmlDocument -Path $MasterPath
    $removedRelationshipId = $null

    foreach ($relationship in @($masterRelsDocument.SelectNodes("//*[local-name()='Relationship'][@Type='$script:PptxSlideLayoutRelationshipType']"))) {
        $targetPath = Resolve-PptxRelationshipTargetPath -OwnerPartPath $MasterPath -Target $relationship.GetAttribute('Target')
        if ($targetPath -eq $LayoutPath) {
            $removedRelationshipId = $relationship.GetAttribute('Id')
            [void]$relationship.ParentNode.RemoveChild($relationship)
            break
        }
    }

    if ([string]::IsNullOrWhiteSpace($removedRelationshipId)) {
        return
    }

    $layoutIdNodesToRemove = New-Object System.Collections.Generic.List[System.Xml.XmlNode]
    foreach ($layoutIdNode in @($masterDocument.SelectNodes('//*[local-name()="sldLayoutId"]'))) {
        foreach ($attribute in $layoutIdNode.Attributes) {
            if ($attribute.LocalName -eq 'id' -and $attribute.NamespaceURI -eq $script:PptxOfficeRelationshipNamespace -and $attribute.Value -eq $removedRelationshipId) {
                [void]$layoutIdNodesToRemove.Add($layoutIdNode)
                break
            }
        }
    }

    foreach ($layoutIdNode in $layoutIdNodesToRemove) {
        [void]$layoutIdNode.ParentNode.RemoveChild($layoutIdNode)
    }

    Save-PptxXmlDocument -Document $masterRelsDocument -Path $masterRelsPath
    Save-PptxXmlDocument -Document $masterDocument -Path $MasterPath
}

function Initialize-PptxTemplateShell {
    param(
        [Parameter(Mandatory = $true)]
        [string]$WorkDirectory,
        [Parameter(Mandatory = $true)]
        [string]$MasterName,
        [Parameter(Mandatory = $true)]
        [string]$LayoutName,
        [System.Xml.XmlDocument]$ContentTypesDocument
    )

    $paths = Get-PptxWorkPaths -WorkDirectory $WorkDirectory
    $keepMaster = Find-PptxSlideMasterByName -WorkDirectory $WorkDirectory -Name $MasterName
    if ($null -eq $keepMaster) {
        $found = @((Get-PptxSlideMasterInventory -WorkDirectory $WorkDirectory) | ForEach-Object { $_.Label })
        $foundLabel = if ($found.Count -gt 0) { ($found -join ', ') } else { '(aucun masque)' }
        throw "Masque slide introuvable dans le modèle : '$MasterName'. Masques présents : $foundLabel."
    }

    $keepLayout = Find-PptxSlideLayoutByName -WorkDirectory $WorkDirectory -Name $LayoutName
    if ($null -eq $keepLayout) {
        $layoutNames = New-Object System.Collections.Generic.List[string]
        $layoutsDirectory = Join-Path $WorkDirectory 'ppt\slideLayouts'
        foreach ($layout in Get-PptxNumberedFiles -Directory $layoutsDirectory -Prefix 'slideLayout' -Extension '.xml') {
            $layoutName = Get-PptxCsldName -PartPath $layout.Path
            if ([string]::IsNullOrWhiteSpace($layoutName)) {
                $layoutName = $layout.Name
            }
            [void]$layoutNames.Add($layoutName)
        }
        $foundLabel = if ($layoutNames.Count -gt 0) { ($layoutNames.ToArray() -join ', ') } else { '(aucune disposition)' }
        throw "Disposition slide introuvable dans le modèle : '$LayoutName'. Dispositions présentes : $foundLabel."
    }

    $layoutMasterPath = Get-PptxLayoutMasterPath -LayoutPartPath $keepLayout.Path
    if ($layoutMasterPath -ne $keepMaster.Path) {
        throw "La disposition '$LayoutName' n'appartient pas au masque '$MasterName'."
    }

    $layoutsDirectory = Join-Path $WorkDirectory 'ppt\slideLayouts'
    foreach ($layout in Get-PptxNumberedFiles -Directory $layoutsDirectory -Prefix 'slideLayout' -Extension '.xml') {
        $masterPath = Get-PptxLayoutMasterPath -LayoutPartPath $layout.Path
        if ($null -ne $masterPath -and $masterPath -ne $keepMaster.Path) {
            Remove-PptxPartWithRels -PartFullPath $layout.Path -ContentTypesDocument $ContentTypesDocument -WorkDirectory $WorkDirectory
            continue
        }

        if ($layout.Path -ne $keepLayout.Path) {
            Remove-PptxLayoutFromMaster -MasterPath $keepMaster.Path -LayoutPath $layout.Path
            Remove-PptxPartWithRels -PartFullPath $layout.Path -ContentTypesDocument $ContentTypesDocument -WorkDirectory $WorkDirectory
        }
    }

    $mastersDirectory = Join-Path $WorkDirectory 'ppt\slideMasters'
    foreach ($master in Get-PptxNumberedFiles -Directory $mastersDirectory -Prefix 'slideMaster' -Extension '.xml') {
        if ($master.Number -eq $keepMaster.Number) {
            continue
        }

        foreach ($layout in @(Get-PptxLayoutsForMaster -WorkDirectory $WorkDirectory -MasterPartPath $master.Path)) {
            Remove-PptxPartWithRels -PartFullPath $layout.Path -ContentTypesDocument $ContentTypesDocument -WorkDirectory $WorkDirectory
        }

        Remove-PptxPartWithRels -PartFullPath $master.Path -ContentTypesDocument $ContentTypesDocument -WorkDirectory $WorkDirectory
    }

    $presentationDocument = Get-PptxXmlDocument -Path $paths.PresentationPath
    $presentationRelsDocument = Get-PptxXmlDocument -Path $paths.PresentationRelsPath
    $masterRelationshipId = $null

    foreach ($relationship in @($presentationRelsDocument.SelectNodes('//*[local-name()="Relationship"]'))) {
        if ($relationship.GetAttribute('Type') -ne $script:PptxSlideMasterRelationshipType) {
            continue
        }

        $targetPath = Resolve-PptxRelationshipTargetPath -OwnerPartPath $paths.PresentationPath -Target $relationship.GetAttribute('Target')
        if ($targetPath -eq $keepMaster.Path) {
            $masterRelationshipId = $relationship.GetAttribute('Id')
            break
        }
    }

    if ([string]::IsNullOrWhiteSpace($masterRelationshipId)) {
        throw "Relation introuvable pour le masque '$MasterName' dans presentation.xml.rels."
    }

    $nodesToRemove = @($presentationRelsDocument.SelectNodes("//*[local-name()='Relationship'][@Type='$script:PptxSlideMasterRelationshipType']"))
    foreach ($node in $nodesToRemove) {
        if ($node.GetAttribute('Id') -ne $masterRelationshipId) {
            [void]$node.ParentNode.RemoveChild($node)
        }
    }

    $masterIdList = $presentationDocument.SelectSingleNode('//*[local-name()="sldMasterIdLst"]')
    if ($null -eq $masterIdList) {
        throw 'Structure PPTX invalide : sldMasterIdLst introuvable.'
    }

    while ($masterIdList.HasChildNodes) {
        [void]$masterIdList.RemoveChild($masterIdList.FirstChild)
    }

    $masterReference = $presentationDocument.CreateElement('p', 'sldMasterId', $script:PptxPresentationNamespace)
    [void]$masterReference.SetAttribute('id', '2147483648')
    $masterRelationshipAttribute = $presentationDocument.CreateAttribute('r', 'id', $script:PptxOfficeRelationshipNamespace)
    $masterRelationshipAttribute.Value = $masterRelationshipId
    [void]$masterReference.Attributes.Append($masterRelationshipAttribute)
    [void]$masterIdList.AppendChild($masterReference)

    Save-PptxXmlDocument -Document $presentationDocument -Path $paths.PresentationPath
    Save-PptxXmlDocument -Document $presentationRelsDocument -Path $paths.PresentationRelsPath

    return [PSCustomObject]@{
        MasterPath = $keepMaster.Path
        LayoutPath = $keepLayout.Path
        MasterName = $MasterName
        LayoutName = $LayoutName
    }
}

function Set-PptxSlideLayoutReference {
    param(
        [Parameter(Mandatory = $true)]
        [string]$SlidePartPath,
        [Parameter(Mandatory = $true)]
        [string]$LayoutPartFullPath
    )

    $relsPath = Get-PptxRelsPathForPart -PartFullPath $SlidePartPath
    $relsDirectory = Split-Path -Parent $relsPath
    if (-not (Test-Path -LiteralPath $relsDirectory)) {
        New-Item -ItemType Directory -Path $relsDirectory -Force | Out-Null
    }

    if (Test-Path -LiteralPath $relsPath) {
        $relsDocument = Get-PptxXmlDocument -Path $relsPath
    }
    else {
        $relsDocument = New-Object System.Xml.XmlDocument
        $root = $relsDocument.CreateElement('Relationships', $script:PptxRelationshipNamespace)
        [void]$relsDocument.AppendChild($root)
    }

    $layoutRelationship = $relsDocument.SelectSingleNode("//*[local-name()='Relationship'][@Type='$script:PptxSlideLayoutRelationshipType']")
    $relativeTarget = ConvertTo-PptxRelativeTarget -FromDirectory (Split-Path -Parent $SlidePartPath) -ToPartFullPath $LayoutPartFullPath

    if ($null -eq $layoutRelationship) {
        $nextRelationshipId = Get-PptxNextRelationshipId -RelsDocument $relsDocument
        $layoutRelationship = $relsDocument.CreateElement('Relationship', $script:PptxRelationshipNamespace)
        [void]$layoutRelationship.SetAttribute('Id', $nextRelationshipId)
        [void]$layoutRelationship.SetAttribute('Type', $script:PptxSlideLayoutRelationshipType)
        [void]$layoutRelationship.SetAttribute('Target', $relativeTarget)
        [void]$relsDocument.DocumentElement.AppendChild($layoutRelationship)
    }
    else {
        [void]$layoutRelationship.SetAttribute('Target', $relativeTarget)
    }

    Save-PptxXmlDocument -Document $relsDocument -Path $relsPath
    Repair-PptxSlideLayoutRelationshipId -SlidePath $SlidePartPath
}

function Repair-PptxSlideLayoutRelationshipId {
    param(
        [Parameter(Mandatory = $true)]
        [string]$SlidePath
    )

    $relsPath = Get-PptxRelsPathForPart -PartFullPath $SlidePath
    if (-not (Test-Path -LiteralPath $relsPath)) {
        return
    }

    $relsDocument = Get-PptxXmlDocument -Path $relsPath
    $layoutRelationship = $relsDocument.SelectSingleNode("//*[local-name()='Relationship'][@Type='$script:PptxSlideLayoutRelationshipType']")
    if ($null -eq $layoutRelationship) {
        return
    }

    $oldLayoutId = $layoutRelationship.GetAttribute('Id')
    if ($oldLayoutId -eq 'rId1') {
        return
    }

    $occupant = $relsDocument.SelectSingleNode("//*[local-name()='Relationship'][@Id='rId1']")
    $oldIdToNewId = @{}
    if ($null -eq $occupant) {
        [void]$layoutRelationship.SetAttribute('Id', 'rId1')
        $oldIdToNewId[$oldLayoutId] = 'rId1'
    }
    else {
        [void]$layoutRelationship.SetAttribute('Id', 'rIdTempSwap')
        [void]$occupant.SetAttribute('Id', $oldLayoutId)
        [void]$layoutRelationship.SetAttribute('Id', 'rId1')
        $oldIdToNewId['rId1'] = $oldLayoutId
        $oldIdToNewId[$oldLayoutId] = 'rId1'
    }

    Save-PptxXmlDocument -Document $relsDocument -Path $relsPath

    if (-not (Test-Path -LiteralPath $SlidePath) -or $oldIdToNewId.Count -eq 0) {
        return
    }

    $slideDocument = Get-PptxXmlDocument -Path $SlidePath
    $before = $slideDocument.OuterXml
    Update-PptxXmlRelationshipReferenceIds -Document $slideDocument -OldIdToNewId $oldIdToNewId
    if ($slideDocument.OuterXml -ne $before) {
        Save-PptxXmlDocument -Document $slideDocument -Path $SlidePath
    }
}

function Repair-PptxSlideLayoutRelationshipIds {
    param(
        [Parameter(Mandatory = $true)]
        [string]$WorkDirectory
    )

    $slidesDirectory = Join-Path $WorkDirectory 'ppt\slides'
    foreach ($slide in @(Get-PptxNumberedFiles -Directory $slidesDirectory -Prefix 'slide' -Extension '.xml')) {
        Repair-PptxSlideLayoutRelationshipId -SlidePath $slide.Path
    }
}

function Copy-PptxPartTree {
    param(
        [Parameter(Mandatory = $true)]
        [string]$SourceWorkDirectory,
        [Parameter(Mandatory = $true)]
        [string]$DestWorkDirectory,
        [Parameter(Mandatory = $true)]
        [string]$SourcePartPath,
        [Parameter(Mandatory = $true)]
        [string]$DestPartPath,
        [hashtable]$CopiedPartsMap,
        [System.Xml.XmlDocument]$DestContentTypesDocument,
        [string[]]$SkipRelationshipTypes = @(),
        [hashtable]$SlideLinkMap = $null
    )

    $plannedPartsMap = @{}
    $queue = [System.Collections.Queue]::new()
    $queue.Enqueue([PSCustomObject]@{
        SourcePartPath = $SourcePartPath
        DestPartPath   = $DestPartPath
    })
    $plannedPartsMap[[System.IO.Path]::GetFullPath($SourcePartPath)] = [System.IO.Path]::GetFullPath($DestPartPath)

    while ($queue.Count -gt 0) {
        $item = $queue.Dequeue()
        $sourcePartPath = [System.IO.Path]::GetFullPath($item.SourcePartPath)
        $destPartPath = [System.IO.Path]::GetFullPath($item.DestPartPath)

        if ($CopiedPartsMap.ContainsKey($sourcePartPath)) {
            continue
        }

        $destDirectory = Split-Path -Parent $destPartPath
        if (-not (Test-Path -LiteralPath $destDirectory)) {
            New-Item -ItemType Directory -Path $destDirectory -Force | Out-Null
        }

        Copy-Item -LiteralPath $sourcePartPath -Destination $destPartPath -Force
        $CopiedPartsMap[$sourcePartPath] = $destPartPath

        $partName = '/' + (Resolve-PptxPartNameFromPath -WorkDirectory $DestWorkDirectory -FullPath $destPartPath)
        Add-PptxContentTypeForPart -ContentTypesDocument $DestContentTypesDocument -PartName $partName

        $relsPath = Get-PptxRelsPathForPart -PartFullPath $destPartPath
        $sourceRelsPath = Get-PptxRelsPathForPart -PartFullPath $sourcePartPath
        if (-not (Test-Path -LiteralPath $sourceRelsPath)) {
            continue
        }

        if (-not (Test-Path -LiteralPath (Split-Path -Parent $relsPath))) {
            New-Item -ItemType Directory -Path (Split-Path -Parent $relsPath) -Force | Out-Null
        }

        Copy-Item -LiteralPath $sourceRelsPath -Destination $relsPath -Force
        $relsDocument = Get-PptxXmlDocument -Path $relsPath
        $ownerDirectory = Split-Path -Parent $destPartPath
        $relationshipModified = $false
        $removedSlideRelationshipIds = New-Object System.Collections.Generic.List[string]

        foreach ($relationship in @($relsDocument.SelectNodes('//*[local-name()="Relationship"]'))) {
            $relationshipType = $relationship.GetAttribute('Type')
            if ($SkipRelationshipTypes -contains $relationshipType) {
                [void]$relationship.ParentNode.RemoveChild($relationship)
                $relationshipModified = $true
                continue
            }

            if (($relationship.GetAttribute('TargetMode') + '') -eq 'External') {
                continue
            }

            if ($null -ne $SlideLinkMap -and $relationshipType -eq $script:PptxSlideRelationshipType) {
                $linkedTarget = $relationship.GetAttribute('Target')
                $linkedSourcePath = Resolve-PptxRelationshipTargetPath -OwnerPartPath $sourcePartPath -Target $linkedTarget
                $linkedDestPath = $null
                if (-not [string]::IsNullOrWhiteSpace($linkedSourcePath)) {
                    $linkedSourcePath = [System.IO.Path]::GetFullPath($linkedSourcePath)
                    if ($SlideLinkMap.ContainsKey($linkedSourcePath)) {
                        $linkedDestPath = [string]$SlideLinkMap[$linkedSourcePath]
                    }
                }

                if (-not [string]::IsNullOrWhiteSpace($linkedDestPath)) {
                    $newLinkedTarget = ConvertTo-PptxRelativeTarget -FromDirectory $ownerDirectory -ToPartFullPath $linkedDestPath
                    if ($relationship.GetAttribute('Target') -ne $newLinkedTarget) {
                        [void]$relationship.SetAttribute('Target', $newLinkedTarget)
                        $relationshipModified = $true
                    }
                }
                else {
                    [void]$removedSlideRelationshipIds.Add($relationship.GetAttribute('Id'))
                    [void]$relationship.ParentNode.RemoveChild($relationship)
                    $relationshipModified = $true
                }
                continue
            }

            if ($relationshipType -eq $script:PptxNotesMasterRelationshipType) {
                $existingNotesMaster = Find-PptxExistingNotesMasterPath -WorkDirectory $DestWorkDirectory
                if (-not [string]::IsNullOrWhiteSpace($existingNotesMaster)) {
                    $newNotesTarget = ConvertTo-PptxRelativeTarget -FromDirectory $ownerDirectory -ToPartFullPath $existingNotesMaster
                    if ($relationship.GetAttribute('Target') -ne $newNotesTarget) {
                        [void]$relationship.SetAttribute('Target', $newNotesTarget)
                        $relationshipModified = $true
                    }
                    continue
                }
            }

            $target = $relationship.GetAttribute('Target')
            $targetPartPath = Resolve-PptxRelationshipTargetPath -OwnerPartPath $sourcePartPath -Target $target
            if ($null -eq $targetPartPath -or -not (Test-Path -LiteralPath $targetPartPath)) {
                continue
            }

            if ($CopiedPartsMap.ContainsKey($targetPartPath)) {
                $resolvedDestPath = $CopiedPartsMap[$targetPartPath]
            }
            elseif ($plannedPartsMap.ContainsKey($targetPartPath)) {
                $resolvedDestPath = $plannedPartsMap[$targetPartPath]
            }
            else {
                $resolvedDestPath = Get-PptxUniqueDestPartPath -SourceWorkDirectory $SourceWorkDirectory `
                    -DestWorkDirectory $DestWorkDirectory -SourceFullPath $targetPartPath -CopiedPartsMap $CopiedPartsMap
                $plannedPartsMap[$targetPartPath] = $resolvedDestPath
                $queue.Enqueue([PSCustomObject]@{
                    SourcePartPath = $targetPartPath
                    DestPartPath   = $resolvedDestPath
                })
            }

            $newTarget = ConvertTo-PptxRelativeTarget -FromDirectory $ownerDirectory -ToPartFullPath $resolvedDestPath
            if ($relationship.GetAttribute('Target') -ne $newTarget) {
                [void]$relationship.SetAttribute('Target', $newTarget)
                $relationshipModified = $true
            }
        }

        if ($removedSlideRelationshipIds.Count -gt 0 -and (Test-Path -LiteralPath $destPartPath)) {
            $partDocument = Get-PptxXmlDocument -Path $destPartPath
            $removedIdSet = @{}
            foreach ($removedId in $removedSlideRelationshipIds) {
                if (-not [string]::IsNullOrWhiteSpace($removedId)) {
                    $removedIdSet[$removedId] = $true
                }
            }
            foreach ($node in @($partDocument.SelectNodes('//*[local-name()="hlinkClick"]'))) {
                $linkId = $null
                foreach ($attribute in @($node.Attributes)) {
                    if ($attribute.LocalName -eq 'id' -and $attribute.NamespaceURI -eq $script:PptxOfficeRelationshipNamespace) {
                        $linkId = $attribute.Value
                        break
                    }
                }
                if (-not [string]::IsNullOrWhiteSpace($linkId) -and $removedIdSet.ContainsKey($linkId) -and $null -ne $node.ParentNode) {
                    [void]$node.ParentNode.RemoveChild($node)
                }
            }
            Save-PptxXmlDocument -Document $partDocument -Path $destPartPath
        }

        if ($relationshipModified) {
            Save-PptxXmlDocument -Document $relsDocument -Path $relsPath
        }
    }
}

function Remove-PptxSlideFiles {
    param(
        [Parameter(Mandatory = $true)]
        $SlideEntry,
        [Parameter(Mandatory = $true)]
        $Paths,
        [System.Xml.XmlDocument]$ContentTypesDocument
    )

    $slideRelsPath = Join-Path $Paths.SlideRelsDirectory ("slide$($SlideEntry.Number).xml.rels")
    if (Test-Path -LiteralPath $slideRelsPath) {
        $relsDocument = Get-PptxXmlDocument -Path $slideRelsPath
        $notesRelationship = $relsDocument.SelectSingleNode("//*[local-name()='Relationship'][@Type='$script:PptxNotesSlideRelationshipType']")
        if ($null -ne $notesRelationship) {
            $notesTarget = Resolve-PptxRelationshipTargetPath -OwnerPartPath $SlideEntry.Path -Target $notesRelationship.GetAttribute('Target')
            if ($null -ne $notesTarget -and (Test-Path -LiteralPath $notesTarget)) {
                Remove-Item -LiteralPath $notesTarget -Force
                $notesRelsPath = Get-PptxRelsPathForPart -PartFullPath $notesTarget
                if (Test-Path -LiteralPath $notesRelsPath) {
                    Remove-Item -LiteralPath $notesRelsPath -Force
                }
            }
        }
        Remove-Item -LiteralPath $slideRelsPath -Force
    }

    Remove-Item -LiteralPath $SlideEntry.Path -Force

    $overrideNode = $ContentTypesDocument.SelectSingleNode("//*[local-name()='Override'][@PartName='/ppt/slides/slide$($SlideEntry.Number).xml']")
    if ($null -ne $overrideNode) {
        [void]$overrideNode.ParentNode.RemoveChild($overrideNode)
    }
}

function Remove-PptxAllSlides {
    param(
        [Parameter(Mandatory = $true)]
        [string]$WorkDirectory,
        [System.Xml.XmlDocument]$ContentTypesDocument
    )

    $paths = Get-PptxWorkPaths -WorkDirectory $WorkDirectory
    foreach ($slide in Get-PptxNumberedFiles -Directory $paths.SlidesDirectory -Prefix 'slide' -Extension '.xml') {
        Remove-PptxSlideFiles -SlideEntry $slide -Paths $paths -ContentTypesDocument $ContentTypesDocument
    }
}

function Remove-PptxSlidesExcept {
    param(
        [Parameter(Mandatory = $true)]
        [string]$WorkDirectory,
        [Parameter(Mandatory = $true)]
        [int[]]$KeepSlideNumbers,
        [System.Xml.XmlDocument]$ContentTypesDocument
    )

    $paths = Get-PptxWorkPaths -WorkDirectory $WorkDirectory
    foreach ($slide in Get-PptxNumberedFiles -Directory $paths.SlidesDirectory -Prefix 'slide' -Extension '.xml') {
        if ($KeepSlideNumbers -contains $slide.Number) {
            continue
        }

        Remove-PptxSlideFiles -SlideEntry $slide -Paths $paths -ContentTypesDocument $ContentTypesDocument
    }
}

function Import-PptxSlideAtIndex {
    param(
        [Parameter(Mandatory = $true)]
        [string]$SourceWorkDirectory,
        [Parameter(Mandatory = $true)]
        [string]$DestWorkDirectory,
        [Parameter(Mandatory = $true)]
        [ValidateRange(1, 100000)]
        [int]$SourceSlideIndex,
        [Parameter(Mandatory = $true)]
        [int]$DestSlideNumber,
        [hashtable]$CopiedPartsMap,
        [System.Xml.XmlDocument]$DestContentTypesDocument,
        [string]$TemplateLayoutPath = $null,
        [hashtable]$SlideLinkMap = $null
    )

    $orderedSlides = @(Get-PptxOrderedSlideFileNumbers -WorkDirectory $SourceWorkDirectory)
    if ($SourceSlideIndex -gt $orderedSlides.Count) {
        throw "Page $SourceSlideIndex introuvable dans le fichier source ($($orderedSlides.Count) slide(s) disponible(s))."
    }

    $sourceSlideFileNumber = $orderedSlides[$SourceSlideIndex - 1]
    $sourceSlidePath = Join-Path $SourceWorkDirectory ("ppt\slides\slide$sourceSlideFileNumber.xml")
    $destSlidePath = Join-Path $DestWorkDirectory ("ppt\slides\slide$DestSlideNumber.xml")
    $skipRelationshipTypes = @()
    if (-not [string]::IsNullOrWhiteSpace($TemplateLayoutPath)) {
        $skipRelationshipTypes = @($script:PptxSlideLayoutRelationshipType)
    }

    Copy-PptxPartTree -SourceWorkDirectory $SourceWorkDirectory -DestWorkDirectory $DestWorkDirectory `
        -SourcePartPath $sourceSlidePath -DestPartPath $destSlidePath `
        -CopiedPartsMap $CopiedPartsMap -DestContentTypesDocument $DestContentTypesDocument `
        -SkipRelationshipTypes $skipRelationshipTypes -SlideLinkMap $SlideLinkMap

    Reset-PptxSlideCreationIds -SlidePath $destSlidePath

    if (-not [string]::IsNullOrWhiteSpace($TemplateLayoutPath)) {
        Set-PptxSlideLayoutReference -SlidePartPath $destSlidePath -LayoutPartFullPath $TemplateLayoutPath
    }
}

function Set-PptxPresentationSlideReferences {
    param(
        [System.Xml.XmlDocument]$PresentationRelsDocument,
        [int[]]$SlideNumbersInOrder
    )

    $nodesToRemove = @($PresentationRelsDocument.SelectNodes("//*[local-name()='Relationship'][@Type='$script:PptxSlideRelationshipType']"))
    foreach ($node in $nodesToRemove) {
        [void]$node.ParentNode.RemoveChild($node)
    }

    foreach ($slideNumber in $SlideNumbersInOrder) {
        $relationship = $PresentationRelsDocument.CreateElement('Relationship', $script:PptxRelationshipNamespace)
        [void]$relationship.SetAttribute('Id', "tmpSlide$slideNumber")
        [void]$relationship.SetAttribute('Type', $script:PptxSlideRelationshipType)
        [void]$relationship.SetAttribute('Target', "slides/slide$slideNumber.xml")
        [void]$PresentationRelsDocument.DocumentElement.AppendChild($relationship)
    }
}

function ConvertTo-PptxSequentialSlideNumbers {
    param(
        [Parameter(Mandatory = $true)]
        [string]$WorkDirectory,
        [Parameter(Mandatory = $true)]
        [int[]]$SlideNumbersInOrder,
        [System.Xml.XmlDocument]$ContentTypesDocument
    )

    $paths = Get-PptxWorkPaths -WorkDirectory $WorkDirectory
    $tempMoves = New-Object System.Collections.Generic.List[object]

    for ($index = 0; $index -lt $SlideNumbersInOrder.Count; $index++) {
        $oldNumber = $SlideNumbersInOrder[$index]
        $newNumber = $index + 1
        if ($oldNumber -eq $newNumber) {
            continue
        }

        $tempSlideName = "slide_temp_$index.xml"
        $tempSlidePath = Join-Path $paths.SlidesDirectory $tempSlideName
        $oldSlidePath = Join-Path $paths.SlidesDirectory "slide$oldNumber.xml"
        $oldSlideRelsPath = Join-Path $paths.SlideRelsDirectory "slide$oldNumber.xml.rels"
        $tempSlideRelsPath = Join-Path $paths.SlideRelsDirectory "$tempSlideName.rels"

        Move-Item -LiteralPath $oldSlidePath -Destination $tempSlidePath -Force
        if (Test-Path -LiteralPath $oldSlideRelsPath) {
            Move-Item -LiteralPath $oldSlideRelsPath -Destination $tempSlideRelsPath -Force
        }

        [void]$tempMoves.Add([PSCustomObject]@{
            TempSlidePath     = $tempSlidePath
            TempSlideRelsPath = $tempSlideRelsPath
            NewNumber         = $newNumber
        })
    }

    foreach ($move in $tempMoves) {
        $newSlidePath = Join-Path $paths.SlidesDirectory ("slide$($move.NewNumber).xml")
        $newSlideRelsPath = Join-Path $paths.SlideRelsDirectory ("slide$($move.NewNumber).xml.rels")

        Move-Item -LiteralPath $move.TempSlidePath -Destination $newSlidePath -Force
        if (Test-Path -LiteralPath $move.TempSlideRelsPath) {
            Move-Item -LiteralPath $move.TempSlideRelsPath -Destination $newSlideRelsPath -Force
        }

        $oldPartName = '/' + (Resolve-PptxPartNameFromPath -WorkDirectory $WorkDirectory -FullPath $move.TempSlidePath)
        $newPartName = "/ppt/slides/slide$($move.NewNumber).xml"
        $overrideNode = $ContentTypesDocument.SelectSingleNode("//*[local-name()='Override'][@PartName='$oldPartName']")
        if ($null -ne $overrideNode) {
            [void]$overrideNode.ParentNode.RemoveChild($overrideNode)
        }
        Add-PptxContentTypeForPart -ContentTypesDocument $ContentTypesDocument -PartName $newPartName
    }
}

function Set-PptxAppPropertiesCompiled {
    param(
        [string]$AppPropertiesPath,
        [int]$FinalSlideCount,
        [string[]]$SlideTitles
    )

    if (-not (Test-Path -LiteralPath $AppPropertiesPath)) {
        return
    }

    $document = Get-PptxXmlDocument -Path $AppPropertiesPath
    $vtNamespaceUri = 'http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes'

    $slidesNode = $document.SelectSingleNode('//*[local-name()="Slides"]')
    if ($null -ne $slidesNode) {
        $slidesNode.InnerText = $FinalSlideCount.ToString()
    }

    $headingCountNodes = @($document.SelectNodes('//*[local-name()="HeadingPairs"]//*[local-name()="i4"]'))
    if ($headingCountNodes.Count -gt 0) {
        $headingCountNodes[$headingCountNodes.Count - 1].InnerText = $FinalSlideCount.ToString()
    }

    $titlesVector = $document.SelectSingleNode('//*[local-name()="TitlesOfParts"]//*[local-name()="vector"]')
    if ($null -ne $titlesVector) {
        while ($titlesVector.HasChildNodes) {
            [void]$titlesVector.RemoveChild($titlesVector.FirstChild)
        }

        foreach ($title in $SlideTitles) {
            $titleValue = $document.CreateElement('lpstr', $vtNamespaceUri)
            $titleValue.InnerText = $title
            [void]$titlesVector.AppendChild($titleValue)
        }

        [void]$titlesVector.SetAttribute('size', $SlideTitles.Count.ToString())
    }

    Save-PptxXmlDocument -Document $document -Path $AppPropertiesPath
}

function New-PptxSourcesFromAllSlides {
    param(
        [Parameter(Mandatory = $true)]
        [string]$SourcePath
    )

    $slideCount = Get-PptxSlideCount -InputPath $SourcePath
    if ($slideCount -lt 1) {
        throw "Aucune slide dans le fichier : $SourcePath"
    }

    return @(1..$slideCount | ForEach-Object {
        [PSCustomObject]@{
            Path = $SourcePath
            Page = $_
        }
    })
}

function Test-PptxGxFtFileName {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Path
    )

    $baseName = [System.IO.Path]::GetFileNameWithoutExtension($Path)
    $baseName = $baseName -replace '^_+', ''
    $words = @($baseName -split '\s+' | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
    if ($words.Count -lt 2) {
        return $false
    }

    return $words[1].StartsWith('FT', [System.StringComparison]::OrdinalIgnoreCase)
}

function Read-PptxPackageText {
    param(
        [string]$Path,
        [string]$EntryName
    )

    $zip = [System.IO.Compression.ZipFile]::OpenRead($Path)
    try {
        $entry = $zip.GetEntry($EntryName)
        if ($null -eq $entry) {
            throw "Entrée introuvable dans le fichier : $EntryName"
        }
        $reader = New-Object System.IO.StreamReader($entry.Open(), [System.Text.Encoding]::UTF8)
        try { return $reader.ReadToEnd() }
        finally { $reader.Dispose() }
    }
    finally {
        $zip.Dispose()
    }
}

function Get-PptxPackageEntryNames {
    param(
        [string]$Path,
        [string]$Pattern
    )

    $zip = [System.IO.Compression.ZipFile]::OpenRead($Path)
    try {
        $names = New-Object System.Collections.Generic.List[string]
        foreach ($entry in $zip.Entries) {
            if ($entry.FullName -match $Pattern) {
                [void]$names.Add($entry.FullName)
            }
        }
        Write-Output -NoEnumerate $names
    }
    finally {
        $zip.Dispose()
    }
}

function Get-PptxDrawingDocument {
    param([string]$Xml)

    $document = New-Object System.Xml.XmlDocument
    $document.PreserveWhitespace = $true
    $document.LoadXml($Xml)
    $ns = New-Object System.Xml.XmlNamespaceManager($document.NameTable)
    $ns.AddNamespace('a', 'http://schemas.openxmlformats.org/drawingml/2006/main')
    $ns.AddNamespace('p', 'http://schemas.openxmlformats.org/presentationml/2006/main')
    $ns.AddNamespace('r', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships')
    return [pscustomobject]@{ Document = $document; Ns = $ns }
}

function Get-PptxDrawingShapeBox {
    param($Shape, $Ns)

    $off = $Shape.SelectSingleNode('p:spPr/a:xfrm/a:off', $Ns)
    $ext = $Shape.SelectSingleNode('p:spPr/a:xfrm/a:ext', $Ns)
    if ($null -eq $off -or $null -eq $ext) {
        return $null
    }

    return [pscustomobject]@{
        X  = [int64]$off.GetAttribute('x')
        Y  = [int64]$off.GetAttribute('y')
        Cx = [int64]$ext.GetAttribute('cx')
        Cy = [int64]$ext.GetAttribute('cy')
    }
}

function Test-PptxDrawingZone {
    param(
        $Left,
        $Right,
        [int64]$ToleranceX = 180000,
        [int64]$ToleranceY = 180000,
        [int64]$ToleranceCx = 180000,
        [int64]$ToleranceCy = 180000
    )

    if ($null -eq $Left -or $null -eq $Right) {
        return $false
    }

    return ([Math]::Abs($Left.X - $Right.X) -le $ToleranceX -and [Math]::Abs($Left.Y - $Right.Y) -le $ToleranceY -and [Math]::Abs($Left.Cx - $Right.Cx) -le $ToleranceCx -and [Math]::Abs($Left.Cy - $Right.Cy) -le $ToleranceCy)
}

function Find-PptxDrawingTitledShape {
    param($Document, $Ns, [string]$Title)

    # Repere par le nom de l'element (volet Selection de PowerPoint), puis par le titre (texte de remplacement) a defaut.
    foreach ($attributeName in @('name', 'title')) {
        foreach ($path in @('//p:sp', '//p:pic', '//p:cxnSp', '//p:grpSp')) {
            $shapes = $Document.SelectNodes($path, $Ns)
            if ($null -eq $shapes) { continue }
            foreach ($shape in $shapes) {
                $mark = $null
                foreach ($relative in @('p:nvSpPr/p:cNvPr', 'p:nvPicPr/p:cNvPr', 'p:nvCxnSpPr/p:cNvPr', 'p:nvGrpSpPr/p:cNvPr')) {
                    $mark = $shape.SelectSingleNode($relative, $Ns)
                    if ($null -ne $mark) { break }
                }
                if ($null -ne $mark -and $mark.GetAttribute($attributeName) -eq $Title) {
                    return $shape
                }
            }
        }
    }

    return $null
}

function Find-PptxDrawingZoneShape {
    param(
        $Document,
        $Ns,
        $Box,
        [int64]$ToleranceX = 180000,
        [int64]$ToleranceY = 180000,
        [int64]$ToleranceCx = 180000,
        [int64]$ToleranceCy = 180000
    )

    $best = $null
    $bestScore = [int64]::MaxValue
    $shapes = $Document.SelectNodes('//p:sp', $Ns)
    if ($null -eq $shapes) { return $null }
    foreach ($shape in $shapes) {
        $candidate = Get-PptxDrawingShapeBox -Shape $shape -Ns $Ns
        if (-not (Test-PptxDrawingZone -Left $Box -Right $candidate -ToleranceX $ToleranceX -ToleranceY $ToleranceY -ToleranceCx $ToleranceCx -ToleranceCy $ToleranceCy)) {
            continue
        }
        $score = [Math]::Abs($Box.X - $candidate.X) + [Math]::Abs($Box.Y - $candidate.Y) + [Math]::Abs($Box.Cx - $candidate.Cx) + [Math]::Abs($Box.Cy - $candidate.Cy)
        if ($score -lt $bestScore) {
            $best = $shape
            $bestScore = $score
        }
    }

    return $best
}

function Set-PptxDrawingShapeId {
    param($Shape, $Ns, [string]$Id)

    foreach ($relative in @('p:nvSpPr/p:cNvPr', 'p:nvPicPr/p:cNvPr', 'p:nvCxnSpPr/p:cNvPr', 'p:nvGrpSpPr/p:cNvPr')) {
        $mark = $Shape.SelectSingleNode($relative, $Ns)
        if ($null -ne $mark) {
            $mark.SetAttribute('id', $Id)
            return
        }
    }
}

function Get-PptxDrawingNextShapeId {
    param($Document, $Ns)

    $next = 1
    $marks = $Document.SelectNodes('//p:cNvPr', $Ns)
    if ($null -eq $marks) { return $next }
    foreach ($mark in $marks) {
        $id = 0
        if ([int]::TryParse($mark.GetAttribute('id'), [ref]$id) -and $id -ge $next) {
            $next = $id + 1
        }
    }

    return $next
}

function ConvertTo-PptxDrawingXmlText {
    param($Document)

    $xml = $Document.OuterXml
    if (-not $xml.StartsWith('<?xml')) {
        $xml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + $xml
    }

    return $xml
}

function Write-PptxPackageText {
    param($Zip, [string]$EntryName, [string]$Xml)

    $entry = $Zip.GetEntry($EntryName)
    if ($null -eq $entry) {
        throw "Entrée absente du fichier : $EntryName"
    }
    $entry.Delete()
    $created = $Zip.CreateEntry($EntryName)
    $stream = $created.Open()
    try {
        $bytes = (New-Object System.Text.UTF8Encoding $false).GetBytes($Xml)
        $stream.Write($bytes, 0, $bytes.Length)
    }
    finally {
        $stream.Dispose()
    }
}

function Get-PptxGxMasterShape {
    param(
        [string]$TemplatePath,
        [string]$Title
    )

    $masters = Get-PptxPackageEntryNames -Path $TemplatePath -Pattern '^ppt/slideMasters/slideMaster\d+\.xml$'
    foreach ($entryName in $masters) {
        $master = Get-PptxDrawingDocument -Xml (Read-PptxPackageText -Path $TemplatePath -EntryName $entryName)
        $shape = Find-PptxDrawingTitledShape -Document $master.Document -Ns $master.Ns -Title $Title
        if ($null -ne $shape) {
            return [pscustomobject]@{ Shape = $shape; Ns = $master.Ns }
        }
    }

    return $null
}

function Update-PptxGxMasterShapes {
    param(
        [Parameter(Mandatory = $true)][string]$TemplatePath,
        [Parameter(Mandatory = $true)][string]$OutputPath
    )

    $pageShape = Get-PptxGxMasterShape -TemplatePath $TemplatePath -Title 'Page'
    if ($null -eq $pageShape) {
        throw "Zone 'Page' introuvable dans le masque de MAQUETTE_GX-FT-."
    }

    $replacements = New-Object System.Collections.Generic.List[object]
    foreach ($title in @('Titre', 'Redacteur')) {
        $source = Get-PptxGxMasterShape -TemplatePath $TemplatePath -Title $title
        if ($null -eq $source) {
            throw "Zone '$title' introuvable dans le masque de MAQUETTE_GX-FT-."
        }
        $box = Get-PptxDrawingShapeBox -Shape $source.Shape -Ns $source.Ns
        if ($null -eq $box) {
            throw "Zone '$title' sans emplacement dans le masque de MAQUETTE_GX-FT-."
        }
        $toleranceX = [int64]72000
        $toleranceY = [int64]72000
        $toleranceCx = [int64]180000
        if ($title -eq 'Titre') {
            $toleranceX = [int64]360000
            $toleranceY = [int64]108000
            $toleranceCx = [int64]720000
        }
        [void]$replacements.Add([pscustomobject]@{
            Title       = $title
            Source      = $source
            Box         = $box
            ToleranceX  = $toleranceX
            ToleranceY  = $toleranceY
            ToleranceCx = $toleranceCx
        })
    }

    $pageAdded = 0
    $pagePresent = 0
    $replaced = 0
    $zip = [System.IO.Compression.ZipFile]::Open($OutputPath, [System.IO.Compression.ZipArchiveMode]::Update)
    try {
        $destMasters = New-Object System.Collections.Generic.List[string]
        foreach ($entry in $zip.Entries) {
            if ($entry.FullName -match '^ppt/slideMasters/slideMaster\d+\.xml$') {
                [void]$destMasters.Add($entry.FullName)
            }
        }
        if ($destMasters.Count -eq 0) {
            throw 'Masque de diapositive introuvable.'
        }
        foreach ($entryName in $destMasters) {
            $entry = $zip.GetEntry($entryName)
            $reader = New-Object System.IO.StreamReader($entry.Open(), [System.Text.Encoding]::UTF8)
            try { $xml = $reader.ReadToEnd() }
            finally { $reader.Dispose() }
            $dest = Get-PptxDrawingDocument -Xml $xml
            foreach ($item in $replacements) {
                $target = Find-PptxDrawingZoneShape -Document $dest.Document -Ns $dest.Ns -Box $item.Box -ToleranceX $item.ToleranceX -ToleranceY $item.ToleranceY -ToleranceCx $item.ToleranceCx
                if ($null -eq $target) {
                    $mmX = $item.ToleranceX / 36000
                    $mmY = $item.ToleranceY / 36000
                    $mmCx = $item.ToleranceCx / 36000
                    throw "Aucune zone du masque ne correspond à '$($item.Title)' (écart admis : $mmX mm en X, $mmY mm en Y, $mmCx mm en largeur)."
                }
                $targetId = ''
                $targetMark = $target.SelectSingleNode('p:nvSpPr/p:cNvPr', $dest.Ns)
                if ($null -ne $targetMark) {
                    $targetId = $targetMark.GetAttribute('id')
                }
                $importedZone = $dest.Document.ImportNode($item.Source.Shape, $true)
                if (-not [string]::IsNullOrWhiteSpace($targetId)) {
                    Set-PptxDrawingShapeId -Shape $importedZone -Ns $dest.Ns -Id $targetId
                }
                [void]$target.ParentNode.ReplaceChild($importedZone, $target)
                $replaced++
            }
            if ($null -ne (Find-PptxDrawingTitledShape -Document $dest.Document -Ns $dest.Ns -Title 'Page')) {
                $pagePresent++
            }
            else {
                $imported = $dest.Document.ImportNode($pageShape.Shape, $true)
                Set-PptxDrawingShapeId -Shape $imported -Ns $dest.Ns -Id ([string](Get-PptxDrawingNextShapeId -Document $dest.Document -Ns $dest.Ns))
                $tree = $dest.Document.SelectSingleNode('/p:sldMaster/p:cSld/p:spTree', $dest.Ns)
                if ($null -eq $tree) {
                    throw 'Arborescence du masque introuvable.'
                }
                $ext = $null
                foreach ($child in @($tree.ChildNodes)) {
                    if ($child.LocalName -eq 'extLst') { $ext = $child }
                }
                if ($null -ne $ext) {
                    [void]$tree.InsertBefore($imported, $ext)
                }
                else {
                    [void]$tree.AppendChild($imported)
                }
                $pageAdded++
            }
            Write-PptxPackageText -Zip $zip -EntryName $entryName -Xml (ConvertTo-PptxDrawingXmlText $dest.Document)
        }
    }
    finally {
        $zip.Dispose()
    }

    return [pscustomobject]@{ Added = $pageAdded; Present = $pagePresent; Replaced = $replaced }
}

function Invoke-PptxGxMaquetteAdjustments {
    param(
        [Parameter(Mandatory = $true)][string]$TemplatePath,
        [Parameter(Mandatory = $true)][string]$DocumentPath,
        [Parameter(Mandatory = $true)][string]$OutputPath
    )

    if (-not (Test-Path -LiteralPath $TemplatePath -PathType Leaf)) {
        throw "MAQUETTE_GX-FT- introuvable : $TemplatePath"
    }
    if (-not (Test-Path -LiteralPath $DocumentPath -PathType Leaf)) {
        throw "Fichier introuvable : $DocumentPath"
    }

    $sourceFull = [System.IO.Path]::GetFullPath($DocumentPath)
    $outputFull = [System.IO.Path]::GetFullPath($OutputPath)
    if ($sourceFull.Equals($outputFull, [System.StringComparison]::OrdinalIgnoreCase)) {
        throw 'Le fichier de sortie GX doit être différent du fichier source.'
    }

    $templateSlide = Get-PptxDrawingDocument -Xml (Read-PptxPackageText -Path $TemplatePath -EntryName 'ppt/slides/slide1.xml')
    $sourceShape = Find-PptxDrawingTitledShape -Document $templateSlide.Document -Ns $templateSlide.Ns -Title 'Titre_pr'
    $sourceBox = $null
    if ($null -ne $sourceShape) {
        $sourceBox = Get-PptxDrawingShapeBox -Shape $sourceShape -Ns $templateSlide.Ns
    }
    if ($null -eq $sourceShape -or $null -eq $sourceBox) {
        throw "Zone de texte 'Titre_pr' introuvable sur la première page de MAQUETTE_GX-FT-."
    }

    $documentSlide = Get-PptxDrawingDocument -Xml (Read-PptxPackageText -Path $DocumentPath -EntryName 'ppt/slides/slide1.xml')
    $targetShape = Find-PptxDrawingZoneShape -Document $documentSlide.Document -Ns $documentSlide.Ns -Box $sourceBox
    if ($null -eq $targetShape) {
        throw "Aucune zone de texte ne correspond à 'Titre_pr' (écart admis : 5 mm)."
    }
    $targetId = ''
    $targetMark = $targetShape.SelectSingleNode('p:nvSpPr/p:cNvPr', $documentSlide.Ns)
    if ($null -ne $targetMark) {
        $targetId = $targetMark.GetAttribute('id')
    }
    $imported = $documentSlide.Document.ImportNode($sourceShape, $true)
    if (-not [string]::IsNullOrWhiteSpace($targetId)) {
        Set-PptxDrawingShapeId -Shape $imported -Ns $documentSlide.Ns -Id $targetId
    }
    [void]$targetShape.ParentNode.ReplaceChild($imported, $targetShape)
    $slideXml = ConvertTo-PptxDrawingXmlText $documentSlide.Document

    $directory = [System.IO.Path]::GetDirectoryName($outputFull)
    if (-not [string]::IsNullOrWhiteSpace($directory) -and -not (Test-Path -LiteralPath $directory)) {
        New-Item -ItemType Directory -Path $directory -Force | Out-Null
    }
    Copy-Item -LiteralPath $sourceFull -Destination $outputFull -Force
    $zip = [System.IO.Compression.ZipFile]::Open($outputFull, [System.IO.Compression.ZipArchiveMode]::Update)
    try {
        Write-PptxPackageText -Zip $zip -EntryName 'ppt/slides/slide1.xml' -Xml $slideXml
    }
    finally {
        $zip.Dispose()
    }

    $page = Update-PptxGxMasterShapes -TemplatePath $TemplatePath -OutputPath $outputFull
    return [pscustomobject]@{
        Path        = $outputFull
        PageAdded   = $page.Added
        PagePresent = $page.Present
        Replaced    = $page.Replaced
    }
}

function Resolve-PptxGxFtMaquettePath {
    param(
        [Parameter(Mandatory = $true)]
        [string]$RootFolder
    )

    $directPath = Join-Path $RootFolder 'MAQUETTE_GX-FT-.pptx'
    if (Test-Path -LiteralPath $directPath -PathType Leaf) {
        return (Resolve-Path -LiteralPath $directPath).Path
    }

    $match = Get-ChildItem -LiteralPath $RootFolder -Filter '*.pptx' -File |
        Where-Object { $_.Name -ieq 'MAQUETTE_GX-FT-.pptx' } |
        Select-Object -First 1

    if ($null -eq $match) {
        throw "Fichier MAQUETTE_GX-FT-.pptx introuvable dans : $RootFolder"
    }

    return $match.FullName
}

function Resolve-PptxMaquettePath {
    param(
        [Parameter(Mandatory = $true)]
        [string]$RootFolder
    )

    $directPath = Join-Path $RootFolder 'MAQUETTE.pptx'
    if (Test-Path -LiteralPath $directPath -PathType Leaf) {
        return (Resolve-Path -LiteralPath $directPath).Path
    }

    $match = Get-ChildItem -LiteralPath $RootFolder -Filter '*.pptx' -File |
        Where-Object { $_.Name -ieq 'MAQUETTE.pptx' } |
        Select-Object -First 1

    if ($null -eq $match) {
        throw "Fichier MAQUETTE.pptx introuvable dans : $RootFolder"
    }

    return $match.FullName
}

function Get-PptxTargetFilesInSubfolders {
    param(
        [Parameter(Mandatory = $true)]
        [string]$RootFolder,

        [Parameter(Mandatory = $true)]
        [string]$MaquettePath
    )

    $resolvedMaquette = (Resolve-Path -LiteralPath $MaquettePath).Path
    $targets = New-Object System.Collections.Generic.List[string]

    foreach ($subDirectory in @(Get-ChildItem -LiteralPath $RootFolder -Directory)) {
        foreach ($file in @(Get-ChildItem -LiteralPath $subDirectory.FullName -Filter '*.pptx' -File)) {
            if ($file.FullName -ieq $resolvedMaquette) {
                continue
            }

            if ($file.Name -ieq 'MAQUETTE.pptx' -or $file.Name -ieq 'MAQUETTE_GX-FT-.pptx') {
                continue
            }

            [void]$targets.Add($file.FullName)
        }
    }

    return @($targets | Sort-Object)
}

function Invoke-PptxFolderBatchRemaster {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$RootFolder,

        [string]$TemplateMasterName = $script:PptxDefaultTemplateMasterName,
        [string]$TemplateLayoutName = $script:PptxDefaultTemplateLayoutName,

        [switch]$StopOnFirstError,

        [scriptblock]$MessageHandler
    )

    if (-not (Test-Path -LiteralPath $RootFolder -PathType Container)) {
        throw "Dossier introuvable : $RootFolder"
    }

    $resolvedRoot = (Resolve-Path -LiteralPath $RootFolder).Path
    $maquettePath = Resolve-PptxMaquettePath -RootFolder $resolvedRoot
    $gxMaquettePath = ''
    $targetFiles = @(Get-PptxTargetFilesInSubfolders -RootFolder $resolvedRoot -MaquettePath $maquettePath)

    $messages = New-Object System.Collections.Generic.List[string]
    $processedFiles = New-Object System.Collections.Generic.List[string]
    $failedFiles = New-Object System.Collections.Generic.List[string]
    $skippedFiles = New-Object System.Collections.Generic.List[string]

    $writeBatchMessage = {
        param([string]$Text)
        [void]$messages.Add($Text)
        if ($null -ne $MessageHandler) {
            & $MessageHandler $Text
        }
    }

    & $writeBatchMessage "Dossier : $resolvedRoot"
    & $writeBatchMessage "Maquette : $maquettePath"
    & $writeBatchMessage "Fichiers à traiter : $($targetFiles.Count)"

    if ($targetFiles.Count -eq 0) {
        & $writeBatchMessage 'Aucun fichier .pptx trouvé dans les sous-dossiers.'
        return [PSCustomObject]@{
            Success         = $true
            RootFolder      = $resolvedRoot
            MaquettePath    = $maquettePath
            ProcessedCount  = 0
            FailedCount     = 0
            SkippedCount    = 0
            ProcessedFiles  = @()
            FailedFiles     = @()
            SkippedFiles    = @()
            Messages        = $messages.ToArray()
        }
    }

    $fileIndex = 0
    foreach ($targetFile in $targetFiles) {
        $fileIndex++
        $relativePath = $targetFile.Substring($resolvedRoot.Length).TrimStart('\')
        try {
            $slideCount = Get-PptxSlideCount -InputPath $targetFile
            if ($slideCount -lt 1) {
                [void]$skippedFiles.Add($targetFile)
                & $writeBatchMessage "Ignoré (0 slide) : $relativePath"
                continue
            }

            $templatePath = $maquettePath
            $gxAdjust = Test-PptxGxFtFileName -Path $targetFile
            if ($gxAdjust) {
                if ([string]::IsNullOrWhiteSpace($gxMaquettePath)) {
                    $gxMaquettePath = Resolve-PptxGxFtMaquettePath -RootFolder $resolvedRoot
                }
                $templatePath = $gxMaquettePath
                & $writeBatchMessage "[$fileIndex/$($targetFiles.Count)] Maquette GX-FT : $relativePath ($slideCount slide(s))..."
            }
            else {
                & $writeBatchMessage "[$fileIndex/$($targetFiles.Count)] En cours : $relativePath ($slideCount slide(s))..."
            }

            $sources = New-PptxSourcesFromAllSlides -SourcePath $targetFile
            $tempOutput = Join-Path ([System.IO.Path]::GetTempPath()) ("pptx-remaster-" + [Guid]::NewGuid().ToString('N') + '.pptx')

            try {
                $result = Invoke-PptxSlideCompilation -TemplatePath $templatePath -OutputPath $tempOutput `
                    -MasterMetadataPath $targetFile -Sources $sources `
                    -TemplateMasterName $TemplateMasterName -TemplateLayoutName $TemplateLayoutName

                if ($gxAdjust) {
                    $adjustOutput = Join-Path ([System.IO.Path]::GetTempPath()) ("pptx-gx-" + [Guid]::NewGuid().ToString('N') + '.pptx')
                    try {
                        $gxResult = Invoke-PptxGxMaquetteAdjustments -TemplatePath $templatePath -DocumentPath $tempOutput -OutputPath $adjustOutput
                        Remove-Item -LiteralPath $tempOutput -Force
                        $tempOutput = $adjustOutput
                        $pageNote = if ($gxResult.PageAdded -gt 0) { 'Page ajoutée' } else { 'Page déjà présente' }
                        & $writeBatchMessage "Zones GX : Titre_pr, Titre, Redacteur, $pageNote"
                    }
                    finally {
                        if ((Test-Path -LiteralPath $adjustOutput) -and ($adjustOutput -ne $tempOutput)) {
                            Remove-Item -LiteralPath $adjustOutput -Force -ErrorAction SilentlyContinue
                        }
                    }
                }

                Move-Item -LiteralPath $tempOutput -Destination $targetFile -Force
                [void]$processedFiles.Add($targetFile)
                & $writeBatchMessage "OK : $relativePath ($($result.FinalSlideCount) slide(s))"
            }
            finally {
                if (Test-Path -LiteralPath $tempOutput) {
                    Remove-Item -LiteralPath $tempOutput -Force -ErrorAction SilentlyContinue
                }
            }
        }
        catch {
            [void]$failedFiles.Add($targetFile)
            & $writeBatchMessage "ERREUR : $relativePath - $($_.Exception.Message)"
            if ($StopOnFirstError) {
                throw
            }
        }
    }

    return [PSCustomObject]@{
        Success         = ($failedFiles.Count -eq 0)
        RootFolder      = $resolvedRoot
        MaquettePath    = $maquettePath
        ProcessedCount  = $processedFiles.Count
        FailedCount     = $failedFiles.Count
        SkippedCount    = $skippedFiles.Count
        ProcessedFiles  = $processedFiles.ToArray()
        FailedFiles     = $failedFiles.ToArray()
        SkippedFiles    = $skippedFiles.ToArray()
        Messages        = $messages.ToArray()
    }
}

function Invoke-PptxSlideCompilation {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$TemplatePath,

        [Parameter(Mandatory = $true)]
        [string]$OutputPath,

        [Parameter(Mandatory = $true)]
        [ValidateCount(1, 100000)]
        [object[]]$Sources,

        [string]$MasterMetadataPath,

        [string]$TemplateMasterName = $script:PptxDefaultTemplateMasterName,
        [string]$TemplateLayoutName = $script:PptxDefaultTemplateLayoutName,
        [switch]$AllowAnyOutputName
    )

    $messages = New-Object System.Collections.Generic.List[string]

    foreach ($pathProperty in @('Path', 'Page')) {
        foreach ($source in $Sources) {
            if (-not ($source.PSObject.Properties.Name -contains $pathProperty)) {
                throw "Chaque source doit contenir les propriétés Path et Page."
            }
        }
    }

    if (-not (Test-Path -LiteralPath $TemplatePath -PathType Leaf)) {
        throw "Fichier modèle introuvable : $TemplatePath"
    }

    foreach ($source in $Sources) {
        if (-not (Test-Path -LiteralPath $source.Path -PathType Leaf)) {
            throw "Fichier source introuvable : $($source.Path)"
        }
        if ([System.IO.Path]::GetExtension($source.Path).ToLowerInvariant() -ne '.pptx') {
            throw "Le fichier doit avoir l'extension .pptx : $($source.Path)"
        }
        if ($source.Page -lt 1) {
            throw "Le numéro de page doit être au moins 1 pour : $($source.Path)"
        }
    }

    $resolvedTemplate = (Resolve-Path -LiteralPath $TemplatePath).Path
    $resolvedOutput = [System.IO.Path]::GetFullPath($OutputPath)
    $resolvedMetadataPath = if ([string]::IsNullOrWhiteSpace($MasterMetadataPath)) {
        $resolvedOutput
    }
    else {
        [System.IO.Path]::GetFullPath($MasterMetadataPath)
    }
    $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ("pptx-compile-" + [Guid]::NewGuid().ToString('N'))
    $workDirectory = Join-Path $tempRoot 'work'
    New-Item -ItemType Directory -Path $workDirectory -Force | Out-Null

    try {
        [System.IO.Compression.ZipFile]::ExtractToDirectory($resolvedTemplate, $workDirectory)
        $paths = Get-PptxWorkPaths -WorkDirectory $workDirectory

        if (-not (Test-Path -LiteralPath $paths.PresentationPath)) {
            throw 'Structure PPTX invalide : ppt/presentation.xml introuvable.'
        }

        $contentTypesDocument = Get-PptxXmlDocument -Path $paths.ContentTypesPath
        $templateShell = Initialize-PptxTemplateShell -WorkDirectory $workDirectory `
            -MasterName $TemplateMasterName -LayoutName $TemplateLayoutName -ContentTypesDocument $contentTypesDocument

        $messages.Add("Fichier modèle : $resolvedTemplate")
        $messages.Add("Masque conservé : $($templateShell.MasterName)")
        $messages.Add("Disposition appliquée : $($templateShell.LayoutName)")

        Remove-PptxAllSlides -WorkDirectory $workDirectory -ContentTypesDocument $contentTypesDocument

        $copiedPartsMap = @{}
        $slideLinkMap = @{}
        $finalSlideNumbers = New-Object System.Collections.Generic.List[int]
        $slideTitles = New-Object System.Collections.Generic.List[string]
        $sourceExtractByPath = @{}
        $importJobs = New-Object System.Collections.Generic.List[object]
        $nextDestSlideNumber = 0

        for ($sourceIndex = 0; $sourceIndex -lt $Sources.Count; $sourceIndex++) {
            $source = $Sources[$sourceIndex]
            $originalSourcePath = (Resolve-Path -LiteralPath $source.Path).Path
            if (-not $sourceExtractByPath.ContainsKey($originalSourcePath)) {
                $sourceTempRoot = Join-Path $tempRoot ("source-" + $sourceExtractByPath.Count)
                $extractedWorkDirectory = Join-Path $sourceTempRoot 'work'
                New-Item -ItemType Directory -Path $extractedWorkDirectory -Force | Out-Null
                [System.IO.Compression.ZipFile]::ExtractToDirectory($originalSourcePath, $extractedWorkDirectory)
                $sourceExtractByPath[$originalSourcePath] = $extractedWorkDirectory
            }

            $sourceWorkDirectory = [string]$sourceExtractByPath[$originalSourcePath]
            $orderedSlides = @(Get-PptxOrderedSlideFileNumbers -WorkDirectory $sourceWorkDirectory)
            if ([int]$source.Page -gt $orderedSlides.Count) {
                throw "Page $($source.Page) introuvable dans le fichier source ($($orderedSlides.Count) slide(s) disponible(s))."
            }

            $nextDestSlideNumber++
            $sourceSlideFileNumber = $orderedSlides[$source.Page - 1]
            $sourceSlidePath = [System.IO.Path]::GetFullPath((Join-Path $sourceWorkDirectory ("ppt\slides\slide$sourceSlideFileNumber.xml")))
            $destSlidePath = [System.IO.Path]::GetFullPath((Join-Path $workDirectory ("ppt\slides\slide$nextDestSlideNumber.xml")))
            $slideLinkMap[$sourceSlidePath] = $destSlidePath
            [void]$importJobs.Add([PSCustomObject]@{
                SourceWorkDirectory = $sourceWorkDirectory
                Page                = [int]$source.Page
                DestSlideNumber     = $nextDestSlideNumber
                SourceName          = [System.IO.Path]::GetFileName($originalSourcePath)
            })
        }

        foreach ($job in $importJobs) {
            Import-PptxSlideAtIndex -SourceWorkDirectory $job.SourceWorkDirectory -DestWorkDirectory $workDirectory `
                -SourceSlideIndex $job.Page -DestSlideNumber $job.DestSlideNumber `
                -CopiedPartsMap $copiedPartsMap -DestContentTypesDocument $contentTypesDocument `
                -TemplateLayoutPath $templateShell.LayoutPath -SlideLinkMap $slideLinkMap

            [void]$finalSlideNumbers.Add($job.DestSlideNumber)
            $importedTitle = Get-PptxSlideTitle -SlidePath (Join-Path $paths.SlidesDirectory "slide$($job.DestSlideNumber).xml")
            [void]$slideTitles.Add($importedTitle)
            $messages.Add("Page $($job.DestSlideNumber) compilée : page $($job.Page) de $($job.SourceName) -> slide$($job.DestSlideNumber).xml")
        }

        $slidesInCompilationOrder = @($finalSlideNumbers.ToArray())
        ConvertTo-PptxSequentialSlideNumbers -WorkDirectory $workDirectory `
            -SlideNumbersInOrder $slidesInCompilationOrder -ContentTypesDocument $contentTypesDocument

        $finalSlideCount = $slidesInCompilationOrder.Count
        $orderedFinalSlides = 1..$finalSlideCount

        Sync-PptxSlideMasterManifest -MasterPath $templateShell.MasterPath

        $outputMetadata = Get-PptxOutputFileNameMetadata -OutputPath $resolvedMetadataPath -AllowAnyName:$AllowAnyOutputName
        if ($outputMetadata.ApplyToMaster) {
            $updatedMasterFields = @(Set-PptxMasterShapeTextByTitle -MasterPath $templateShell.MasterPath -TextsByTitle @{
                titre   = $outputMetadata.Titre
                section = $outputMetadata.Section
            })
            if (@($updatedMasterFields).Count -gt 0) {
                $messages.Add("Masque mis à jour : titre = '$($outputMetadata.Titre)', section = '$($outputMetadata.Section)'")
            }
        }

        $presentationDocument = Get-PptxXmlDocument -Path $paths.PresentationPath
        $presentationRelsDocument = Get-PptxXmlDocument -Path $paths.PresentationRelsPath
        Set-PptxPresentationSlideReferences -PresentationRelsDocument $presentationRelsDocument -SlideNumbersInOrder $orderedFinalSlides
        Sync-PptxPresentationManifest -PresentationDocument $presentationDocument `
            -PresentationRelsDocument $presentationRelsDocument -FinalSlideCount $finalSlideCount

        Set-PptxAppPropertiesCompiled -AppPropertiesPath (Join-Path $workDirectory 'docProps\app.xml') `
            -FinalSlideCount $finalSlideCount -SlideTitles $slideTitles.ToArray()

        Save-PptxXmlDocument -Document $contentTypesDocument -Path $paths.ContentTypesPath
        Save-PptxXmlDocument -Document $presentationDocument -Path $paths.PresentationPath
        Save-PptxXmlDocument -Document $presentationRelsDocument -Path $paths.PresentationRelsPath
        $messages.Add('Manifeste presentation.xml / relations synchronisé.')
        $messages.Add('Propriétés docProps/app.xml mises à jour.')

        $outputDirectory = Split-Path -Parent $resolvedOutput
        if (-not [string]::IsNullOrWhiteSpace($outputDirectory) -and -not (Test-Path -LiteralPath $outputDirectory)) {
            New-Item -ItemType Directory -Path $outputDirectory -Force | Out-Null
        }

        if (Test-Path -LiteralPath $resolvedOutput) {
            Remove-Item -LiteralPath $resolvedOutput -Force
        }

        Compress-PptxWorkDirectory -WorkDirectory $workDirectory -OutputPath $resolvedOutput

        $messages.Add("Fichier écrit : $resolvedOutput")
        $messages.Add("Total slides : $finalSlideCount")

        return [PSCustomObject]@{
            Success          = $true
            TemplatePath     = $resolvedTemplate
            OutputPath       = $resolvedOutput
            FinalSlideCount  = $finalSlideCount
            Messages         = $messages.ToArray()
        }
    }
    finally {
        if (Test-Path -LiteralPath $tempRoot) {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force -ErrorAction SilentlyContinue
        }
    }
}

function Copy-PptxNotesSlideForDuplicate {
    param(
        [string]$SourceSlideRelsPath,
        [string]$TargetSlideRelsPath,
        [string]$NotesDirectory,
        [string]$NotesRelsDirectory,
        [System.Xml.XmlDocument]$ContentTypesDocument
    )

    if (-not (Test-Path -LiteralPath $SourceSlideRelsPath)) {
        return
    }

    $sourceRels = Get-PptxXmlDocument -Path $SourceSlideRelsPath
    $notesRelationship = $sourceRels.SelectSingleNode("//*[local-name()='Relationship'][@Type='$script:PptxNotesSlideRelationshipType']")
    if ($null -eq $notesRelationship) {
        Copy-Item -LiteralPath $SourceSlideRelsPath -Destination $TargetSlideRelsPath -Force
        return
    }

    $targetPath = $notesRelationship.GetAttribute('Target')
    if ([string]::IsNullOrWhiteSpace($targetPath)) {
        Copy-Item -LiteralPath $SourceSlideRelsPath -Destination $TargetSlideRelsPath -Force
        return
    }

    $normalizedTarget = $targetPath -replace '/', '\'
    if ($normalizedTarget -like '..*') {
        $sourceNotesPath = [System.IO.Path]::GetFullPath((Join-Path (Split-Path -Parent $SourceSlideRelsPath) $normalizedTarget))
    }
    else {
        $sourceNotesPath = Join-Path (Split-Path -Parent (Split-Path -Parent $SourceSlideRelsPath)) ($normalizedTarget -replace '^\\', '')
    }

    if (-not (Test-Path -LiteralPath $sourceNotesPath)) {
        Copy-Item -LiteralPath $SourceSlideRelsPath -Destination $TargetSlideRelsPath -Force
        return
    }

    if (-not (Test-Path -LiteralPath $NotesDirectory)) {
        New-Item -ItemType Directory -Path $NotesDirectory -Force | Out-Null
    }

    if (-not (Test-Path -LiteralPath $NotesRelsDirectory)) {
        New-Item -ItemType Directory -Path $NotesRelsDirectory -Force | Out-Null
    }

    $existingNotes = @(Get-PptxNumberedFiles -Directory $NotesDirectory -Prefix 'notesSlide' -Extension '.xml')
    $nextNotesNumber = if ($existingNotes.Count -gt 0) { ($existingNotes | Select-Object -ExpandProperty Number | Measure-Object -Maximum).Maximum + 1 } else { 1 }

    $newNotesName = "notesSlide$nextNotesNumber.xml"
    $newNotesPath = Join-Path $NotesDirectory $newNotesName
    Copy-Item -LiteralPath $sourceNotesPath -Destination $newNotesPath -Force

    $sourceNotesRelsPath = Join-Path $NotesRelsDirectory ($([System.IO.Path]::GetFileNameWithoutExtension($sourceNotesPath)) + '.xml.rels')
    $targetNotesRelsPath = Join-Path $NotesRelsDirectory "notesSlide$nextNotesNumber.xml.rels"
    if (Test-Path -LiteralPath $sourceNotesRelsPath) {
        Copy-Item -LiteralPath $sourceNotesRelsPath -Destination $targetNotesRelsPath -Force
    }

    Add-PptxContentTypeOverride -ContentTypesDocument $ContentTypesDocument `
        -PartName "/ppt/notesSlides/$newNotesName" -ContentType $script:PptxNotesSlideContentType

    $targetRels = Get-PptxXmlDocument -Path $SourceSlideRelsPath
    $targetNotesRelationship = $targetRels.SelectSingleNode("//*[local-name()='Relationship'][@Type='$script:PptxNotesSlideRelationshipType']")
    if ($null -ne $targetNotesRelationship) {
        [void]$targetNotesRelationship.SetAttribute('Target', "../notesSlides/$newNotesName")
    }

    Save-PptxXmlDocument -Document $targetRels -Path $TargetSlideRelsPath
}

function Invoke-PptxSlideDuplication {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$InputPath,

        [Parameter(Mandatory = $true)]
        [string]$OutputPath,

        [Parameter(Mandatory = $true)]
        [ValidateRange(1, 100000)]
        [int]$AdditionalSlides
    )

    $messages = New-Object System.Collections.Generic.List[string]

    if (-not (Test-Path -LiteralPath $InputPath -PathType Leaf)) {
        throw "Fichier introuvable : $InputPath"
    }

    if ([System.IO.Path]::GetExtension($InputPath).ToLowerInvariant() -ne '.pptx') {
        throw 'Le fichier source doit avoir l''extension .pptx'
    }

    $resolvedInput = (Resolve-Path -LiteralPath $InputPath).Path
    $resolvedOutput = [System.IO.Path]::GetFullPath($OutputPath)

    if ($AdditionalSlides -lt 1) {
        throw 'Le nombre de pages à ajouter doit être au moins 1.'
    }

    $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ("pptx-dup-" + [Guid]::NewGuid().ToString('N'))
    $workDirectory = Join-Path $tempRoot 'work'
    New-Item -ItemType Directory -Path $workDirectory -Force | Out-Null

    try {
        [System.IO.Compression.ZipFile]::ExtractToDirectory($resolvedInput, $workDirectory)
        $paths = Get-PptxWorkPaths -WorkDirectory $workDirectory

        if (-not (Test-Path -LiteralPath $paths.PresentationPath)) {
            throw 'Structure PPTX invalide : ppt/presentation.xml introuvable.'
        }

        $slides = @(Get-PptxNumberedFiles -Directory $paths.SlidesDirectory -Prefix 'slide' -Extension '.xml')
        if ($slides.Count -eq 0) {
            throw 'Aucune slide trouvée dans le fichier PPTX.'
        }

        $lastSlide = $slides[-1]
        $lastSlideNumber = $lastSlide.Number
        $initialSlideCount = $slides.Count

        $contentTypesDocument = Get-PptxXmlDocument -Path $paths.ContentTypesPath
        $presentationDocument = Get-PptxXmlDocument -Path $paths.PresentationPath
        $presentationRelsDocument = Get-PptxXmlDocument -Path $paths.PresentationRelsPath

        if (-not (Test-Path -LiteralPath $paths.SlideRelsDirectory)) {
            New-Item -ItemType Directory -Path $paths.SlideRelsDirectory -Force | Out-Null
        }

        $messages.Add("Slides initiales : $initialSlideCount (dernière : slide$lastSlideNumber.xml)")
        $messages.Add("Duplication de slide$lastSlideNumber.xml : $AdditionalSlides fois")

        for ($i = 1; $i -le $AdditionalSlides; $i++) {
            $newSlideNumber = $lastSlideNumber + $i
            $newSlideName = "slide$newSlideNumber.xml"
            $newSlidePath = Join-Path $paths.SlidesDirectory $newSlideName
            $newSlideRelsPath = Join-Path $paths.SlideRelsDirectory "$newSlideName.rels"
            $sourceSlideRelsPath = Join-Path $paths.SlideRelsDirectory ("slide$lastSlideNumber.xml.rels")

            Copy-Item -LiteralPath $lastSlide.Path -Destination $newSlidePath -Force
            Reset-PptxSlideCreationIds -SlidePath $newSlidePath
            Copy-PptxNotesSlideForDuplicate -SourceSlideRelsPath $sourceSlideRelsPath `
                -TargetSlideRelsPath $newSlideRelsPath -NotesDirectory $paths.NotesDirectory `
                -NotesRelsDirectory $paths.NotesRelsDirectory -ContentTypesDocument $contentTypesDocument

            Add-PptxContentTypeOverride -ContentTypesDocument $contentTypesDocument `
                -PartName "/ppt/slides/$newSlideName" -ContentType $script:PptxSlideContentType

            $relationship = $PresentationRelsDocument.CreateElement('Relationship', $script:PptxRelationshipNamespace)
            [void]$relationship.SetAttribute('Id', "tmpSlide$newSlideNumber")
            [void]$relationship.SetAttribute('Type', $script:PptxSlideRelationshipType)
            [void]$relationship.SetAttribute('Target', "slides/$newSlideName")
            [void]$presentationRelsDocument.DocumentElement.AppendChild($relationship)
        }

        $finalSlideCount = $initialSlideCount + $AdditionalSlides
        Sync-PptxPresentationManifest -PresentationDocument $presentationDocument `
            -PresentationRelsDocument $presentationRelsDocument -FinalSlideCount $finalSlideCount

        $duplicatedTitle = Get-PptxSlideTitle -SlidePath $lastSlide.Path
        Update-PptxAppProperties -AppPropertiesPath (Join-Path $workDirectory 'docProps\app.xml') `
            -FinalSlideCount $finalSlideCount -AdditionalSlides $AdditionalSlides -DuplicatedSlideTitle $duplicatedTitle

        Save-PptxXmlDocument -Document $contentTypesDocument -Path $paths.ContentTypesPath
        Save-PptxXmlDocument -Document $presentationDocument -Path $paths.PresentationPath
        Save-PptxXmlDocument -Document $presentationRelsDocument -Path $paths.PresentationRelsPath
        $messages.Add('Manifeste presentation.xml / relations synchronisé.')
        $messages.Add('Propriétés docProps/app.xml mises à jour.')

        $outputDirectory = Split-Path -Parent $resolvedOutput
        if (-not [string]::IsNullOrWhiteSpace($outputDirectory) -and -not (Test-Path -LiteralPath $outputDirectory)) {
            New-Item -ItemType Directory -Path $outputDirectory -Force | Out-Null
        }

        if (Test-Path -LiteralPath $resolvedOutput) {
            Remove-Item -LiteralPath $resolvedOutput -Force
        }

        Compress-PptxWorkDirectory -WorkDirectory $workDirectory -OutputPath $resolvedOutput

        $messages.Add("Fichier écrit : $resolvedOutput")
        $messages.Add("Total slides : $finalSlideCount")

        return [PSCustomObject]@{
            Success            = $true
            InputPath          = $resolvedInput
            OutputPath         = $resolvedOutput
            InitialSlideCount  = $initialSlideCount
            AddedSlides        = $AdditionalSlides
            FinalSlideCount    = $finalSlideCount
            Messages           = $messages.ToArray()
        }
    }
    finally {
        if (Test-Path -LiteralPath $tempRoot) {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force -ErrorAction SilentlyContinue
        }
    }
}

function New-SamplePptxFile {
    param(
        [Parameter(Mandatory = $true)]
        [string]$OutputPath,

        [ValidateRange(1, 20)]
        [int]$SlideCount = 1,

        [string]$MasterName = 'Masque_mdl',
        [string]$LayoutName = 'Disposition_mdl'
    )

    $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ("pptx-sample-" + [Guid]::NewGuid().ToString('N'))
    $workDirectory = Join-Path $tempRoot 'work'
    New-Item -ItemType Directory -Path (Join-Path $workDirectory '_rels') -Force | Out-Null
    New-Item -ItemType Directory -Path (Join-Path $workDirectory 'ppt\_rels') -Force | Out-Null
    New-Item -ItemType Directory -Path (Join-Path $workDirectory 'ppt\slides\_rels') -Force | Out-Null
    New-Item -ItemType Directory -Path (Join-Path $workDirectory 'ppt\slideLayouts\_rels') -Force | Out-Null
    New-Item -ItemType Directory -Path (Join-Path $workDirectory 'ppt\slideMasters\_rels') -Force | Out-Null
    New-Item -ItemType Directory -Path (Join-Path $workDirectory 'ppt\theme') -Force | Out-Null
    New-Item -ItemType Directory -Path (Join-Path $workDirectory 'docProps') -Force | Out-Null

    $contentTypes = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
  <Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>
  <Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>
  <Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>
  <Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
  <Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>
</Types>
'@

    $rootRels = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>
</Relationships>
'@

    $presentationRels = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>
</Relationships>
'@

    $slideMaster = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld>
'@
    $slideMaster += @'
  <p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>
  <p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst>
</p:sldMaster>
'@

    $slideMasterRels = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>
</Relationships>
'@

    $slideLayout = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" type="title" preserve="1">
  <p:cSld name="$LayoutName"><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld>
"@
    $slideLayout += @'
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:sldLayout>
'@

    $slideLayoutRels = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>
</Relationships>
'@

    $theme = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="$MasterName">
"@
    $theme += @'
  <a:themeElements><a:clrScheme name="Office"><a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1><a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1><a:dk2><a:srgbClr val="44546A"/></a:dk2><a:lt2><a:srgbClr val="E7E6E6"/></a:lt2><a:accent1><a:srgbClr val="4472C4"/></a:accent1><a:accent2><a:srgbClr val="ED7D31"/></a:accent2><a:accent3><a:srgbClr val="A5A5A5"/></a:accent3><a:accent4><a:srgbClr val="FFC000"/></a:accent4><a:accent5><a:srgbClr val="5B9BD5"/></a:accent5><a:accent6><a:srgbClr val="70AD47"/></a:accent6><a:hlink><a:srgbClr val="0563C1"/></a:hlink><a:folHlink><a:srgbClr val="954F72"/></a:folHlink></a:clrScheme><a:fontScheme name="Office"/><a:fmtScheme name="Office"/></a:themeElements>
</a:theme>
'@

    $core = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
  <dc:title>Sample</dc:title>
</cp:coreProperties>
'@

    $app = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">
  <Application>Pptx Slide Duplicator</Application>
  <Slides>1</Slides>
</Properties>
'@

    Set-Content -LiteralPath (Join-Path $workDirectory '[Content_Types].xml') -Value $contentTypes -Encoding UTF8
    Set-Content -LiteralPath (Join-Path $workDirectory '_rels\.rels') -Value $rootRels -Encoding UTF8
    Set-Content -LiteralPath (Join-Path $workDirectory 'ppt\presentation.xml') -Value '<presentation/>' -Encoding UTF8
    Set-Content -LiteralPath (Join-Path $workDirectory 'ppt\_rels\presentation.xml.rels') -Value $presentationRels -Encoding UTF8
    Set-Content -LiteralPath (Join-Path $workDirectory 'ppt\slideMasters\slideMaster1.xml') -Value $slideMaster -Encoding UTF8
    Set-Content -LiteralPath (Join-Path $workDirectory 'ppt\slideMasters\_rels\slideMaster1.xml.rels') -Value $slideMasterRels -Encoding UTF8
    Set-Content -LiteralPath (Join-Path $workDirectory 'ppt\slideLayouts\slideLayout1.xml') -Value $slideLayout -Encoding UTF8
    Set-Content -LiteralPath (Join-Path $workDirectory 'ppt\slideLayouts\_rels\slideLayout1.xml.rels') -Value $slideLayoutRels -Encoding UTF8
    Set-Content -LiteralPath (Join-Path $workDirectory 'ppt\theme\theme1.xml') -Value $theme -Encoding UTF8
    Set-Content -LiteralPath (Join-Path $workDirectory 'docProps\core.xml') -Value $core -Encoding UTF8
    Set-Content -LiteralPath (Join-Path $workDirectory 'docProps\app.xml') -Value $app -Encoding UTF8

    $presentationXml = New-Object System.Text.StringBuilder
    [void]$presentationXml.Append('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>')
    [void]$presentationXml.Append('<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">')
    [void]$presentationXml.Append('<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst><p:sldIdLst>')

    $presentationRelsBuilder = New-Object System.Text.StringBuilder
    [void]$presentationRelsBuilder.Append('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>')
    [void]$presentationRelsBuilder.Append('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">')
    [void]$presentationRelsBuilder.Append('<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>')

    $contentTypesBuilder = New-Object System.Text.StringBuilder
    [void]$contentTypesBuilder.Append($contentTypes.Replace('</Types>', ''))

    for ($i = 1; $i -le $SlideCount; $i++) {
        $slideXml = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:sld>
"@
        $slideRels = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
</Relationships>
'@
        Set-Content -LiteralPath (Join-Path $workDirectory "ppt\slides\slide$i.xml") -Value $slideXml -Encoding UTF8
        Set-Content -LiteralPath (Join-Path $workDirectory "ppt\slides\_rels\slide$i.xml.rels") -Value $slideRels -Encoding UTF8
        [void]$contentTypesBuilder.Append("<Override PartName=`"/ppt/slides/slide$i.xml`" ContentType=`"application/vnd.openxmlformats-officedocument.presentationml.slide+xml`"/>")

        $relationshipId = "rId$($i + 1)"
        $slideId = 255 + $i
        [void]$presentationXml.Append("<p:sldId id=`"$slideId`" r:id=`"$relationshipId`"/>")
        [void]$presentationRelsBuilder.Append("<Relationship Id=`"$relationshipId`" Type=`"http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide`" Target=`"slides/slide$i.xml`"/>")
    }

    [void]$presentationXml.Append('</p:sldIdLst></p:presentation>')
    [void]$presentationRelsBuilder.Append('</Relationships>')
    [void]$contentTypesBuilder.Append('</Types>')

    Set-Content -LiteralPath (Join-Path $workDirectory 'ppt\presentation.xml') -Value $presentationXml.ToString() -Encoding UTF8
    Set-Content -LiteralPath (Join-Path $workDirectory 'ppt\_rels\presentation.xml.rels') -Value $presentationRelsBuilder.ToString() -Encoding UTF8
    Set-Content -LiteralPath (Join-Path $workDirectory '[Content_Types].xml') -Value $contentTypesBuilder.ToString() -Encoding UTF8

    if (Test-Path -LiteralPath $OutputPath) {
        Remove-Item -LiteralPath $OutputPath -Force
    }

    Compress-PptxWorkDirectory -WorkDirectory $workDirectory -OutputPath $OutputPath
    Remove-Item -LiteralPath $tempRoot -Recurse -Force
}
