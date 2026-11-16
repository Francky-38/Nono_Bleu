#Requires -Version 5.1

Set-StrictMode -Version Latest

$script:PreCompoReferencePattern = '[THRS]?\d{5,10}'
$script:PreCompoExportTypeColumnIndex = 3   # colonne 4 : S/HS
$script:PreCompoExportRefColumnIndex = 11   # colonne 12 : reference piece
$script:PreCompoLibDirectory = $PSScriptRoot

function Get-PreCompoProjectsRoot {
    $starts = New-Object System.Collections.Generic.List[string]
    if (-not [string]::IsNullOrWhiteSpace($script:PreCompoLibDirectory)) {
        [void]$starts.Add($script:PreCompoLibDirectory)
    }
    if (-not [string]::IsNullOrWhiteSpace($PSScriptRoot)) {
        [void]$starts.Add($PSScriptRoot)
    }
    foreach ($start in $starts) {
        $dir = $start
        while (-not [string]::IsNullOrWhiteSpace($dir)) {
            if (Test-Path -LiteralPath (Join-Path $dir '_DATA') -PathType Container) {
                return $dir
            }
            $parent = [System.IO.Path]::GetDirectoryName($dir)
            if ([string]::IsNullOrWhiteSpace($parent) -or $parent -eq $dir) {
                break
            }
            $dir = $parent
        }
    }
    throw 'Racine Nono_bleu introuvable (dossier _DATA).'
}

function Get-PreCompoPostesJsonPath {
    return (Join-Path (Get-PreCompoProjectsRoot) '_DATA\postes.json')
}

function Import-PreCompoPostes {
    param([string]$JsonPath = '')

    if ([string]::IsNullOrWhiteSpace($JsonPath)) {
        $JsonPath = Get-PreCompoPostesJsonPath
    }
    if (-not (Test-Path -LiteralPath $JsonPath -PathType Leaf)) {
        throw "Fichier postes.json introuvable : $JsonPath"
    }

    $raw = Get-Content -LiteralPath $JsonPath -Raw -Encoding UTF8
    $data = $raw | ConvertFrom-Json
    if ($null -eq $data -or $null -eq $data.Postes) {
        return @()
    }
    $normalized = New-Object System.Collections.Generic.List[object]
    foreach ($poste in @($data.Postes)) {
        $sections = @()
        if ($null -ne $poste.Sections) {
            $sections = @($poste.Sections | ForEach-Object { [string]$_ } | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
        }
        $dossier = ''
        $ligne = ''
        $path = ''
        $name = ''
        if ($null -ne $poste.PSObject.Properties['Dossier'] -and $null -ne $poste.Dossier) {
            $dossier = [string]$poste.Dossier
        }
        if ($null -ne $poste.PSObject.Properties['Ligne'] -and $null -ne $poste.Ligne) {
            $ligne = [string]$poste.Ligne
        }
        if ($null -ne $poste.PSObject.Properties['Path'] -and $null -ne $poste.Path) {
            $path = [string]$poste.Path
        }
        if ($null -ne $poste.PSObject.Properties['Poste'] -and $null -ne $poste.Poste) {
            $name = [string]$poste.Poste
        }
        $label = $name
        if ([string]::IsNullOrWhiteSpace($label)) {
            $label = $dossier
        }
        if (-not [string]::IsNullOrWhiteSpace($ligne)) {
            $label = $ligne + ' - ' + $label
        }
        [void]$normalized.Add([PSCustomObject]@{
            Ligne    = $ligne
            Poste    = $name
            Sections = @($sections)
            Dossier  = $dossier
            Path     = $path
            Label    = $label
        })
    }
    $seen = @{}
    foreach ($item in $normalized) {
        $label = [string]$item.Label
        if ($seen.ContainsKey($label)) {
            $label = [string]$item.Label + ' - ' + [string]$item.Dossier
        }
        $n = 2
        while ($seen.ContainsKey($label)) {
            $label = [string]$item.Label + ' (' + $n + ')'
            $n++
        }
        $seen[$label] = $true
        $item.Label = $label
    }
    return @($normalized.ToArray())
}

function Get-PreCompoPosteByName {
    param(
        [string]$PosteName,
        [object[]]$Postes
    )

    if ([string]::IsNullOrWhiteSpace($PosteName)) {
        return $null
    }
    foreach ($poste in @($Postes)) {
        if ([string]$poste.Label -eq $PosteName -or [string]$poste.Path -eq $PosteName -or [string]$poste.Poste -eq $PosteName) {
            return $poste
        }
    }
    return $null
}

function Resolve-PreCompoZipPath {
    param([string]$Path)

    if ([string]::IsNullOrWhiteSpace($Path)) {
        return ''
    }
    if ([System.IO.Path]::GetExtension($Path) -ieq '.zip') {
        return $Path
    }
    return ($Path + '.zip')
}

function Get-PreCompoSafeFolderName {
    param([string]$Name)

    if ([string]::IsNullOrWhiteSpace($Name)) {
        return ''
    }
    $invalid = @([System.IO.Path]::GetInvalidFileNameChars())
    $sb = New-Object System.Text.StringBuilder
    foreach ($ch in $Name.ToCharArray()) {
        if ($invalid -contains $ch) {
            continue
        }
        [void]$sb.Append($ch)
    }
    return $sb.ToString().Trim()
}

function Get-PreCompoPosteCriterion {
    param(
        [Parameter(Mandatory = $true)]
        [object]$Poste,

        [string]$ParentFolder = ''
    )

    $raw = [string]$Poste.Poste
    $kind = 'Text'
    $number = 0
    $extra = ''

    if ($raw -match '(?i)PASSERELLE') {
        $kind = 'Passerelle'
    }
    elseif ($raw -match '(?i)(?:^|_)P(\d+)$') {
        $kind = 'Poste'
        $number = [int]$Matches[1]
    }
    elseif (-not [string]::IsNullOrWhiteSpace([string]$Poste.Dossier)) {
        if ([string]$Poste.Dossier -match '(?i)Poste\s*(\d+)') {
            $kind = 'Poste'
            $number = [int]$Matches[1]
            $raw = [string]$Poste.Dossier
        }
        elseif ([string]$Poste.Dossier -match '(?i)Passerelle') {
            $kind = 'Passerelle'
            $raw = [string]$Poste.Dossier
        }
    }

    if (-not [string]::IsNullOrWhiteSpace($ParentFolder)) {
        $parentCrit = Get-PreCompoFolderCriterion -OutputFolder $ParentFolder
        $samePoste = ($parentCrit.Kind -eq 'Poste' -and $kind -eq 'Poste' -and [int]$parentCrit.Number -eq $number)
        $samePass = ($parentCrit.Kind -eq 'Passerelle' -and $kind -eq 'Passerelle')
        if ($samePoste -or $samePass) {
            $extra = [string]$parentCrit.Extra
        }
    }

    return [PSCustomObject]@{
        Kind   = $kind
        Number = $number
        Extra  = $extra
        Raw    = $raw
    }
}

function Get-PreCompoFolderCriterion {
    param(
        [Parameter(Mandatory = $true)]
        [string]$OutputFolder
    )

    $raw = [System.IO.Path]::GetFileName($OutputFolder.TrimEnd('\', '/'))
    if ([string]::IsNullOrWhiteSpace($raw)) {
        throw 'Nom de dossier de sortie vide.'
    }

    $name = $raw -replace '^_+'
    if ($name -match '^P(\d+)(?:\s+(.+))?$') {
        $extra = ''
        if ($Matches.Count -ge 3 -and -not [string]::IsNullOrWhiteSpace([string]$Matches[2])) {
            $extra = ([string]$Matches[2]).Trim()
        }
        return [PSCustomObject]@{
            Kind   = 'Poste'
            Number = [int]$Matches[1]
            Extra  = $extra
            Raw    = $raw
        }
    }

    if ($name -match '^PASSERELLE(?:\s+(.+))?$') {
        $extra = ''
        if ($Matches.Count -ge 2 -and -not [string]::IsNullOrWhiteSpace([string]$Matches[1])) {
            $extra = ([string]$Matches[1]).Trim()
        }
        return [PSCustomObject]@{
            Kind   = 'Passerelle'
            Number = 0
            Extra  = $extra
            Raw    = $raw
        }
    }

    return [PSCustomObject]@{
        Kind   = 'Text'
        Number = 0
        Extra  = $name
        Raw    = $raw
    }
}

function Test-PreCompoEntryMatchesCriterion {
    param(
        [Parameter(Mandatory = $true)]
        [object]$Entry,
        [Parameter(Mandatory = $true)]
        [object]$Criterion
    )

    $sop = [string]$Entry.SOP
    $sopBase = [System.IO.Path]::GetFileNameWithoutExtension($sop)
    $sopNorm = $sopBase -replace '^_+'
    $poste = [string]$Entry.Poste

    switch ([string]$Criterion.Kind) {
        'Poste' {
            $number = [int]$Criterion.Number
            $sopOk = $sopNorm -match ('^P' + $number + '\b')
            $posteOk = $poste -match ('Poste\s*' + $number + '\b')
            if (-not $sopOk -and -not $posteOk) {
                return $false
            }
        }
        'Passerelle' {
            if ($sopNorm -notmatch '^PASSERELLE') {
                return $false
            }
        }
        default {
            if ($sopNorm -notlike ('*' + $Criterion.Extra + '*') -and $poste -notlike ('*' + $Criterion.Extra + '*')) {
                return $false
            }
        }
    }

    if (-not [string]::IsNullOrWhiteSpace($Criterion.Extra) -and [string]$Criterion.Kind -ne 'Text') {
        if ($sopNorm -notlike ('*' + $Criterion.Extra + '*')) {
            return $false
        }
    }

    return $true
}

function ConvertTo-PreCompoReferenceSet {
    param([string[]]$Values)

    $set = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)
    foreach ($value in @($Values)) {
        if ([string]::IsNullOrWhiteSpace($value)) {
            continue
        }
        [void]$set.Add($value.Trim())
    }
    return , $set
}

function Import-PreCompoXlsxCore {
    if (Get-Command -Name Import-XlsxWorkbookToMemory -ErrorAction SilentlyContinue) {
        return
    }
    $root = Get-PreCompoProjectsRoot
    $prep = Get-ChildItem -LiteralPath $root -Directory | Where-Object { $_.Name -like 'Pr*paration_export' } | Select-Object -First 1
    if ($null -eq $prep) {
        throw 'Dossier Preparation_export introuvable.'
    }
    $core = Join-Path $prep.FullName 'cleaner_export\lib\CsvDedupCore.ps1'
    if (-not (Test-Path -LiteralPath $core -PathType Leaf)) {
        throw "CsvDedupCore introuvable : $core"
    }
    . $core
}

function Test-PreCompoExportIsHs {
    param([string]$Value)
    if ([string]::IsNullOrWhiteSpace($Value)) {
        return $false
    }
    return ($Value.Trim() -match '^(?i)(HS|H|HORS[\s\-]?S[EÉ]RIE)$')
}

function Test-PreCompoExportIsSerie {
    param([string]$Value)
    if ([string]::IsNullOrWhiteSpace($Value)) {
        return $false
    }
    return ($Value.Trim() -match '^(?i)(S|SERIE|S[EÉ]RIE)$')
}

function Get-PreCompoExportFileName {
    param([string]$Value)

    if ([string]::IsNullOrWhiteSpace($Value)) {
        return ''
    }
    $text = $Value.Trim()
    if ($text -match '(?i)(?:LIEN_HYPERTEXTE|HYPERLINK)\s*\(\s*"([^"]+)"') {
        return [System.IO.Path]::GetFileName($Matches[1])
    }
    return [System.IO.Path]::GetFileName($text)
}

function Import-PreCompoExport {
    param(
        [Parameter(Mandatory = $true)]
        [string]$ExportPath,

        [string[]]$SectionFilter = @()
    )

    if (-not (Test-Path -LiteralPath $ExportPath -PathType Leaf)) {
        throw "Export introuvable : $ExportPath"
    }

    $extension = [System.IO.Path]::GetExtension($ExportPath).ToLowerInvariant()
    if ($extension -notin @('.xlsx', '.xlsm')) {
        throw "Export : format non supporté ($extension). Utilisez un fichier .xlsx."
    }

    Import-PreCompoXlsxCore
    $allRows = @(Import-XlsxWorkbookToMemory -Path $ExportPath -ExpectedColumnCount 21)
    if ($allRows.Count -eq 0) {
        throw "Export vide : $ExportPath"
    }

    $header = @($allRows[0])
    $refColumnIndexes = New-Object System.Collections.Generic.List[int]
    $sopColumnIndexes = New-Object System.Collections.Generic.List[int]
    $sectionColumn = 19
    $typeColumn = $script:PreCompoExportTypeColumnIndex
    $hasNamedHeader = $false
    for ($i = 0; $i -lt $header.Count; $i++) {
        $name = ([string]$header[$i]).Trim()
        if ($name -match '^(?i)(reference|references|ref|valeur)$') {
            [void]$refColumnIndexes.Add($i)
            $hasNamedHeader = $true
        }
        elseif ($name -match '^(?i)(sop|fichier)$') {
            [void]$sopColumnIndexes.Add($i)
            $hasNamedHeader = $true
        }
        elseif ($name -match '^(?i)(secpos|section|sect|secteur)$') {
            $sectionColumn = $i
            $hasNamedHeader = $true
        }
        elseif ($name -match '^(?i)(s\s*/\s*hs|s-hs|shs|type)$') {
            $typeColumn = $i
            $hasNamedHeader = $true
        }
    }
    if ($refColumnIndexes.Count -eq 0) {
        [void]$refColumnIndexes.Add($script:PreCompoExportRefColumnIndex)
    }
    if ($sopColumnIndexes.Count -eq 0) {
        [void]$sopColumnIndexes.Add(20)
    }

    $hasHeader = $hasNamedHeader
    if (-not $hasHeader -and $header.Count -gt 0) {
        $first = ([string]$header[0]).Trim()
        $hasHeader = ($first -notmatch '^\d')
    }
    $start = if ($hasHeader) { 1 } else { 0 }

    $sectionSet = ConvertTo-PreCompoReferenceSet -Values @($SectionFilter)
    $references = New-Object System.Collections.Generic.List[string]
    $retained = New-Object System.Collections.Generic.List[string]
    $sops = New-Object System.Collections.Generic.List[string]
    $totalRows = 0
    $keptRows = 0
    $serieSkipped = 0

    for ($n = $start; $n -lt $allRows.Count; $n++) {
        $cells = @($allRows[$n])
        $blank = $true
        foreach ($cell in $cells) {
            if (-not [string]::IsNullOrWhiteSpace([string]$cell)) {
                $blank = $false
                break
            }
        }
        if ($blank) {
            continue
        }
        $totalRows++

        $keep = $true
        if ($sectionSet.Count -gt 0) {
            $secValue = ''
            if ($sectionColumn -lt $cells.Count -and $null -ne $cells[$sectionColumn]) {
                $secValue = ([string]$cells[$sectionColumn]).Trim()
            }
            $keep = $sectionSet.Contains($secValue)
        }
        if (-not $keep) {
            continue
        }

        $typeValue = ''
        if ($typeColumn -lt $cells.Count -and $null -ne $cells[$typeColumn]) {
            $typeValue = ([string]$cells[$typeColumn]).Trim()
        }
        $rowRefs = New-Object System.Collections.Generic.List[string]
        foreach ($idx in @($refColumnIndexes)) {
            if ($idx -ge $cells.Count -or [string]::IsNullOrWhiteSpace([string]$cells[$idx])) {
                continue
            }
            $rawRef = ([string]$cells[$idx]).Trim()
            [void]$rowRefs.Add($rawRef)
            foreach ($match in [regex]::Matches($rawRef, $script:PreCompoReferencePattern)) {
                [void]$rowRefs.Add($match.Value)
            }
        }
        foreach ($ref in $rowRefs) {
            [void]$retained.Add($ref)
        }
        foreach ($idx in @($sopColumnIndexes)) {
            if ($idx -lt $cells.Count) {
                $sopName = Get-PreCompoExportFileName -Value ([string]$cells[$idx])
                if (-not [string]::IsNullOrWhiteSpace($sopName)) {
                    [void]$sops.Add($sopName)
                }
            }
        }

        if (Test-PreCompoExportIsSerie -Value $typeValue) {
            $serieSkipped++
            continue
        }
        if (-not (Test-PreCompoExportIsHs -Value $typeValue)) {
            $serieSkipped++
            continue
        }
        $keptRows++
        foreach ($ref in $rowRefs) {
            [void]$references.Add($ref)
        }
    }

    $refSetOut = ConvertTo-PreCompoReferenceSet -Values @($references)
    $retainedOut = ConvertTo-PreCompoReferenceSet -Values @($retained)
    $sopSetOut = ConvertTo-PreCompoReferenceSet -Values @($sops)
    $refArr = New-Object string[] $refSetOut.Count
    $retainedArr = New-Object string[] $retainedOut.Count
    $sopArr = New-Object string[] $sopSetOut.Count
    if ($refSetOut.Count -gt 0) { $refSetOut.CopyTo($refArr) }
    if ($retainedOut.Count -gt 0) { $retainedOut.CopyTo($retainedArr) }
    if ($sopSetOut.Count -gt 0) { $sopSetOut.CopyTo($sopArr) }

    return [PSCustomObject]@{
        ExportPath          = $ExportPath
        References          = $refArr
        RetainedReferences  = $retainedArr
        Sops                = $sopArr
        TotalRows           = $totalRows
        KeptRows            = $keptRows
        SerieSkipped        = $serieSkipped
        TypeColumn          = $typeColumn
        RefColumn           = $(if ($refColumnIndexes.Count -gt 0) { $refColumnIndexes[0] } else { $script:PreCompoExportRefColumnIndex })
    }
}

function Import-PreCompoExportCsv {
    param(
        [Parameter(Mandatory = $true)]
        [string]$CsvPath,

        [string[]]$SectionFilter = @()
    )

    return (Import-PreCompoExport -ExportPath $CsvPath -SectionFilter $SectionFilter)
}

function Get-PreCompoReferenceType {
    param($Reference)

    if ($null -eq $Reference -or $Reference -is [string]) {
        return ''
    }
    if ($Reference -is [hashtable] -and $Reference.ContainsKey('Type')) {
        return ([string]$Reference['Type']).Trim()
    }
    if ($null -ne $Reference.PSObject.Properties['Type'] -and $null -ne $Reference.Type) {
        return ([string]$Reference.Type).Trim()
    }
    return ''
}

function Get-PreCompoReferenceValue {
    param($Reference)

    if ($null -eq $Reference) {
        return ''
    }
    if ($Reference -is [string]) {
        return $Reference.Trim()
    }
    if ($Reference -is [hashtable] -and $Reference.ContainsKey('Value')) {
        return ([string]$Reference['Value']).Trim()
    }
    if ($null -ne $Reference.PSObject.Properties['Value'] -and $null -ne $Reference.Value) {
        return ([string]$Reference.Value).Trim()
    }
    return ''
}

function Test-PreCompoReferenceIsHs {
    param($Reference)

    $type = Get-PreCompoReferenceType -Reference $Reference
    if ([string]::IsNullOrWhiteSpace($type)) {
        return $true
    }
    if (Test-PreCompoExportIsSerie -Value $type) {
        return $false
    }
    return (Test-PreCompoExportIsHs -Value $type)
}

function Get-PreCompoPageReferenceValues {
    param(
        [object]$Page,
        [switch]$HsOnly
    )

    $values = New-Object System.Collections.Generic.List[string]
    if ($null -eq $Page -or $null -eq $Page.References) {
        return @()
    }

    foreach ($ref in @($Page.References)) {
        if ($null -eq $ref) {
            continue
        }
        if ($HsOnly -and -not (Test-PreCompoReferenceIsHs -Reference $ref)) {
            continue
        }
        $value = Get-PreCompoReferenceValue -Reference $ref
        if (-not [string]::IsNullOrWhiteSpace($value)) {
            [void]$values.Add($value)
        }
    }

    return @($values)
}

function Test-PreCompoPageIsSerieOnly {
    param([object]$Page)

    if ($null -eq $Page -or $null -eq $Page.References) {
        return $false
    }
    $hasSerie = $false
    foreach ($ref in @($Page.References)) {
        if ($null -eq $ref) {
            continue
        }
        $value = Get-PreCompoReferenceValue -Reference $ref
        if ([string]::IsNullOrWhiteSpace($value)) {
            continue
        }
        if (Test-PreCompoReferenceIsHs -Reference $ref) {
            return $false
        }
        $type = Get-PreCompoReferenceType -Reference $ref
        if (Test-PreCompoExportIsSerie -Value $type) {
            $hasSerie = $true
        }
    }
    return $hasSerie
}

function Get-PreCompoPageSerieValues {
    param([object]$Page)

    $values = New-Object System.Collections.Generic.List[string]
    if ($null -eq $Page -or $null -eq $Page.References) {
        return @()
    }
    foreach ($ref in @($Page.References)) {
        if ($null -eq $ref) {
            continue
        }
        $type = Get-PreCompoReferenceType -Reference $ref
        if (-not (Test-PreCompoExportIsSerie -Value $type)) {
            continue
        }
        $value = Get-PreCompoReferenceValue -Reference $ref
        if (-not [string]::IsNullOrWhiteSpace($value)) {
            [void]$values.Add($value)
        }
    }
    return @($values)
}

function Test-PreCompoEntryInPosteFolder {
    param(
        [Parameter(Mandatory = $true)]
        [object]$Entry,

        [string]$Dossier
    )

    if ([string]::IsNullOrWhiteSpace($Dossier)) {
        return $false
    }
    $folder = $Dossier.Trim()
    $poste = ''
    if ($null -ne $Entry.PSObject.Properties['Poste'] -and $null -ne $Entry.Poste) {
        $poste = ([string]$Entry.Poste).Trim()
    }
    if (-not [string]::IsNullOrWhiteSpace($poste) -and $poste.Equals($folder, [StringComparison]::OrdinalIgnoreCase)) {
        return $true
    }

    $path = ''
    if ($null -ne $Entry.PSObject.Properties['Path'] -and $null -ne $Entry.Path) {
        $path = [string]$Entry.Path
    }
    if ([string]::IsNullOrWhiteSpace($path)) {
        return $false
    }
    $marker = '\' + $folder + '\'
    if ($path.IndexOf($marker, [StringComparison]::OrdinalIgnoreCase) -ge 0) {
        return $true
    }
    $tail = '\' + $folder
    return $path.EndsWith($tail, [StringComparison]::OrdinalIgnoreCase)
}

function Get-PreCompoEntryModifiedTicks {
    param([object]$Entry)

    if ($null -eq $Entry) {
        return [int64]0
    }
    $text = ''
    if ($null -ne $Entry.PSObject.Properties['DateModification'] -and $null -ne $Entry.DateModification) {
        $text = [string]$Entry.DateModification
    }
    $parsed = [datetime]::MinValue
    if (-not [string]::IsNullOrWhiteSpace($text) -and [datetime]::TryParse($text, [ref]$parsed)) {
        return $parsed.ToUniversalTime().Ticks
    }
    $path = ''
    if ($null -ne $Entry.PSObject.Properties['Path'] -and $null -ne $Entry.Path) {
        $path = [string]$Entry.Path
    }
    if (-not [string]::IsNullOrWhiteSpace($path) -and (Test-Path -LiteralPath $path -PathType Leaf)) {
        return (Get-Item -LiteralPath $path).LastWriteTimeUtc.Ticks
    }
    return [int64]0
}

function Get-PreCompoSopGroupKey {
    param([string]$SopName)

    $file = [System.IO.Path]::GetFileName($SopName)
    if ([string]::IsNullOrWhiteSpace($file)) {
        return ''
    }
    $base = [System.IO.Path]::GetFileNameWithoutExtension($file)
    $ext = [System.IO.Path]::GetExtension($file)
    $norm = $base -replace '^_+'
    return ($norm + $ext)
}

function Select-PreCompoCompilationPlan {
    param(
        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [object[]]$Entries,

        [Parameter(Mandatory = $true)]
        [string]$Dossier,

        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [string[]]$HsReferences,

        [AllowEmptyCollection()]
        [string[]]$RetainedReferences = @()
    )

    $hsSet = ConvertTo-PreCompoReferenceSet -Values @($HsReferences)
    $retainedSet = ConvertTo-PreCompoReferenceSet -Values @($RetainedReferences)
    if ($retainedSet.Count -eq 0) {
        $retainedSet = ConvertTo-PreCompoReferenceSet -Values @($HsReferences)
    }
    $folderEntries = New-Object System.Collections.Generic.List[object]
    foreach ($entry in @($Entries)) {
        if (Test-PreCompoEntryInPosteFolder -Entry $entry -Dossier $Dossier) {
            [void]$folderEntries.Add($entry)
        }
    }

    $candidates = New-Object System.Collections.Generic.List[object]
    foreach ($entry in $folderEntries) {
        $sopFile = [System.IO.Path]::GetFileName([string]$entry.SOP)
        $groupKey = Get-PreCompoSopGroupKey -SopName $sopFile
        $sourcePath = [string]$entry.Path
        $modifiedTicks = Get-PreCompoEntryModifiedTicks -Entry $entry
        foreach ($page in @($entry.Pages)) {
            $pageHits = New-Object System.Collections.Generic.List[string]
            foreach ($value in @(Get-PreCompoPageReferenceValues -Page $page -HsOnly)) {
                if ($hsSet.Contains($value)) {
                    [void]$pageHits.Add($value)
                }
            }
            $hitSet = ConvertTo-PreCompoReferenceSet -Values @($pageHits)
            if ($hitSet.Count -eq 0) {
                continue
            }
            $fileNumber = Get-PreCompoSlideFileNumber -Page $page
            if ($fileNumber -le 0) {
                continue
            }
            $hitRefs = New-Object string[] $hitSet.Count
            $hitSet.CopyTo($hitRefs)
            [void]$candidates.Add([PSCustomObject]@{
                SopFile        = $sopFile
                GroupKey       = $groupKey
                Path           = $sourcePath
                FileNumber     = $fileNumber
                HsRefs         = $hitRefs
                HsCount        = $hitSet.Count
                ModifiedTicks  = $modifiedTicks
                Used           = $false
            })
        }
    }

    $uncovered = ConvertTo-PreCompoReferenceSet -Values @($HsReferences)
    $selected = New-Object System.Collections.Generic.List[object]
    while ($uncovered.Count -gt 0) {
        $best = $null
        $bestNew = 0
        $bestOverlap = [int]::MaxValue
        $bestTicks = [int64]-1
        foreach ($candidate in $candidates) {
            if ($candidate.Used) {
                continue
            }
            $newCount = 0
            foreach ($ref in @($candidate.HsRefs)) {
                if ($uncovered.Contains($ref)) {
                    $newCount++
                }
            }
            if ($newCount -le 0) {
                continue
            }
            $overlap = $candidate.HsCount - $newCount
            $ticks = [int64]$candidate.ModifiedTicks
            $better = $false
            if ($newCount -gt $bestNew) {
                $better = $true
            }
            elseif ($newCount -eq $bestNew -and $overlap -lt $bestOverlap) {
                $better = $true
            }
            elseif ($newCount -eq $bestNew -and $overlap -eq $bestOverlap -and $ticks -gt $bestTicks) {
                $better = $true
            }
            elseif ($newCount -eq $bestNew -and $overlap -eq $bestOverlap -and $ticks -eq $bestTicks -and $null -ne $best -and $candidate.HsCount -gt $best.HsCount) {
                $better = $true
            }
            if ($better) {
                $best = $candidate
                $bestNew = $newCount
                $bestOverlap = $overlap
                $bestTicks = $ticks
            }
        }
        if ($null -eq $best) {
            break
        }
        $best.Used = $true
        [void]$selected.Add($best)
        foreach ($ref in @($best.HsRefs)) {
            [void]$uncovered.Remove($ref)
        }
    }

    $chosenPaths = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)
    $selectedKeys = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)
    foreach ($item in $selected) {
        [void]$chosenPaths.Add([string]$item.Path)
        [void]$selectedKeys.Add(([string]$item.Path + '|' + [string]$item.FileNumber))
    }

    $serieKept = 0
    foreach ($entry in $folderEntries) {
        $sourcePath = [string]$entry.Path
        if (-not $chosenPaths.Contains($sourcePath)) {
            continue
        }
        $sopFile = [System.IO.Path]::GetFileName([string]$entry.SOP)
        $groupKey = Get-PreCompoSopGroupKey -SopName $sopFile
        $modifiedTicks = Get-PreCompoEntryModifiedTicks -Entry $entry
        foreach ($page in @($entry.Pages)) {
            if (-not (Test-PreCompoPageIsSerieOnly -Page $page)) {
                continue
            }
            $serieHits = New-Object System.Collections.Generic.List[string]
            foreach ($value in @(Get-PreCompoPageSerieValues -Page $page)) {
                if ($retainedSet.Contains($value)) {
                    [void]$serieHits.Add($value)
                }
            }
            $hitSet = ConvertTo-PreCompoReferenceSet -Values @($serieHits)
            if ($hitSet.Count -eq 0) {
                continue
            }
            $fileNumber = Get-PreCompoSlideFileNumber -Page $page
            if ($fileNumber -le 0) {
                continue
            }
            $pageKey = $sourcePath + '|' + [string]$fileNumber
            if ($selectedKeys.Contains($pageKey)) {
                continue
            }
            $hitRefs = New-Object string[] $hitSet.Count
            $hitSet.CopyTo($hitRefs)
            [void]$selected.Add([PSCustomObject]@{
                SopFile        = $sopFile
                GroupKey       = $groupKey
                Path           = $sourcePath
                FileNumber     = $fileNumber
                HsRefs         = $hitRefs
                HsCount        = $hitSet.Count
                ModifiedTicks  = $modifiedTicks
                Used           = $true
                Kind           = 'Serie'
            })
            [void]$selectedKeys.Add($pageKey)
            $serieKept++
        }
    }

    $groups = @{}
    foreach ($item in $selected) {
        $key = $item.GroupKey
        if (-not $groups.ContainsKey($key)) {
            $groups[$key] = New-Object System.Collections.Generic.List[object]
        }
        [void]$groups[$key].Add($item)
    }

    $plan = New-Object System.Collections.Generic.List[object]
    foreach ($key in @($groups.Keys | Sort-Object)) {
        $items = @($groups[$key] | Sort-Object FileNumber, @{ Expression = { -1 * [int64]$_.ModifiedTicks } }, Path)
        $outputName = $items[0].SopFile
        $bestNameCount = 0
        $bestNameTicks = [int64]-1
        $nameScores = @{}
        $nameTicks = @{}
        foreach ($item in $items) {
            if (-not $nameScores.ContainsKey($item.SopFile)) {
                $nameScores[$item.SopFile] = 0
                $nameTicks[$item.SopFile] = [int64]0
            }
            $nameScores[$item.SopFile] = [int]$nameScores[$item.SopFile] + $item.HsCount
            if ([int64]$item.ModifiedTicks -gt [int64]$nameTicks[$item.SopFile]) {
                $nameTicks[$item.SopFile] = [int64]$item.ModifiedTicks
            }
            $score = [int]$nameScores[$item.SopFile]
            $ticks = [int64]$nameTicks[$item.SopFile]
            if ($score -gt $bestNameCount -or ($score -eq $bestNameCount -and $ticks -gt $bestNameTicks)) {
                $bestNameCount = $score
                $bestNameTicks = $ticks
                $outputName = $item.SopFile
            }
        }
        $unionRefs = New-Object System.Collections.Generic.List[string]
        foreach ($item in $items) {
            foreach ($ref in @($item.HsRefs)) {
                [void]$unionRefs.Add([string]$ref)
            }
        }
        $union = ConvertTo-PreCompoReferenceSet -Values @($unionRefs)
        [void]$plan.Add([PSCustomObject]@{
            SopFile      = $outputName
            GroupKey     = $key
            Pages        = @($items)
            HsCount      = $union.Count
            CandidateFiles = $folderEntries.Count
        })
    }

    return [PSCustomObject]@{
        FolderEntryCount = $folderEntries.Count
        CandidatePages   = $candidates.Count
        CoveredCount     = ($hsSet.Count - $uncovered.Count)
        MissingCount     = $uncovered.Count
        MissingRefs      = @($uncovered)
        SeriePageCount   = $serieKept
        Groups           = @($plan.ToArray())
    }
}

function Get-PreCompoSlideFileNumber {
    param([object]$Page)

    if ($null -ne $Page.PSObject.Properties['Name'] -and [string]$Page.Name -match 'slide(\d+)') {
        return [int]$Matches[1]
    }
    if ($null -ne $Page.PSObject.Properties['PageNumber'] -and [int]$Page.PageNumber -gt 0) {
        return [int]$Page.PageNumber
    }
    return 0
}

function Get-PreCompoPresentationPageMap {
    param(
        [Parameter(Mandatory = $true)]
        [string]$InputPath
    )

    $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ('precompo-pagemap-' + [Guid]::NewGuid().ToString('N'))
    $workDirectory = Join-Path $tempRoot 'work'
    New-Item -ItemType Directory -Path $workDirectory -Force | Out-Null
    try {
        [System.IO.Compression.ZipFile]::ExtractToDirectory((Resolve-Path -LiteralPath $InputPath).Path, $workDirectory)
        $ordered = @(Get-PptxOrderedSlideFileNumbers -WorkDirectory $workDirectory)
        $map = @{}
        for ($i = 0; $i -lt $ordered.Count; $i++) {
            $map[[int]$ordered[$i]] = $i + 1
        }
        return $map
    }
    finally {
        if (Test-Path -LiteralPath $tempRoot) {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force -ErrorAction SilentlyContinue
        }
    }
}

function Resolve-PreCompoMaquettePath {
    param(
        [Parameter(Mandatory = $true)]
        [string]$OutputFolder
    )

    $dir = [System.IO.Path]::GetFullPath($OutputFolder)
    while (-not [string]::IsNullOrWhiteSpace($dir)) {
        $candidate = Join-Path $dir 'MAQUETTE.pptx'
        if (Test-Path -LiteralPath $candidate -PathType Leaf) {
            return (Resolve-Path -LiteralPath $candidate).Path
        }
        $parent = [System.IO.Path]::GetDirectoryName($dir)
        if ([string]::IsNullOrWhiteSpace($parent) -or $parent -eq $dir) {
            break
        }
        $dir = $parent
    }

    throw "MAQUETTE.pptx introuvable dans le dossier de sortie ou un dossier parent : $OutputFolder"
}

function Invoke-PreCompoFolderBuild {
    param(
        [Parameter(Mandatory = $true)]
        [string]$ZipPath,

        [Parameter(Mandatory = $true)]
        [Alias('CsvPath')]
        [string]$ExportPath,

        [Parameter(Mandatory = $true)]
        [string]$OutputFolder,

        [Parameter(Mandatory = $true)]
        [string]$PosteName,

        [scriptblock]$MessageHandler
    )

    $messages = New-Object System.Collections.Generic.List[string]
    $writeMessage = {
        param([string]$Text)
        [void]$messages.Add($Text)
        if ($null -ne $MessageHandler) {
            & $MessageHandler $Text
        }
    }

    $resolvedZip = Resolve-PreCompoZipPath -Path $ZipPath
    if (-not (Test-Path -LiteralPath $resolvedZip -PathType Leaf)) {
        throw "Base RefServeur introuvable : $resolvedZip"
    }
    if (-not (Test-Path -LiteralPath $ExportPath -PathType Leaf)) {
        throw "Export introuvable : $ExportPath"
    }
    if (-not (Test-Path -LiteralPath $OutputFolder -PathType Container)) {
        New-Item -ItemType Directory -Path $OutputFolder -Force | Out-Null
    }

    $postes = @(Import-PreCompoPostes)
    $poste = Get-PreCompoPosteByName -PosteName $PosteName -Postes $postes
    if ($null -eq $poste) {
        throw "Poste de sortie introuvable dans postes.json : $PosteName"
    }
    $posteFolderName = Get-PreCompoSafeFolderName -Name ([string]$poste.Dossier)
    if ([string]::IsNullOrWhiteSpace($posteFolderName)) {
        $posteFolderName = Get-PreCompoSafeFolderName -Name ([string]$poste.Poste)
    }
    if ([string]::IsNullOrWhiteSpace($posteFolderName)) {
        throw "Dossier de poste vide pour $PosteName."
    }
    $targetFolder = Join-Path $OutputFolder $posteFolderName
    if (-not (Test-Path -LiteralPath $targetFolder -PathType Container)) {
        New-Item -ItemType Directory -Path $targetFolder -Force | Out-Null
    }
    $sectionFilter = @($poste.Sections)
    $export = Import-PreCompoExport -ExportPath $ExportPath -SectionFilter $sectionFilter
    $maquettePath = Resolve-PreCompoMaquettePath -OutputFolder $OutputFolder
    $index = Import-RefServeurIndexFromZip -ZipPath $resolvedZip
    $entries = @()
    if ($index -is [hashtable] -and $index.ContainsKey('AllEntries')) {
        $entries = @($index.AllEntries)
    }

    $refSet = ConvertTo-PreCompoReferenceSet -Values @($export.References)
    $dossierName = [string]$poste.Dossier
    if ([string]::IsNullOrWhiteSpace($dossierName)) {
        $dossierName = $posteFolderName
    }
    $retainedRefs = @()
    if ($null -ne $export.PSObject.Properties['RetainedReferences'] -and $null -ne $export.RetainedReferences) {
        $retainedRefs = @($export.RetainedReferences)
    }
    $plan = Select-PreCompoCompilationPlan -Entries $entries -Dossier $dossierName -HsReferences @($export.References) -RetainedReferences $retainedRefs

    & $writeMessage ("Poste sortie : $($poste.Poste) ($($sectionFilter.Count) section(s) : $($sectionFilter -join ', '))")
    & $writeMessage ("Dossier poste : $targetFolder")
    & $writeMessage ("Filtre base : dossier '$dossierName' -> $($plan.FolderEntryCount)/$($entries.Count) fichier(s).")
    & $writeMessage ("Export HS : $($export.KeptRows) ligne(s), $($refSet.Count) piece(s) (S ignorees : $($export.SerieSkipped)).")
    & $writeMessage ("Couverture HS : $($plan.CoveredCount)/$($refSet.Count) piece(s), $($plan.CandidatePages) page(s) candidates, $($plan.Groups.Count) fichier(s) a construire.")
    if ($plan.SeriePageCount -gt 0) {
        & $writeMessage ("Pages serie conservees (piece export) : $($plan.SeriePageCount).")
    }
    if ($plan.MissingCount -gt 0) {
        & $writeMessage ("HS non trouvees : $($plan.MissingCount).")
    }
    & $writeMessage ("Maquette : $maquettePath")
    & $writeMessage ("Base : $resolvedZip ($($entries.Count) fichier(s))")

    $built = 0
    $skipped = 0
    $failed = 0
    $pageMaps = @{}

    if ($plan.Groups.Count -eq 0) {
        $skipped++
        & $writeMessage 'Ignore : aucun fichier du dossier de poste ne couvre de piece HS.'
    }

    foreach ($group in @($plan.Groups)) {
        $sopFile = [string]$group.SopFile
        try {
            $sources = New-Object System.Collections.Generic.List[object]
            foreach ($page in @($group.Pages)) {
                $sourcePath = [string]$page.Path
                if ([string]::IsNullOrWhiteSpace($sourcePath) -or -not (Test-Path -LiteralPath $sourcePath -PathType Leaf)) {
                    throw "Fichier source introuvable : $sourcePath"
                }
                if (-not $pageMaps.ContainsKey($sourcePath)) {
                    $pageMaps[$sourcePath] = Get-PreCompoPresentationPageMap -InputPath $sourcePath
                }
                $pageMap = $pageMaps[$sourcePath]
                $fileNumber = [int]$page.FileNumber
                if (-not $pageMap.ContainsKey($fileNumber)) {
                    throw "Slide $fileNumber introuvable dans l'ordre de presentation de $sopFile."
                }
                [void]$sources.Add([PSCustomObject]@{
                    Path = $sourcePath
                    Page = [int]$pageMap[$fileNumber]
                })
            }

            $outputPath = Join-Path $targetFolder $sopFile
            & $writeMessage ("Compilation $sopFile ($($sources.Count) page(s), $($group.HsCount) piece(s) HS)...")
            $result = Invoke-PptxSlideCompilation -TemplatePath $maquettePath -OutputPath $outputPath -Sources @($sources.ToArray()) -AllowAnyOutputName
            $built++
            & $writeMessage ("OK : $($result.OutputPath) ($($result.FinalSlideCount) slide(s)).")
        }
        catch {
            $failed++
            $errText = $_.Exception.Message
            & $writeMessage ("ERREUR : {0} - {1}" -f $sopFile, $errText)
        }
    }

    & $writeMessage ("Termine. Crees : $built  Ignores : $skipped  Erreurs : $failed")

    return [PSCustomObject]@{
        Success        = ($failed -eq 0)
        BuiltCount     = $built
        SkippedCount   = $skipped
        FailedCount    = $failed
        CoveredCount   = $plan.CoveredCount
        MissingCount   = $plan.MissingCount
        MaquettePath   = $maquettePath
        OutputFolder   = $targetFolder
        ParentFolder   = $OutputFolder
        Messages       = @($messages.ToArray())
    }
}
