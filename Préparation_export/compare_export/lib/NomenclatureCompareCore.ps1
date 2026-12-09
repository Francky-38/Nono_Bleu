#Requires -Version 5.1

$script:NomenclatureKeyColumnIndexes = @(0, 1, 2, 3, 4, 6, 8, 10, 11)
$script:NomenclatureSortColumnIndexes = @(0, 1, 2, 3, 4, 10)
$script:NomenclatureInputColumnCount = 21
$script:NomenclatureCopiedColumnCount = 21     # colonnes 1-21 recopiees telles quelles
$script:NomenclatureBlankCheckColumnCount = 19
$script:NomenclaturePmColumnIndex = 21         # colonne 22 : PM
$script:NomenclatureQt1ColumnIndex = 22        # colonne 23 : Qt1
$script:NomenclatureOutputColumnCount = 23
$script:NomenclatureQuantityColumnIndex = 13   # colonne 14 : quantité
$script:NomenclatureDiscardColumnIndex = 19    # colonne 20 (Clean-Fic)
$script:NomenclatureCol20DedupKeyIndexes = @(0, 1, 2, 3, 4, 6, 8, 9, 11)  # colonnes 1,2,3,4,5,7,9,10,12 (comme boost_export)
$script:NomenclaturePlanColumnIndex = 16       # colonne 17 : Plan
$script:NomenclatureCycleColumnIndex = 4       # colonne 5 : correspondance Cycle
$script:NomenclatureRefColumnIndex = 11        # colonne 12 : correspondance Ref
$script:IndicePlanColumnCount = 14
$script:IndicePlanSubFolders = @(
    '12- Dossier Suivi Marche\COLONNE C',
    '12- Dossier Suivi Marche\PLAN ELEC'
)
$script:NomenclatureCsvDelimiter = [char]';'

$script:CsvDedupCorePath = Join-Path (Split-Path -Parent (Split-Path -Parent $PSScriptRoot)) 'cleaner_export\lib\CsvDedupCore.ps1'
if (-not (Test-Path -LiteralPath $script:CsvDedupCorePath -PathType Leaf)) {
    throw "Bibliothèque cleaner_export introuvable : $($script:CsvDedupCorePath)"
}
. $script:CsvDedupCorePath

function Get-CompareConfigPath {
    $nonoRoot = Split-Path -Parent (Split-Path -Parent (Split-Path -Parent $PSScriptRoot))
    return (Join-Path $nonoRoot '_CONFIG\compare.ps1')
}

function Get-CompareDefaultArchiveKeyMap {
    return @(
        @{ Xlsx = 1;  Csv = 5 }
        @{ Xlsx = 2;  Csv = 6 }
        @{ Xlsx = 3;  Csv = 13 }
        @{ Xlsx = 4;  Csv = 14 }
        @{ Xlsx = 5;  Csv = 7 }
        @{ Xlsx = 7;  Csv = 10 }
        @{ Xlsx = 9;  Csv = 11 }
        @{ Xlsx = 10; Csv = 12; Match = $false }
        @{ Xlsx = 12; Csv = 8 }
        @{ Xlsx = 13; Csv = 16; Match = $false }
    )
}

function Get-CompareConfig {
    $configPath = Get-CompareConfigPath
    $keyMap = @(Get-CompareDefaultArchiveKeyMap)
    $qtyXlsx = 14
    $qtyCsv = 17
    $sectionXlsx = 1
    $sectionCsv = 5
    $csvDelimiter = 'auto'
    $cleanStep1 = @(5, 6, 13, 14, 7, 10, 11, 12, 8)
    $cleanStep3 = @(5, 6, 13, 14, 7, 10, 11, 12, 8)
    $cleanDiffCsv = 23
    $evolPlanModelPath = ''
    $loaded = $null

    if (Test-Path -LiteralPath $configPath -PathType Leaf) {
        $loaded = . $configPath
        if ($null -ne $loaded -and $loaded -is [hashtable]) {
            if ($loaded.ContainsKey('ArchiveKeyMap') -and $null -ne $loaded.ArchiveKeyMap) {
                $keyMap = @($loaded.ArchiveKeyMap)
            }
            if ($loaded.ContainsKey('ArchiveQuantityMap') -and $null -ne $loaded.ArchiveQuantityMap) {
                $qty = $loaded.ArchiveQuantityMap
                if ($qty -is [hashtable]) {
                    if ($qty.ContainsKey('Xlsx') -and $null -ne $qty.Xlsx) { $qtyXlsx = [int]$qty.Xlsx }
                    if ($qty.ContainsKey('Csv') -and $null -ne $qty.Csv) { $qtyCsv = [int]$qty.Csv }
                }
            }
            if ($loaded.ContainsKey('ArchiveSectionMap') -and $null -ne $loaded.ArchiveSectionMap) {
                $sec = $loaded.ArchiveSectionMap
                if ($sec -is [hashtable]) {
                    if ($sec.ContainsKey('Xlsx') -and $null -ne $sec.Xlsx) { $sectionXlsx = [int]$sec.Xlsx }
                    if ($sec.ContainsKey('Csv') -and $null -ne $sec.Csv) { $sectionCsv = [int]$sec.Csv }
                }
            }
            if ($loaded.ContainsKey('ArchiveCsvDelimiter') -and $null -ne $loaded.ArchiveCsvDelimiter) {
                $csvDelimiter = [string]$loaded.ArchiveCsvDelimiter
            }
            if ($loaded.ContainsKey('ArchiveCleanStep1KeyCsv') -and $null -ne $loaded.ArchiveCleanStep1KeyCsv) {
                $cleanStep1 = @($loaded.ArchiveCleanStep1KeyCsv)
            }
            if ($loaded.ContainsKey('ArchiveCleanStep3KeyCsv') -and $null -ne $loaded.ArchiveCleanStep3KeyCsv) {
                $cleanStep3 = @($loaded.ArchiveCleanStep3KeyCsv)
            }
            if ($loaded.ContainsKey('ArchiveCleanDiffColumnCsv') -and $null -ne $loaded.ArchiveCleanDiffColumnCsv) {
                $cleanDiffCsv = [int]$loaded.ArchiveCleanDiffColumnCsv
            }
            if ($loaded.ContainsKey('EvolPlanModelPath') -and $null -ne $loaded.EvolPlanModelPath) {
                $evolPlanModelPath = [string]$loaded.EvolPlanModelPath
            }
        }
    }

    $pairs = New-Object System.Collections.Generic.List[object]
    $xlsxIndexes = New-Object System.Collections.Generic.List[int]
    $csvIndexes = New-Object System.Collections.Generic.List[int]
    $maxCsv = 1
    foreach ($item in $keyMap) {
        if ($null -eq $item) { continue }
        $xlsx = 0
        $csv = 0
        $match = $true
        if ($item -is [hashtable]) {
            if ($item.ContainsKey('Xlsx')) { $xlsx = [int]$item.Xlsx }
            if ($item.ContainsKey('Csv')) { $csv = [int]$item.Csv }
            if ($item.ContainsKey('Match') -and $null -ne $item.Match) { $match = [bool]$item.Match }
        }
        else {
            if ($null -ne $item.PSObject.Properties['Xlsx']) { $xlsx = [int]$item.Xlsx }
            if ($null -ne $item.PSObject.Properties['Csv']) { $csv = [int]$item.Csv }
            if ($null -ne $item.PSObject.Properties['Match'] -and $null -ne $item.Match) { $match = [bool]$item.Match }
        }
        if ($xlsx -lt 1 -or $csv -lt 1) {
            throw "Config compare : couple ArchiveKeyMap invalide (Xlsx=$xlsx, Csv=$csv). Attendu >= 1."
        }
        [void]$pairs.Add([PSCustomObject]@{ Xlsx = $xlsx; Csv = $csv; Match = $match })
        if ($match) {
            [void]$xlsxIndexes.Add($xlsx - 1)
            [void]$csvIndexes.Add($csv - 1)
        }
        if ($csv -gt $maxCsv) { $maxCsv = $csv }
    }
    if ($pairs.Count -lt 1) {
        throw 'Config compare : ArchiveKeyMap est vide.'
    }
    if ($xlsxIndexes.Count -lt 1) {
        throw 'Config compare : ArchiveKeyMap n''a aucun couple avec Match=true.'
    }
    if ($qtyXlsx -lt 1 -or $qtyCsv -lt 1) {
        throw "Config compare : ArchiveQuantityMap invalide (Xlsx=$qtyXlsx, Csv=$qtyCsv). Attendu >= 1."
    }
    if ($sectionXlsx -lt 1 -or $sectionCsv -lt 1) {
        throw "Config compare : ArchiveSectionMap invalide (Xlsx=$sectionXlsx, Csv=$sectionCsv). Attendu >= 1."
    }
    if ($qtyCsv -gt $maxCsv) { $maxCsv = $qtyCsv }
    if ($sectionCsv -gt $maxCsv) { $maxCsv = $sectionCsv }
    if ($cleanDiffCsv -lt 1) {
        throw "Config compare : ArchiveCleanDiffColumnCsv invalide ($cleanDiffCsv). Attendu >= 1."
    }
    if ($cleanDiffCsv -gt $maxCsv) { $maxCsv = $cleanDiffCsv }

    $step1Indexes = Convert-CompareCsvColumnsToIndexes -Columns $cleanStep1 -Label 'ArchiveCleanStep1KeyCsv'
    $step3Indexes = Convert-CompareCsvColumnsToIndexes -Columns $cleanStep3 -Label 'ArchiveCleanStep3KeyCsv'
    foreach ($idx in @($step1Indexes + $step3Indexes)) {
        if (($idx + 1) -gt $maxCsv) { $maxCsv = $idx + 1 }
    }

    return [PSCustomObject]@{
        ConfigPath               = $configPath
        ArchiveKeyPairs          = @($pairs.ToArray())
        ArchiveKeyXlsxIndexes    = @($xlsxIndexes.ToArray())
        ArchiveKeyCsvIndexes     = @($csvIndexes.ToArray())
        ArchiveQuantityXlsxIndex = $qtyXlsx - 1
        ArchiveQuantityCsvIndex  = $qtyCsv - 1
        ArchiveSectionXlsxIndex  = $sectionXlsx - 1
        ArchiveSectionCsvIndex   = $sectionCsv - 1
        ArchiveCleanStep1Indexes = $step1Indexes
        ArchiveCleanStep3Indexes = $step3Indexes
        ArchiveCleanDiffIndex    = $cleanDiffCsv - 1
        MaxCsvColumn             = $maxCsv
        ArchiveCsvDelimiter      = $csvDelimiter
        EvolPlanModelPath        = $evolPlanModelPath
    }
}

function Convert-CompareCsvColumnsToIndexes {
    param(
        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        $Columns,

        [string]$Label = 'Colonnes'
    )

    $indexes = New-Object System.Collections.Generic.List[int]
    foreach ($item in @($Columns)) {
        $col = [int]$item
        if ($col -lt 1) {
            throw "Config compare : $Label contient une colonne invalide ($col). Attendu >= 1."
        }
        [void]$indexes.Add($col - 1)
    }
    if ($indexes.Count -lt 1) {
        throw "Config compare : $Label est vide."
    }
    return ,$indexes.ToArray()
}

function Resolve-CompareCsvDelimiter {
    param(
        [AllowEmptyCollection()]
        [string[]]$Lines,

        [string]$Configured = 'auto'
    )

    $configured = if ($null -eq $Configured) { 'auto' } else { $Configured.Trim() }
    if ($configured -eq "`t" -or $configured -eq 'tab' -or $configured -eq 'tabulation') {
        return [char]9
    }
    if ($configured -eq ';' -or $configured -eq 'semicolon' -or $configured -eq 'point-virgule') {
        return [char]';'
    }

    $sample = ''
    foreach ($line in @($Lines)) {
        if (-not [string]::IsNullOrWhiteSpace($line)) {
            $sample = $line
            break
        }
    }
    if ([string]::IsNullOrEmpty($sample)) {
        return [char]';'
    }

    $tabCount = 0
    $semiCount = 0
    foreach ($ch in $sample.ToCharArray()) {
        if ($ch -eq [char]9) { $tabCount++ }
        elseif ($ch -eq [char]';') { $semiCount++ }
    }
    if ($tabCount -gt $semiCount) {
        return [char]9
    }
    return [char]';'
}

function Get-CompareCsvEncodingLabel {
    param([System.Text.Encoding]$Encoding)

    if ($null -eq $Encoding) {
        return 'inconnu'
    }
    if ($Encoding.CodePage -eq 1200) { return 'UTF-16 LE' }
    if ($Encoding.CodePage -eq 1201) { return 'UTF-16 BE' }
    if ($Encoding.CodePage -eq 65001) { return 'UTF-8' }
    return $Encoding.WebName
}

function Get-NomenclatureFieldArray {
    param(
        [AllowNull()]
        [AllowEmptyString()]
        [AllowEmptyCollection()]
        $Values,

        [int]$MinimumCount = 0
    )

    $needed = [int]$MinimumCount
    if ($needed -lt $script:NomenclatureInputColumnCount) {
        $needed = [int]$script:NomenclatureInputColumnCount
    }

    $src = @()
    if ($null -eq $Values) {
        $src = @()
    }
    elseif ($Values -is [string]) {
        $src = @([string]$Values)
    }
    else {
        $src = @($Values)
    }
    if ($src.Count -gt $needed) {
        $needed = [int]$src.Count
    }

    $out = New-Object string[] $needed
    for ($i = 0; $i -lt $out.Length; $i++) {
        $out[$i] = ''
    }

    $limit = [Math]::Min($src.Count, $out.Length)
    for ($i = 0; $i -lt $limit; $i++) {
        if ($null -ne $src[$i]) {
            $out[$i] = [string]$src[$i]
        }
    }

    return ,$out
}

function Test-NomenclatureFieldsBlank {
    param(
        [AllowNull()]
        [AllowEmptyString()]
        [AllowEmptyCollection()]
        $Fields
    )

    $arr = Get-NomenclatureFieldArray -Values $Fields
    $limit = [Math]::Min($arr.Count, $script:NomenclatureBlankCheckColumnCount)
    for ($i = 0; $i -lt $limit; $i++) {
        if (-not [string]::IsNullOrWhiteSpace($arr[$i])) {
            return $false
        }
    }
    return $true
}

function Remove-NomenclatureBlankRows {
    param(
        [Parameter(Mandatory = $true)]
        [object]$Table
    )

    $kept = New-Object System.Collections.Generic.List[object]
    $removed = 0
    $sourceRows = $Table.Rows
    $count = 0
    if ($null -ne $sourceRows) {
        $count = [int]$sourceRows.Count
    }
    for ($i = 0; $i -lt $count; $i++) {
        $row = $sourceRows[$i]
        $fields = $null
        if ($null -ne $row -and $null -ne $row.PSObject.Properties['Fields']) {
            $fields = $row.Fields
        }
        if (Test-NomenclatureFieldsBlank -Fields $fields) {
            $removed++
            continue
        }
        [void]$kept.Add($row)
    }
    $Table | Add-Member -MemberType NoteProperty -Name Rows -Value $kept -Force
    return $removed
}

function Test-NomenclatureSectionBlank {
    param(
        [AllowNull()]
        [AllowEmptyString()]
        [AllowEmptyCollection()]
        $Fields,

        [int]$ColumnIndex = 0
    )

    if ($ColumnIndex -lt 0) {
        return $true
    }
    $arr = Get-NomenclatureFieldArray -Values $Fields -MinimumCount ($ColumnIndex + 1)
    if ($ColumnIndex -ge $arr.Count) {
        return $true
    }
    return [string]::IsNullOrWhiteSpace($arr[$ColumnIndex])
}

function Remove-NomenclatureRowsWithoutSection {
    param(
        [Parameter(Mandatory = $true)]
        [object]$Table,

        [int]$ColumnIndex = 0
    )

    $kept = New-Object System.Collections.Generic.List[object]
    $removed = 0
    $sourceRows = $Table.Rows
    $count = 0
    if ($null -ne $sourceRows) {
        $count = [int]$sourceRows.Count
    }
    for ($i = 0; $i -lt $count; $i++) {
        $row = $sourceRows[$i]
        $fields = $null
        if ($null -ne $row -and $null -ne $row.PSObject.Properties['Fields']) {
            $fields = $row.Fields
        }
        if (Test-NomenclatureSectionBlank -Fields $fields -ColumnIndex $ColumnIndex) {
            $removed++
            continue
        }
        [void]$kept.Add($row)
    }
    $Table | Add-Member -MemberType NoteProperty -Name Rows -Value $kept -Force
    return $removed
}

function Remove-NomenclatureDuplicateRows {
    param(
        [Parameter(Mandatory = $true)]
        [object]$Table,

        [Parameter(Mandatory = $true)]
        [int[]]$KeyIndexes
    )

    $kept = New-Object System.Collections.Generic.List[object]
    $seen = New-Object 'System.Collections.Generic.HashSet[string]'
    $removed = 0
    $sourceRows = $Table.Rows
    $count = 0
    if ($null -ne $sourceRows) {
        $count = [int]$sourceRows.Count
    }
    for ($i = 0; $i -lt $count; $i++) {
        $row = $sourceRows[$i]
        $fields = $null
        if ($null -ne $row -and $null -ne $row.PSObject.Properties['Fields']) {
            $fields = $row.Fields
        }
        $key = Get-NomenclatureMatchKey -Fields $fields -KeyIndexes $KeyIndexes
        if (-not $seen.Add($key)) {
            $removed++
            continue
        }
        [void]$kept.Add($row)
    }
    $Table | Add-Member -MemberType NoteProperty -Name Rows -Value $kept -Force
    return $removed
}

function Get-NomenclatureFieldText {
    param(
        [AllowNull()]
        [AllowEmptyString()]
        [AllowEmptyCollection()]
        $Fields,

        [int]$Index
    )

    $arr = Get-NomenclatureFieldArray -Values $Fields
    if ($Index -lt 0 -or $Index -ge $arr.Count -or $null -eq $arr[$Index]) {
        return ''
    }
    return ([string]$arr[$Index]).Trim()
}

function ConvertTo-NomenclatureQuantityValue {
    param([AllowEmptyString()][string]$Value)

    $number = 0.0
    if ([string]::IsNullOrWhiteSpace($Value)) {
        return 0.0
    }
    if (ConvertTo-NomenclatureQuantityNumber -Value $Value -Number ([ref]$number)) {
        return [double]$number
    }
    return 0.0
}

function Format-NomenclatureQuantityValue {
    param([double]$Value)

    $rounded = [Math]::Round($Value, 6)
    if ([Math]::Abs($rounded - [Math]::Round($rounded, 0)) -lt 0.0000001) {
        return ([Math]::Round($rounded, 0)).ToString('0', [System.Globalization.CultureInfo]::InvariantCulture)
    }
    return $rounded.ToString('0.######', [System.Globalization.CultureInfo]::InvariantCulture)
}

function ConvertTo-NomenclatureCanonicalCompareText {
    param([AllowEmptyString()][AllowNull()][string]$Value)

    if ([string]::IsNullOrWhiteSpace($Value)) {
        return ''
    }
    $trimmed = $Value.Trim()
    $number = 0.0
    if (-not (ConvertTo-NomenclatureQuantityNumber -Value $trimmed -Number ([ref]$number))) {
        return $trimmed
    }
    return (Format-NomenclatureQuantityValue -Value $number)
}

function Invoke-ArchiveCsvCleanFic {
    param(
        [Parameter(Mandatory = $true)]
        [object]$Table,

        [Parameter(Mandatory = $true)]
        [object]$Config,

        [string]$SourceLabel = 'V1 archive',

        [scriptblock]$ProgressCallback
    )

    $messages = New-Object System.Collections.Generic.List[string]
    $sourceRows = $Table.Rows
    $count = 0
    if ($null -ne $sourceRows) {
        $count = [int]$sourceRows.Count
    }

    $minCols = [int]$Config.MaxCsvColumn
    $normalized = New-Object System.Collections.Generic.List[object]
    for ($i = 0; $i -lt $count; $i++) {
        $row = $sourceRows[$i]
        $row.Fields = Get-NomenclatureFieldArray -Values $row.Fields -MinimumCount $minCols
        [void]$normalized.Add($row)
    }

    Invoke-CleanupProgress -Callback $ProgressCallback -Message ("$SourceLabel : doublons col. $($Config.ArchiveCleanDiffIndex + 1) differente...")
    $diffByKey = @{}
    foreach ($row in $normalized) {
        $key = Get-NomenclatureMatchKey -Fields $row.Fields -KeyIndexes $Config.ArchiveCleanStep1Indexes
        $diff = Get-NomenclatureFieldText -Fields $row.Fields -Index $Config.ArchiveCleanDiffIndex
        if (-not $diffByKey.ContainsKey($key)) {
            $diffByKey[$key] = New-Object 'System.Collections.Generic.HashSet[string]'
        }
        [void]$diffByKey[$key].Add($diff)
    }

    $collapseKeys = New-Object 'System.Collections.Generic.HashSet[string]'
    foreach ($key in $diffByKey.Keys) {
        if ($diffByKey[$key].Count -gt 1) {
            [void]$collapseKeys.Add($key)
        }
    }

    $keptAfterDiff = New-Object System.Collections.Generic.List[object]
    $seenDiff = New-Object 'System.Collections.Generic.HashSet[string]'
    $removedDiff = 0
    foreach ($row in $normalized) {
        $key = Get-NomenclatureMatchKey -Fields $row.Fields -KeyIndexes $Config.ArchiveCleanStep1Indexes
        if ($collapseKeys.Contains($key)) {
            if (-not $seenDiff.Add($key)) {
                $removedDiff++
                continue
            }
        }
        [void]$keptAfterDiff.Add($row)
    }
    [void]$messages.Add("Clean archive : $removedDiff doublon(s) col. $($Config.ArchiveCleanDiffIndex + 1) differente (cles 5,6,13,14,7,10,11,12,8).")

    Invoke-CleanupProgress -Callback $ProgressCallback -Message ("$SourceLabel : vidage colonne $($Config.ArchiveCleanDiffIndex + 1)...")
    foreach ($row in $keptAfterDiff) {
        if ($Config.ArchiveCleanDiffIndex -lt $row.Fields.Count) {
            $row.Fields[$Config.ArchiveCleanDiffIndex] = ''
        }
    }
    [void]$messages.Add("Clean archive : colonne $($Config.ArchiveCleanDiffIndex + 1) videe.")

    Invoke-CleanupProgress -Callback $ProgressCallback -Message ("$SourceLabel : somme des quantites CSV col. $($Config.ArchiveQuantityCsvIndex + 1)...")
    $qtyByKey = @{}
    $dupCountByKey = @{}
    foreach ($row in $keptAfterDiff) {
        $key = Get-NomenclatureMatchKey -Fields $row.Fields -KeyIndexes $Config.ArchiveCleanStep3Indexes
        $qty = ConvertTo-NomenclatureQuantityValue -Value (Get-NomenclatureFieldText -Fields $row.Fields -Index $Config.ArchiveQuantityCsvIndex)
        if (-not $qtyByKey.ContainsKey($key)) {
            $qtyByKey[$key] = 0.0
            $dupCountByKey[$key] = 0
        }
        $qtyByKey[$key] = [double]$qtyByKey[$key] + $qty
        $dupCountByKey[$key] = [int]$dupCountByKey[$key] + 1
    }

    $finalRows = New-Object System.Collections.Generic.List[object]
    $seenQty = New-Object 'System.Collections.Generic.HashSet[string]'
    $removedQty = 0
    $summedGroups = 0
    foreach ($row in $keptAfterDiff) {
        $key = Get-NomenclatureMatchKey -Fields $row.Fields -KeyIndexes $Config.ArchiveCleanStep3Indexes
        if ([int]$dupCountByKey[$key] -le 1) {
            [void]$finalRows.Add($row)
            continue
        }
        if (-not $seenQty.Add($key)) {
            $removedQty++
            continue
        }
        if ($Config.ArchiveQuantityCsvIndex -lt $row.Fields.Count) {
            $row.Fields[$Config.ArchiveQuantityCsvIndex] = Format-NomenclatureQuantityValue -Value ([double]$qtyByKey[$key])
        }
        $summedGroups++
        [void]$finalRows.Add($row)
    }
    [void]$messages.Add("Clean archive : $removedQty doublon(s) restants supprime(s), $summedGroups groupe(s) avec somme col. $($Config.ArchiveQuantityCsvIndex + 1) (cles 5,6,13,14,7,10,11,12,8).")

    $Table | Add-Member -MemberType NoteProperty -Name Rows -Value $finalRows -Force
    return [PSCustomObject]@{
        Table        = $Table
        RemovedCount = ($removedDiff + $removedQty)
        Messages     = @($messages.ToArray())
    }
}

function Convert-ArchiveCsvFieldsToXlsx {
    param(
        [AllowNull()]
        [AllowEmptyString()]
        [AllowEmptyCollection()]
        $Fields,

        [Parameter(Mandatory = $true)]
        [object]$Config
    )

    $src = Get-NomenclatureFieldArray -Values $Fields
    $out = New-Object string[] $script:NomenclatureInputColumnCount
    for ($i = 0; $i -lt $out.Length; $i++) {
        $out[$i] = ''
    }

    foreach ($pair in @($Config.ArchiveKeyPairs)) {
        $xlsxIndex = [int]$pair.Xlsx - 1
        $csvIndex = [int]$pair.Csv - 1
        if ($xlsxIndex -lt 0 -or $xlsxIndex -ge $out.Length) {
            continue
        }
        if ($csvIndex -ge 0 -and $csvIndex -lt $src.Count -and $null -ne $src[$csvIndex]) {
            $out[$xlsxIndex] = ConvertTo-NomenclatureCanonicalCompareText -Value ([string]$src[$csvIndex])
        }
    }

    $qtyXlsx = [int]$Config.ArchiveQuantityXlsxIndex
    $qtyCsv = [int]$Config.ArchiveQuantityCsvIndex
    if ($qtyXlsx -ge 0 -and $qtyXlsx -lt $out.Length -and $qtyCsv -ge 0 -and $qtyCsv -lt $src.Count -and $null -ne $src[$qtyCsv]) {
        $out[$qtyXlsx] = ConvertTo-NomenclatureCanonicalCompareText -Value ([string]$src[$qtyCsv])
    }

    return ,$out
}

function Get-NomenclatureSecPosValue {
    param(
        [AllowNull()]
        [AllowEmptyString()]
        [AllowEmptyCollection()]
        $Fields
    )

    $section = ''
    $poste = ''
    $arr = Get-NomenclatureFieldArray -Values $Fields
    if ($arr.Count -gt 0 -and $null -ne $arr[0]) {
        $section = ([string]$arr[0]).Trim()
    }
    if ($arr.Count -gt 1 -and $null -ne $arr[1]) {
        $poste = ([string]$arr[1]).Trim()
    }
    if ([string]::IsNullOrWhiteSpace($section)) {
        return ''
    }

    $suffix = $poste
    $number = 0
    if ([int]::TryParse($poste, [ref]$number) -and $number -ge 0) {
        $suffix = $number.ToString('00')
    }
    elseif ([string]::IsNullOrWhiteSpace($poste)) {
        $suffix = '00'
    }

    return ($section + '_' + $suffix)
}

function Update-NomenclatureTableMatchKeys {
    param(
        [Parameter(Mandatory = $true)]
        [object]$Table,

        [Parameter(Mandatory = $true)]
        [int[]]$KeyIndexes
    )

    foreach ($row in $Table.Rows) {
        $row.Fields = Get-NomenclatureFieldArray -Values $row.Fields
        $row.MatchKey = Get-NomenclatureMatchKey -Fields $row.Fields -KeyIndexes $KeyIndexes
    }
}

function Get-NomenclatureMatchKey {
    param(
        [AllowNull()]
        [AllowEmptyString()]
        [AllowEmptyCollection()]
        $Fields,

        [int[]]$KeyIndexes
    )

    $indexes = $script:NomenclatureKeyColumnIndexes
    if ($null -ne $KeyIndexes -and @($KeyIndexes).Count -gt 0) {
        $indexes = @($KeyIndexes)
    }

    $needed = 1
    foreach ($index in $indexes) {
        if (($index + 1) -gt $needed) {
            $needed = $index + 1
        }
    }
    $fieldArr = Get-NomenclatureFieldArray -Values $Fields -MinimumCount $needed

    $keyParts = foreach ($index in $indexes) {
        ConvertTo-NomenclatureCanonicalCompareText -Value $fieldArr[$index]
    }

    return ($keyParts -join [char]0x1F)
}

function ConvertTo-NomenclatureQuantityNumber {
    param(
        [string]$Value,
        [ref]$Number
    )

    $Number.Value = 0.0
    if ($null -eq $Value) {
        return $false
    }

    $normalized = $Value.Trim().Replace([char]0x00A0, ' ').Replace([char]0x202F, ' ')
    if ($normalized.Length -eq 0) {
        return $false
    }
    $normalized = $normalized.Replace(' ', '')

    $lastComma = $normalized.LastIndexOf([char]',')
    $lastDot = $normalized.LastIndexOf([char]'.')
    if ($lastComma -ge 0 -and $lastDot -ge 0) {
        if ($lastComma -gt $lastDot) {
            $normalized = $normalized.Replace('.', '').Replace(',', '.')
        }
        else {
            $normalized = $normalized.Replace(',', '')
        }
    }
    elseif ($lastComma -ge 0) {
        $normalized = $normalized.Replace(',', '.')
    }

    $parsed = 0.0
    $ok = [double]::TryParse(
        $normalized,
        [System.Globalization.NumberStyles]::Float,
        [System.Globalization.CultureInfo]::InvariantCulture,
        [ref]$parsed
    )
    if (-not $ok) {
        return $false
    }

    $Number.Value = $parsed
    return $true
}

function Test-NomenclatureQuantitiesEqual {
    param(
        [string]$Left,
        [string]$Right
    )

    $leftTrimmed = if ($null -eq $Left) { '' } else { $Left.Trim() }
    $rightTrimmed = if ($null -eq $Right) { '' } else { $Right.Trim() }

    if ($leftTrimmed -eq $rightTrimmed) {
        return $true
    }

    $leftNumber = 0.0
    $rightNumber = 0.0
    $leftIsNumber = ConvertTo-NomenclatureQuantityNumber -Value $leftTrimmed -Number ([ref]$leftNumber)
    $rightIsNumber = ConvertTo-NomenclatureQuantityNumber -Value $rightTrimmed -Number ([ref]$rightNumber)

    if ($leftIsNumber -and $rightIsNumber) {
        return [Math]::Abs($leftNumber - $rightNumber) -lt 0.0000001
    }

    return $false
}

function Get-NomenclatureSortKey {
    param(
        [AllowNull()]
        [AllowEmptyString()]
        [AllowEmptyCollection()]
        $Fields
    )

    $fieldArr = Get-NomenclatureFieldArray -Values $Fields
    $sortParts = foreach ($index in $script:NomenclatureSortColumnIndexes) {
        if ($index -lt $fieldArr.Count) {
            ConvertTo-NomenclatureCanonicalCompareText -Value $fieldArr[$index]
        }
        else {
            ''
        }
    }

    return ($sortParts -join [char]0x1F)
}

function Import-XlsxSheetAsRows {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Path,

        [int]$ExpectedColumnCount = 20,

        [bool]$HasHeader = $true,

        [string]$SourceLabel = 'Fichier',

        [switch]$PreferFormula,

        [scriptblock]$ProgressCallback
    )

    if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) {
        throw "$SourceLabel introuvable : $Path"
    }

    $extension = [System.IO.Path]::GetExtension($Path).ToLowerInvariant()
    if ($extension -notin @('.xlsx', '.xlsm')) {
        throw "$SourceLabel : format non supporté ($extension). Utilisez un fichier .xlsx (OpenXML)."
    }

    $warnings = New-Object System.Collections.Generic.List[string]
    $messages = New-Object System.Collections.Generic.List[string]
    $rows = New-Object System.Collections.Generic.List[object]
    $header = $null
    $sectionIndex = 0
    try {
        $sectionIndex = [int](Get-CompareConfig).ArchiveSectionXlsxIndex
    }
    catch {
        $sectionIndex = 0
    }

    Invoke-CleanupProgress -Callback $ProgressCallback -Message ("$SourceLabel : lecture en memoire...")
    $allRows = Import-XlsxWorkbookToMemory -Path $Path -ExpectedColumnCount $ExpectedColumnCount `
        -PreferFormula:$PreferFormula -ProgressCallback $ProgressCallback
    if ($allRows.Count -eq 0) {
        throw "$SourceLabel : la feuille est vide."
    }

    $dataStartIndex = 0
    if ($HasHeader) {
        $headerRaw = $allRows[0]
        $header = Normalize-CsvFields -Fields $headerRaw -ExpectedColumnCount $ExpectedColumnCount
        $dataStartIndex = 1
    }

    $skippedNoSection = 0
    $noSectionRows = New-Object System.Collections.Generic.List[object]
    for ($i = $dataStartIndex; $i -lt $allRows.Count; $i++) {
        $rowRaw = $allRows[$i]
        $fields = Normalize-CsvFields -Fields $rowRaw -ExpectedColumnCount $ExpectedColumnCount
        if (Test-NomenclatureSectionBlank -Fields $fields -ColumnIndex $sectionIndex) {
            $skippedNoSection++
            [void]$noSectionRows.Add([PSCustomObject]@{
                LineNumber = $i + 1
                Fields     = $fields
            })
            continue
        }
        [void]$rows.Add([PSCustomObject]@{
            LineNumber = $i + 1
            Fields     = $fields
        })
    }
    if ($skippedNoSection -gt 0) {
        [void]$messages.Add("$SourceLabel : $skippedNoSection ligne(s) sans Section ignoree(s) (col. $($sectionIndex + 1)).")
    }

    return [PSCustomObject]@{
        Header        = $header
        Rows          = $rows
        NoSectionRows = $noSectionRows
        Warnings      = @($warnings.ToArray())
        Messages      = @($messages.ToArray())
    }
}

function Import-CsvSheetAsRows {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Path,

        [int]$ExpectedColumnCount = 20,

        [bool]$HasHeader = $true,

        [string]$SourceLabel = 'Fichier',

        [scriptblock]$ProgressCallback
    )

    if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) {
        throw "$SourceLabel introuvable : $Path"
    }

    $extension = [System.IO.Path]::GetExtension($Path).ToLowerInvariant()
    if ($extension -ne '.csv') {
        throw "$SourceLabel : format non supporté ($extension). Utilisez un fichier .csv."
    }

    $warnings = New-Object System.Collections.Generic.List[string]
    $messages = New-Object System.Collections.Generic.List[string]
    $rows = New-Object System.Collections.Generic.List[object]
    $header = $null

    Invoke-CleanupProgress -Callback $ProgressCallback -Message ("$SourceLabel : lecture CSV...")
    $csvRead = Read-CsvFileLines -Path $Path
    $configuredDelimiter = 'auto'
    try {
        $configuredDelimiter = [string](Get-CompareConfig).ArchiveCsvDelimiter
    }
    catch {
        $configuredDelimiter = 'auto'
    }
    $csvDelimiter = Resolve-CompareCsvDelimiter -Lines $csvRead.Lines -Configured $configuredDelimiter
    $encodingLabel = Get-CompareCsvEncodingLabel -Encoding $csvRead.Encoding
    $delimiterLabel = if ([int]$csvDelimiter -eq 9) { 'tabulation' } else { [string]$csvDelimiter }
    [void]$messages.Add("$SourceLabel : CSV $encodingLabel, separateur $delimiterLabel.")
    $rawLines = @($csvRead.Lines)
    while ($rawLines.Count -gt 0 -and [string]::IsNullOrEmpty($rawLines[$rawLines.Count - 1])) {
        if ($rawLines.Count -eq 1) {
            $rawLines = @()
        }
        else {
            $rawLines = $rawLines[0..($rawLines.Count - 2)]
        }
    }
    if ($rawLines.Count -eq 0) {
        throw "$SourceLabel : le fichier CSV est vide."
    }

    $parsed = New-Object System.Collections.Generic.List[object]
    foreach ($line in $rawLines) {
        if ([string]::IsNullOrWhiteSpace($line)) {
            continue
        }
        $fields = Normalize-CsvFields -Fields (Split-DelimitedCsvLine -Line $line -Delimiter $csvDelimiter) `
            -ExpectedColumnCount $ExpectedColumnCount
        [void]$parsed.Add($fields)
    }
    if ($parsed.Count -eq 0) {
        throw "$SourceLabel : le fichier CSV est vide."
    }

    $dataStartIndex = 0
    if ($HasHeader) {
        $header = $parsed[0]
        $dataStartIndex = 1
    }

    for ($i = $dataStartIndex; $i -lt $parsed.Count; $i++) {
        if (Test-NomenclatureFieldsBlank -Fields $parsed[$i]) {
            continue
        }
        [void]$rows.Add([PSCustomObject]@{
            LineNumber = $i + 1
            Fields     = $parsed[$i]
        })
    }

    return [PSCustomObject]@{
        Header   = $header
        Rows     = $rows
        Warnings = @($warnings.ToArray())
        Messages = @($messages.ToArray())
    }
}

function ConvertTo-ExcelColumnName {
    param([int]$Index)

    $name = ''
    $number = $Index
    while ($number -gt 0) {
        $number--
        $name = [char](65 + ($number % 26)) + $name
        $number = [int][Math]::Floor($number / 26)
    }
    return $name
}

function Test-EvolPlanNumberText {
    param([AllowNull()][string]$Value)

    if ([string]::IsNullOrEmpty($Value)) {
        return $false
    }
    return $Value -match '^(?:0|-?[1-9][0-9]{0,14})(?:\.[0-9]+)?$'
}

function ConvertTo-OpenXmlText {
    param([AllowNull()][string]$Value)

    if ([string]::IsNullOrEmpty($Value)) {
        return ''
    }
    $escaped = [System.Security.SecurityElement]::Escape($Value)
    if ($null -eq $escaped) {
        return ''
    }
    return $escaped
}

function Test-ExportHyperlinkFormula {
    param([AllowNull()][string]$Value)

    if ([string]::IsNullOrEmpty($Value)) {
        return $false
    }
    return $Value -match '^=\s*(?:HYPERLINK|LIEN_HYPERTEXTE)\s*\('
}

# Formule stockee dans le fichier : nom anglais HYPERLINK et separateur virgule.
# Excel l'affiche ensuite dans la langue de l'utilisateur (LIEN_HYPERTEXTE et point-virgule en francais).
function ConvertTo-OpenXmlHyperlinkFormulaBody {
    param([Parameter(Mandatory = $true)][string]$Value)

    $text = $Value.Trim()
    if ($text.StartsWith('=')) {
        $text = $text.Substring(1).TrimStart()
    }
    $open = $text.IndexOf('(')
    if ($open -lt 0) {
        return $text
    }
    $builder = New-Object System.Text.StringBuilder
    [void]$builder.Append('HYPERLINK')
    $inQuote = $false
    for ($index = $open; $index -lt $text.Length; $index++) {
        $char = $text[$index]
        if ($char -eq '"') {
            [void]$builder.Append($char)
            if ($inQuote -and ($index + 1) -lt $text.Length -and $text[$index + 1] -eq '"') {
                [void]$builder.Append('"')
                $index++
            }
            else {
                $inQuote = -not $inQuote
            }
            continue
        }
        if (-not $inQuote -and $char -eq ';') {
            [void]$builder.Append(',')
            continue
        }
        [void]$builder.Append($char)
    }
    return $builder.ToString()
}

function Get-HyperlinkCachedText {
    param([AllowNull()][string]$FormulaBody)

    if ([string]::IsNullOrEmpty($FormulaBody)) {
        return ''
    }
    $quotes = New-Object System.Collections.Generic.List[string]
    $index = 0
    while ($index -lt $FormulaBody.Length) {
        if ($FormulaBody[$index] -ne '"') {
            $index++
            continue
        }
        $index++
        $builder = New-Object System.Text.StringBuilder
        while ($index -lt $FormulaBody.Length) {
            if ($FormulaBody[$index] -eq '"') {
                if (($index + 1) -lt $FormulaBody.Length -and $FormulaBody[$index + 1] -eq '"') {
                    [void]$builder.Append('"')
                    $index += 2
                    continue
                }
                break
            }
            [void]$builder.Append($FormulaBody[$index])
            $index++
        }
        $index++
        [void]$quotes.Add($builder.ToString())
    }
    if ($quotes.Count -ge 2 -and -not [string]::IsNullOrEmpty($quotes[1])) {
        return $quotes[1]
    }
    if ($quotes.Count -ge 1 -and -not [string]::IsNullOrEmpty($quotes[0])) {
        return $quotes[0]
    }
    return $FormulaBody
}

function Read-ZipEntryText {
    param(
        $Zip,
        [string]$EntryPath
    )

    $entry = $Zip.GetEntry($EntryPath)
    if ($null -eq $entry) {
        return $null
    }
    $stream = $entry.Open()
    $reader = New-Object System.IO.StreamReader($stream, (New-Object System.Text.UTF8Encoding $false), $true)
    try {
        return $reader.ReadToEnd()
    }
    finally {
        $reader.Dispose()
    }
}

function Write-ZipEntryText {
    param(
        $Zip,
        [string]$EntryPath,
        [string]$Text
    )

    $existing = $Zip.GetEntry($EntryPath)
    if ($null -ne $existing) {
        $existing.Delete()
    }
    $entry = $Zip.CreateEntry($EntryPath)
    $stream = $entry.Open()
    $writer = New-Object System.IO.StreamWriter($stream, (New-Object System.Text.UTF8Encoding $false))
    try {
        $writer.Write($Text)
    }
    finally {
        $writer.Dispose()
    }
}

function Get-XlsxSheetMap {
    param($Zip)

    $workbook = Read-ZipEntryText -Zip $Zip -EntryPath 'xl/workbook.xml'
    $rels = Read-ZipEntryText -Zip $Zip -EntryPath 'xl/_rels/workbook.xml.rels'
    if ([string]::IsNullOrEmpty($workbook) -or [string]::IsNullOrEmpty($rels)) {
        throw 'Classeur modèle illisible.'
    }
    $targets = @{}
    foreach ($rel in [regex]::Matches($rels, '<Relationship [^>]+>')) {
        $tag = $rel.Value
        $idMatch = [regex]::Match($tag, 'Id="([^"]+)"')
        $targetMatch = [regex]::Match($tag, 'Target="([^"]+)"')
        $typeMatch = [regex]::Match($tag, 'Type="([^"]+)"')
        if (-not $idMatch.Success -or -not $targetMatch.Success) {
            continue
        }
        if ($typeMatch.Success -and $typeMatch.Groups[1].Value -notmatch '/worksheet$') {
            continue
        }
        $target = $targetMatch.Groups[1].Value.Replace('\', '/')
        if ($target.StartsWith('/')) {
            $target = $target.TrimStart('/')
        }
        elseif (-not $target.StartsWith('xl/')) {
            $target = 'xl/' + $target.TrimStart('./')
        }
        $targets[$idMatch.Groups[1].Value] = $target
    }
    $sheets = New-Object System.Collections.Generic.List[object]
    foreach ($sheet in [regex]::Matches($workbook, '<sheet [^>]+>')) {
        $tag = $sheet.Value
        $nameMatch = [regex]::Match($tag, 'name="([^"]+)"')
        $idMatch = [regex]::Match($tag, 'r:id="([^"]+)"')
        $sheetIdMatch = [regex]::Match($tag, 'sheetId="([^"]+)"')
        if (-not $nameMatch.Success -or -not $idMatch.Success) {
            continue
        }
        $rid = $idMatch.Groups[1].Value
        if (-not $targets.ContainsKey($rid)) {
            continue
        }
        $sheetId = 0
        if ($sheetIdMatch.Success) {
            $sheetId = [int]$sheetIdMatch.Groups[1].Value
        }
        [void]$sheets.Add([PSCustomObject]@{
            Name    = $nameMatch.Groups[1].Value
            RelId   = $rid
            Path    = [string]$targets[$rid]
            SheetId = $sheetId
        })
    }
    return [PSCustomObject]@{
        Workbook = $workbook
        Rels     = $rels
        Sheets   = $sheets
    }
}

function Set-WorksheetInlineCell {
    param(
        [string]$Xml,
        [string]$CellRef,
        [string]$Text
    )

    $escaped = ConvertTo-OpenXmlText -Value $Text
    $pattern = '(?s)<c r="' + [regex]::Escape($CellRef) + '"([^>/]*)(?:/>|>(.*?)</c>)'
    $match = [regex]::Match($Xml, $pattern)
    $cell = ''
    if ($match.Success) {
        $attrs = [regex]::Replace($match.Groups[1].Value, '\s+t="[^"]*"', '')
        $cell = '<c r="' + $CellRef + '"' + $attrs + ' t="inlineStr"><is><t xml:space="preserve">' + $escaped + '</t></is></c>'
        return $Xml.Remove($match.Index, $match.Length).Insert($match.Index, $cell)
    }

    $rowNumber = [regex]::Match($CellRef, '\d+').Value
    $cell = '<c r="' + $CellRef + '" t="inlineStr"><is><t xml:space="preserve">' + $escaped + '</t></is></c>'
    $rowPattern = '(?s)(<row r="' + $rowNumber + '"[^>]*>)(.*?)(</row>)'
    $row = [regex]::Match($Xml, $rowPattern)
    if ($row.Success) {
        $updated = $row.Groups[1].Value + $row.Groups[2].Value + $cell + $row.Groups[3].Value
        return $Xml.Remove($row.Index, $row.Length).Insert($row.Index, $updated)
    }
    if ($Xml.Contains('</sheetData>')) {
        return $Xml.Replace('</sheetData>', ('<row r="' + $rowNumber + '">' + $cell + '</row></sheetData>'))
    }
    return $Xml
}

function New-ExportSheetXml {
    param(
        [System.Collections.Generic.List[object]]$Grid,
        [int]$ColumnCount
    )

    $sheet = New-Object System.Text.StringBuilder
    [void]$sheet.Append('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>')
    [void]$sheet.Append('<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>')
    $rowNumber = 0
    foreach ($fields in $Grid) {
        $rowNumber++
        [void]$sheet.Append('<row r="')
        [void]$sheet.Append($rowNumber)
        [void]$sheet.Append('">')
        for ($column = 0; $column -lt $ColumnCount; $column++) {
            $value = ''
            if ($null -ne $fields -and $column -lt $fields.Count -and $null -ne $fields[$column]) {
                $value = [string]$fields[$column]
            }
            if ([string]::IsNullOrEmpty($value)) {
                continue
            }
            $cellRef = (ConvertTo-ExcelColumnName -Index ($column + 1)) + $rowNumber
            if (Test-ExportHyperlinkFormula -Value $value) {
                $formulaBody = ConvertTo-OpenXmlHyperlinkFormulaBody -Value $value
                [void]$sheet.Append('<c r="')
                [void]$sheet.Append($cellRef)
                [void]$sheet.Append('" t="str"><f>')
                [void]$sheet.Append((ConvertTo-OpenXmlText -Value $formulaBody))
                [void]$sheet.Append('</f><v>')
                [void]$sheet.Append((ConvertTo-OpenXmlText -Value (Get-HyperlinkCachedText -FormulaBody $formulaBody)))
                [void]$sheet.Append('</v></c>')
            }
            elseif (Test-EvolPlanNumberText -Value $value) {
                [void]$sheet.Append('<c r="')
                [void]$sheet.Append($cellRef)
                [void]$sheet.Append('"><v>')
                [void]$sheet.Append($value)
                [void]$sheet.Append('</v></c>')
            }
            else {
                [void]$sheet.Append('<c r="')
                [void]$sheet.Append($cellRef)
                [void]$sheet.Append('" t="inlineStr"><is><t xml:space="preserve">')
                [void]$sheet.Append((ConvertTo-OpenXmlText -Value $value))
                [void]$sheet.Append('</t></is></c>')
            }
        }
        [void]$sheet.Append('</row>')
    }
    [void]$sheet.Append('</sheetData></worksheet>')
    return $sheet.ToString()
}

function New-NomenclatureOutputGrid {
    param(
        [string[]]$Header,
        [object[]]$Rows,
        [int]$ColumnCount
    )

    $grid = New-Object System.Collections.Generic.List[object]
    if ($null -ne $Header -and $Header.Count -gt 0) {
        [void]$grid.Add((Normalize-CsvFields -Fields $Header -ExpectedColumnCount $ColumnCount))
    }
    foreach ($row in @($Rows)) {
        $fields = $null
        if ($row -is [string[]]) {
            $fields = $row
        }
        elseif ($null -ne $row -and $null -ne $row.PSObject -and $null -ne $row.PSObject.Properties['Fields']) {
            $fields = $row.Fields
        }
        else {
            $fields = @($row)
        }
        if (Test-NomenclatureFieldsBlank -Fields $fields) {
            continue
        }
        $sectionIndex = 0
        try {
            $sectionIndex = [int](Get-CompareConfig).ArchiveSectionXlsxIndex
        }
        catch {
            $sectionIndex = 0
        }
        if (Test-NomenclatureSectionBlank -Fields $fields -ColumnIndex $sectionIndex) {
            continue
        }
        [void]$grid.Add((Normalize-CsvFields -Fields ([string[]]$fields) -ExpectedColumnCount $ColumnCount))
    }
    Write-Output -NoEnumerate $grid
}

function Export-EvolPlanModel {
    param(
        [Parameter(Mandatory = $true)]
        [string]$ModelPath,

        [Parameter(Mandatory = $true)]
        [string]$DestinationPath,

        [string]$OldMarket,

        [string]$NewMarket,

        [string]$ConstitName,

        [string[]]$Header,

        [object[]]$Rows,

        [int]$ColumnCount,

        [scriptblock]$ProgressCallback
    )

    if (-not (Test-Path -LiteralPath $ModelPath -PathType Leaf)) {
        throw "Fichier modèle EvolPlan introuvable : $ModelPath"
    }
    $grid = New-NomenclatureOutputGrid -Header $Header -Rows $Rows -ColumnCount $ColumnCount
    $sheetXml = New-ExportSheetXml -Grid $grid -ColumnCount $ColumnCount
    $temp = Join-Path ([System.IO.Path]::GetTempPath()) ('evolplan-' + [guid]::NewGuid().ToString('n') + '.xlsm')
    Copy-Item -LiteralPath $ModelPath -Destination $temp -Force
    Add-Type -AssemblyName System.IO.Compression
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $zip = [System.IO.Compression.ZipFile]::Open($temp, [System.IO.Compression.ZipArchiveMode]::Update)
    try {
        $map = Get-XlsxSheetMap -Zip $zip
        $evol = $null
        $export = $null
        foreach ($sheet in $map.Sheets) {
            if ($sheet.Name.Equals('EvolPlans', [System.StringComparison]::OrdinalIgnoreCase)) {
                $evol = $sheet
            }
            elseif ($sheet.Name.Equals('exportFICCON_R', [System.StringComparison]::OrdinalIgnoreCase)) {
                $export = $sheet
            }
        }
        if ($null -eq $evol) {
            throw 'Onglet EvolPlans introuvable dans le fichier modèle.'
        }
        $evolXml = Read-ZipEntryText -Zip $zip -EntryPath $evol.Path
        $evolXml = Set-WorksheetInlineCell -Xml $evolXml -CellRef 'B1' -Text $OldMarket
        $evolXml = Set-WorksheetInlineCell -Xml $evolXml -CellRef 'B2' -Text $NewMarket
        $evolXml = Set-WorksheetInlineCell -Xml $evolXml -CellRef 'B3' -Text $ConstitName
        Write-ZipEntryText -Zip $zip -EntryPath $evol.Path -Text $evolXml

        if ($null -eq $export) {
            $maxSheet = 0
            $maxRel = 0
            $maxSheetId = 0
            foreach ($relId in [regex]::Matches($map.Rels, 'Id="rId(\d+)"')) {
                $relNumber = [int]$relId.Groups[1].Value
                if ($relNumber -gt $maxRel) {
                    $maxRel = $relNumber
                }
            }
            foreach ($sheet in $map.Sheets) {
                $fileMatch = [regex]::Match($sheet.Path, 'sheet(\d+)\.xml$')
                if ($fileMatch.Success -and [int]$fileMatch.Groups[1].Value -gt $maxSheet) {
                    $maxSheet = [int]$fileMatch.Groups[1].Value
                }
                if ([int]$sheet.SheetId -gt $maxSheetId) {
                    $maxSheetId = [int]$sheet.SheetId
                }
            }
            $newSheetNumber = $maxSheet + 1
            $newRel = 'rId' + ($maxRel + 1)
            $newPath = 'xl/worksheets/sheet' + $newSheetNumber + '.xml'
            $workbook = $map.Workbook.Replace('</sheets>', ('<sheet name="exportFICCON_R" sheetId="' + ($maxSheetId + 1) + '" r:id="' + $newRel + '"/></sheets>'))
            $rels = $map.Rels.Replace('</Relationships>', ('<Relationship Id="' + $newRel + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet' + $newSheetNumber + '.xml"/></Relationships>'))
            $content = Read-ZipEntryText -Zip $zip -EntryPath '[Content_Types].xml'
            $content = $content.Replace('</Types>', ('<Override PartName="/xl/worksheets/sheet' + $newSheetNumber + '.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>'))
            Write-ZipEntryText -Zip $zip -EntryPath 'xl/workbook.xml' -Text $workbook
            Write-ZipEntryText -Zip $zip -EntryPath 'xl/_rels/workbook.xml.rels' -Text $rels
            Write-ZipEntryText -Zip $zip -EntryPath '[Content_Types].xml' -Text $content
            Write-ZipEntryText -Zip $zip -EntryPath $newPath -Text $sheetXml
        }
        else {
            Write-ZipEntryText -Zip $zip -EntryPath $export.Path -Text $sheetXml
        }
    }
    finally {
        $zip.Dispose()
    }

    $directory = Split-Path -Parent $DestinationPath
    if (-not [string]::IsNullOrEmpty($directory) -and -not (Test-Path -LiteralPath $directory)) {
        New-Item -ItemType Directory -Path $directory -Force | Out-Null
    }
    if (Test-Path -LiteralPath $DestinationPath) {
        Remove-Item -LiteralPath $DestinationPath -Force
    }
    Move-Item -LiteralPath $temp -Destination $DestinationPath
    Invoke-CleanupProgress -Callback $ProgressCallback -Message ("Modèle EvolPlan écrit : {0}" -f $DestinationPath)
}

function Export-XlsxSheetFromRows {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Path,

        [string[]]$Header,

        [object[]]$Rows,

        [int]$ColumnCount,

        [scriptblock]$ProgressCallback,

        [AllowNull()]
        [string[]]$SecondHeader = $null,

        [AllowNull()]
        $SecondRows = $null,

        [int]$SecondColumnCount = 14
    )

    $grid = New-Object System.Collections.Generic.List[object]
    if ($null -ne $Header -and $Header.Count -gt 0) {
        [void]$grid.Add((Normalize-CsvFields -Fields $Header -ExpectedColumnCount $ColumnCount))
    }

    foreach ($row in @($Rows)) {
        $fields = $null
        if ($row -is [string[]]) {
            $fields = $row
        }
        elseif ($null -ne $row -and $null -ne $row.PSObject -and $null -ne $row.PSObject.Properties['Fields']) {
            $fields = $row.Fields
        }
        else {
            $fields = @($row)
        }
        if (Test-NomenclatureFieldsBlank -Fields $fields) {
            continue
        }
        $sectionIndex = 0
        try {
            $sectionIndex = [int](Get-CompareConfig).ArchiveSectionXlsxIndex
        }
        catch {
            $sectionIndex = 0
        }
        if (Test-NomenclatureSectionBlank -Fields $fields -ColumnIndex $sectionIndex) {
            continue
        }
        [void]$grid.Add((Normalize-CsvFields -Fields ([string[]]$fields) -ExpectedColumnCount $ColumnCount))
    }

    if ($null -eq $SecondHeader) {
        Export-XlsxWorkbookFromMemory -Path $Path -Rows $grid -ExpectedColumnCount $ColumnCount -ProgressCallback $ProgressCallback
        return
    }

    $grid2 = New-Object System.Collections.Generic.List[object]
    [void]$grid2.Add((Normalize-CsvFields -Fields $SecondHeader -ExpectedColumnCount $SecondColumnCount))
    foreach ($secondRow in $SecondRows) {
        if ($null -eq $secondRow) {
            continue
        }
        $secondFields = [string[]]$secondRow
        $blank = $true
        foreach ($value in $secondFields) {
            if (-not [string]::IsNullOrWhiteSpace($value)) {
                $blank = $false
                break
            }
        }
        if ($blank) {
            continue
        }
        [void]$grid2.Add((Normalize-CsvFields -Fields $secondFields -ExpectedColumnCount $SecondColumnCount))
    }

    $directory = Split-Path -Parent $Path
    if (-not [string]::IsNullOrEmpty($directory) -and -not (Test-Path -LiteralPath $directory)) {
        New-Item -ItemType Directory -Path $directory -Force | Out-Null
    }
    Invoke-CleanupProgress -Callback $ProgressCallback -Message 'Ecriture Excel en memoire...'
    $bytes = [Nono.XlsxMemoryIO]::WriteTwoSheets('Sheet1', $grid, [int]$ColumnCount, 'INDICE_PLAN', $grid2, [int]$SecondColumnCount)
    if (Test-Path -LiteralPath $Path) {
        Remove-Item -LiteralPath $Path -Force
    }
    [System.IO.File]::WriteAllBytes($Path, $bytes)
    Invoke-CleanupProgress -Callback $ProgressCallback -Message ("Fichier ecrit ({0} Ko)." -f ([int]([Math]::Round(([double]$bytes.Length) / 1024.0))))
}

function Import-NomenclatureTable {
    param(
        [string]$Path,
        [bool]$HasHeader,
        [string]$SourceLabel,
        [scriptblock]$ProgressCallback
    )

    $extension = [System.IO.Path]::GetExtension($Path).ToLowerInvariant()
    if ($extension -eq '.csv') {
        $csvColumnCount = [int]$script:NomenclatureInputColumnCount
        try {
            $cfgMax = [int](Get-CompareConfig).MaxCsvColumn
            if ($cfgMax -gt $csvColumnCount) {
                $csvColumnCount = $cfgMax
            }
        }
        catch {
        }
        $import = Import-CsvSheetAsRows -Path $Path -ExpectedColumnCount $csvColumnCount `
            -HasHeader $HasHeader -SourceLabel $SourceLabel -ProgressCallback $ProgressCallback
    }
    else {
        $import = Import-XlsxSheetAsRows -Path $Path -ExpectedColumnCount $script:NomenclatureInputColumnCount `
            -HasHeader $HasHeader -SourceLabel $SourceLabel -PreferFormula -ProgressCallback $ProgressCallback
    }

    $rows = New-Object System.Collections.Generic.List[object]
    foreach ($row in $import.Rows) {
        $fieldArr = Get-NomenclatureFieldArray -Values $row.Fields
        if (Test-NomenclatureFieldsBlank -Fields $fieldArr) {
            continue
        }
        [void]$rows.Add([PSCustomObject]@{
            SourceLabel = $SourceLabel
            LineNumber  = $row.LineNumber
            Fields      = $fieldArr
            MatchKey    = Get-NomenclatureMatchKey -Fields $fieldArr
        })
    }

    $importMessages = @()
    if ($null -ne $import.PSObject.Properties['Messages'] -and $null -ne $import.Messages) {
        $importMessages = @($import.Messages)
    }

    # Lignes sans Section ecartees a la lecture xlsx (reprises par boost_export pour la base Cycle / Plans)
    $noSectionRows = @()
    if ($null -ne $import.PSObject.Properties['NoSectionRows'] -and $null -ne $import.NoSectionRows) {
        $noSectionRows = $import.NoSectionRows
    }

    return [PSCustomObject]@{
        Header        = $import.Header
        Rows          = $rows
        NoSectionRows = $noSectionRows
        Warnings      = @($import.Warnings)
        Messages      = $importMessages
    }
}

function Clear-NomenclatureDiscardColumn {
    param(
        [Parameter(Mandatory = $true)]
        [object]$Table
    )

    foreach ($row in $Table.Rows) {
        $row.Fields[$script:NomenclatureDiscardColumnIndex] = ''
    }
}

function New-NomenclatureOutputRow {
    param(
        [AllowNull()]
        [AllowEmptyString()]
        [AllowEmptyCollection()]
        $SourceFields,
        [string]$PmValue,
        [string]$Qt1Value,

        [switch]$FillSecPos
    )

    $outputFields = New-Object string[] $script:NomenclatureOutputColumnCount
    for ($i = 0; $i -lt $script:NomenclatureOutputColumnCount; $i++) {
        $outputFields[$i] = ''
    }

    $src = Get-NomenclatureFieldArray -Values $SourceFields
    $copyCount = $script:NomenclatureCopiedColumnCount
    if ($copyCount -gt $src.Count) {
        $copyCount = $src.Count
    }
    for ($i = 0; $i -lt $copyCount; $i++) {
        if ($null -ne $src[$i]) {
            $outputFields[$i] = [string]$src[$i]
        }
    }

    if ($FillSecPos) {
        $outputFields[$script:NomenclatureDiscardColumnIndex] = Get-NomenclatureSecPosValue -Fields $outputFields
    }

    $outputFields[$script:NomenclaturePmColumnIndex] = if ($null -eq $PmValue) { '' } else { [string]$PmValue }
    $outputFields[$script:NomenclatureQt1ColumnIndex] = if ($null -eq $Qt1Value) { '' } else { [string]$Qt1Value }
    Write-Output -NoEnumerate $outputFields
}

function Get-NomenclatureInputPathList {
    param(
        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [string[]]$Paths,

        [Parameter(Mandatory = $true)]
        [string]$SourceLabel
    )

    $list = @(
        @($Paths) |
            Where-Object { -not [string]::IsNullOrWhiteSpace($_) } |
            ForEach-Object { $_.Trim() }
    )

    if ($list.Count -lt 1) {
        throw "$SourceLabel : au moins un fichier est requis."
    }

    if ($list.Count -gt 2) {
        throw "$SourceLabel : deux fichiers maximum."
    }

    $resolved = New-Object System.Collections.Generic.List[string]
    foreach ($path in $list) {
        if (-not (Test-Path -LiteralPath $path -PathType Leaf)) {
            throw "$SourceLabel introuvable : $path"
        }
        [void]$resolved.Add((Resolve-Path -LiteralPath $path).Path)
    }

    return @($resolved.ToArray())
}

function Merge-NomenclatureInputFiles {
    param(
        [Parameter(Mandatory = $true)]
        [string[]]$Paths,

        [Parameter(Mandatory = $true)]
        [string]$SourceLabel,

        [bool]$HasHeader = $true,

        [scriptblock]$ProgressCallback
    )

    $messages = New-Object System.Collections.Generic.List[string]
    $warnings = New-Object System.Collections.Generic.List[string]

    if ($Paths.Count -eq 1) {
        $table = Import-NomenclatureTable -Path $Paths[0] -HasHeader $HasHeader -SourceLabel $SourceLabel -ProgressCallback $ProgressCallback
        $tableMessages = @()
        if ($null -ne $table.PSObject.Properties['Messages'] -and $null -ne $table.Messages) {
            $tableMessages = @($table.Messages)
        }
        return [PSCustomObject]@{
            Table    = $table
            Messages = $tableMessages
            Warnings = @($table.Warnings)
        }
    }

    $allRows = New-Object System.Collections.Generic.List[object]
    $allNoSection = New-Object System.Collections.Generic.List[object]
    $header = $null

    for ($i = 0; $i -lt $Paths.Count; $i++) {
        $fileLabel = "$SourceLabel fichier $($i + 1)"
        Invoke-CleanupProgress -Callback $ProgressCallback -Message ("Fusion $fileLabel...")
        $import = Import-NomenclatureTable -Path $Paths[$i] -HasHeader $HasHeader -SourceLabel $fileLabel -ProgressCallback $ProgressCallback

        foreach ($warning in @($import.Warnings)) {
            [void]$warnings.Add($warning)
        }
        if ($null -ne $import.PSObject.Properties['Messages'] -and $null -ne $import.Messages) {
            foreach ($message in @($import.Messages)) {
                [void]$messages.Add($message)
            }
        }

        if ($i -eq 0) {
            $header = $import.Header
        }

        foreach ($row in $import.Rows) {
            [void]$allRows.Add($row)
        }
        foreach ($row in $import.NoSectionRows) {
            [void]$allNoSection.Add($row)
        }

        [void]$messages.Add("$fileLabel : $($import.Rows.Count) ligne(s) de données.")
    }

    [void]$messages.Add("$SourceLabel fusionné : $($allRows.Count) ligne(s) de données.")

    return [PSCustomObject]@{
        Table    = [PSCustomObject]@{
            Header        = $header
            Rows          = $allRows
            NoSectionRows = $allNoSection
            Warnings      = @()
        }
        Messages = @($messages.ToArray())
        Warnings = @($warnings.ToArray())
    }
}

function Invoke-NomenclatureCol20Collapse {
    # Reprend l'etape 1 du Clean-Fic de boost_export : lignes identiques sur les colonnes
    # 1,2,3,4,5,7,9,10,12 mais de colonne 20 differente -> une seule ligne conservee.
    # Sans effet sur un fichier passe par boost_export (colonne 20 = col1_col2, donc identique).
    param(
        [Parameter(Mandatory = $true)]
        [object]$Table
    )

    $rows = New-Object System.Collections.Generic.List[object]
    foreach ($row in $Table.Rows) {
        $row.Fields = Get-NomenclatureFieldArray -Values $row.Fields
        [void]$rows.Add($row)
    }

    $col20ByKey = @{}
    foreach ($row in $rows) {
        $key = Get-NomenclatureMatchKey -Fields $row.Fields -KeyIndexes $script:NomenclatureCol20DedupKeyIndexes
        $col20 = ''
        $fields = $row.Fields
        if ($script:NomenclatureDiscardColumnIndex -lt $fields.Count -and $null -ne $fields[$script:NomenclatureDiscardColumnIndex]) {
            $col20 = ([string]$fields[$script:NomenclatureDiscardColumnIndex]).Trim()
        }
        if (-not $col20ByKey.ContainsKey($key)) {
            $col20ByKey[$key] = New-Object 'System.Collections.Generic.HashSet[string]'
        }
        [void]$col20ByKey[$key].Add($col20)
    }

    $collapseKeys = New-Object 'System.Collections.Generic.HashSet[string]'
    foreach ($key in $col20ByKey.Keys) {
        if ($col20ByKey[$key].Count -gt 1) {
            [void]$collapseKeys.Add($key)
        }
    }

    $kept = New-Object System.Collections.Generic.List[object]
    $seen = New-Object 'System.Collections.Generic.HashSet[string]'
    $removed = 0
    foreach ($row in $rows) {
        $key = Get-NomenclatureMatchKey -Fields $row.Fields -KeyIndexes $script:NomenclatureCol20DedupKeyIndexes
        if ($collapseKeys.Contains($key)) {
            if (-not $seen.Add($key)) {
                $removed++
                continue
            }
        }
        [void]$kept.Add($row)
    }

    if ($removed -gt 0) {
        $Table | Add-Member -MemberType NoteProperty -Name Rows -Value $kept -Force
    }
    return $removed
}

function Invoke-NomenclatureCleanFic {
    param(
        [Parameter(Mandatory = $true)]
        [object]$Table,

        [Parameter(Mandatory = $true)]
        [string]$SourceLabel,

        [bool]$HasHeader = $true,

        [scriptblock]$ProgressCallback
    )

    Invoke-CleanupProgress -Callback $ProgressCallback -Message ("Clean-Fic $SourceLabel : nettoyage en memoire...")
    $parsed = New-Object System.Collections.Generic.List[object]
    $index = 0
    foreach ($row in $Table.Rows) {
        $index++
        [void]$parsed.Add([PSCustomObject]@{
            LineNumber = $index
            Fields     = $row.Fields
            Key        = Get-CsvRowKey -Fields $row.Fields
            Col20Blank = Test-BlankCsvField -Value $row.Fields[19]
            SourceRow  = $row
        })
    }

    $cleanup = Invoke-CsvRowsDuplicateCleanup -DataRows $parsed -ProgressCallback $ProgressCallback
    $kept = New-Object System.Collections.Generic.List[object]
    foreach ($row in $cleanup.KeptRows) {
        [void]$kept.Add($row.SourceRow)
    }

    return [PSCustomObject]@{
        Table        = [PSCustomObject]@{
            Header   = $Table.Header
            Rows     = $kept
            Warnings = @($Table.Warnings)
        }
        RemovedCount = @($cleanup.RemovedLines).Count
        Messages     = @($cleanup.Messages)
        Warnings     = @($cleanup.Warnings)
    }
}

function Read-IndicePlanTextLines {
    param([Parameter(Mandatory = $true)][string]$Path)

    $bytes = [System.IO.File]::ReadAllBytes($Path)
    $text = ''
    if ($bytes.Length -ge 3 -and $bytes[0] -eq 239 -and $bytes[1] -eq 187 -and $bytes[2] -eq 191) {
        $text = [System.Text.Encoding]::UTF8.GetString($bytes, 3, $bytes.Length - 3)
    }
    elseif ($bytes.Length -ge 2 -and $bytes[0] -eq 255 -and $bytes[1] -eq 254) {
        $text = [System.Text.Encoding]::Unicode.GetString($bytes, 2, $bytes.Length - 2)
    }
    else {
        $utf8Strict = New-Object System.Text.UTF8Encoding $false, $true
        try {
            $text = $utf8Strict.GetString($bytes)
        }
        catch {
            $text = [System.Text.Encoding]::GetEncoding(1252).GetString($bytes)
        }
    }
    return @($text -split "`r`n|`n|`r")
}

function Get-IndicePlanDelimitedFields {
    param([string]$Line)

    $tabCount = 0
    $semiCount = 0
    foreach ($ch in $Line.ToCharArray()) {
        if ($ch -eq "`t") { $tabCount++ }
        elseif ($ch -eq ';') { $semiCount++ }
    }
    $delimiter = if ($tabCount -gt $semiCount) { "`t" } else { ';' }
    return @($Line.Split($delimiter))
}

function Test-IndicePlanCodeAtLeast9000 {
    param([AllowNull()][string]$Value)

    if ([string]::IsNullOrWhiteSpace($Value)) {
        return $false
    }
    $text = $Value.Trim().Replace(' ', '').Replace(',', '.')
    $number = 0.0
    if (-not [double]::TryParse($text, [System.Globalization.NumberStyles]::Float, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$number)) {
        return $false
    }
    return $number -ge 9000
}

function Get-IndicePlanCyFromCell {
    param([AllowNull()][string]$Text)

    if ([string]::IsNullOrWhiteSpace($Text)) {
        return ''
    }
    $marker = [regex]::Match($Text, '(?i)FLF\s*:\s*')
    if (-not $marker.Success) {
        return ''
    }
    $tail = $Text.Substring($marker.Index + $marker.Length)
    $space = $tail.IndexOf(' ')
    $reference = if ($space -lt 0) { $tail } else { $tail.Substring(0, $space) }
    if ([string]::IsNullOrWhiteSpace($reference)) {
        return ''
    }
    return $reference.ToUpperInvariant()
}

function Get-IndicePlanConstitPairs {
    param([string]$Path)

    $pairs = New-Object System.Collections.Generic.List[object]
    if ([string]::IsNullOrWhiteSpace($Path)) {
        Write-Output -NoEnumerate $pairs
        return
    }

    $extension = [System.IO.Path]::GetExtension($Path).ToLowerInvariant()
    if ($extension -ne '.xlsx' -and $extension -ne '.xlsm') {
        throw "Le fichier de constit doit être un classeur Excel (.xlsx) : $Path"
    }
    $bytes = [System.IO.File]::ReadAllBytes($Path)
    $sheetRows = [Nono.XlsxMemoryIO]::ReadNamedSheet($bytes, 'decomposition_dossier', 6)
    $currentCy = ''
    $seen = @{}
    foreach ($row in $sheetRows) {
        $fields = @($row)
        $col1 = ''
        $col2 = ''
        $col3 = ''
        if ($fields.Count -gt 0 -and $null -ne $fields[0]) { $col1 = ([string]$fields[0]).Trim() }
        if ($fields.Count -gt 1 -and $null -ne $fields[1]) { $col2 = ([string]$fields[1]).Trim() }
        if ($fields.Count -gt 2 -and $null -ne $fields[2]) { $col3 = ([string]$fields[2]).Trim() }

        $cyFromCell = Get-IndicePlanCyFromCell -Text $col1
        if (-not [string]::IsNullOrWhiteSpace($cyFromCell)) {
            $currentCy = $cyFromCell
            continue
        }
        if (-not [string]::IsNullOrWhiteSpace($col1)) {
            $currentCy = ''
            continue
        }
        if ([string]::IsNullOrWhiteSpace($currentCy)) {
            continue
        }
        if (-not (Test-IndicePlanCodeAtLeast9000 -Value $col2)) {
            continue
        }
        if ([string]::IsNullOrWhiteSpace($col3)) {
            continue
        }

        $pairKey = $currentCy + '|' + $col3.ToUpperInvariant()
        if ($seen.ContainsKey($pairKey)) {
            continue
        }
        $seen[$pairKey] = $true
        [void]$pairs.Add([PSCustomObject]@{
            CY   = $currentCy
            Plan = $col3
        })
    }
    Write-Output -NoEnumerate $pairs
}

function Import-IndicePlanConstitMap {
    param([string]$Path)

    $map = @{}
    if ([string]::IsNullOrWhiteSpace($Path)) {
        return $map
    }

    $pairs = Get-IndicePlanConstitPairs -Path $Path
    foreach ($pair in $pairs) {
        $planKey = ([string]$pair.Plan).ToUpperInvariant()
        if (-not $map.ContainsKey($planKey)) {
            $map[$planKey] = New-Object System.Collections.Generic.List[string]
        }
        if (-not $map[$planKey].Contains([string]$pair.CY)) {
            [void]$map[$planKey].Add([string]$pair.CY)
        }
    }
    return $map
}

function Get-IndicePlanMarketFiles {
    param(
        [Parameter(Mandatory = $true)]
        [string]$MarketRoot,

        $Warnings
    )

    $found = New-Object System.Collections.Generic.List[object]
    $seen = @{}
    foreach ($relative in $script:IndicePlanSubFolders) {
        $directory = Join-Path $MarketRoot $relative
        if (-not (Test-Path -LiteralPath $directory -PathType Container)) {
            if ($null -ne $Warnings) {
                [void]$Warnings.Add("Dossier plans introuvable : $directory")
            }
            continue
        }
        foreach ($file in @(Get-ChildItem -LiteralPath $directory -File)) {
            $name = $file.Name
            if ($name -notmatch '(?i)^(?<base>.+)_(?<i1>[A-Za-z0-9]+)_(?<i2>[A-Za-z0-9]+)\.(?<ext>tif|pdf)$') {
                continue
            }
            $base = $Matches['base']
            $index1 = $Matches['i1']
            $index2 = $Matches['i2']
            $extension = $Matches['ext']
            $key = ($base.ToUpperInvariant() + '|' + $index1.ToUpperInvariant() + '|' + $index2.ToUpperInvariant())
            if ($seen.ContainsKey($key)) {
                continue
            }
            $seen[$key] = $true
            [void]$found.Add([PSCustomObject]@{
                Base      = $base
                Index1    = $index1
                Index2    = $index2
                IndexText = ($index1 + '_' + $index2)
                IndexKey  = ($index1.ToUpperInvariant() + '|' + $index2.ToUpperInvariant())
                Extension = $extension
            })
        }
    }
    Write-Output -NoEnumerate $found
}

function Get-IndicePlanCyList {
    param(
        [string]$Base,
        $Map
    )

    $found = New-Object System.Collections.Generic.List[string]
    if ($null -eq $Map) {
        return $found
    }
    $keys = New-Object System.Collections.Generic.List[string]
    $upper = $Base.Trim().ToUpperInvariant()
    if (-not [string]::IsNullOrWhiteSpace($upper)) {
        [void]$keys.Add($upper)
    }
    $split = $Base.LastIndexOf('_')
    if ($split -gt 0 -and $split -lt ($Base.Length - 1)) {
        $tail = $Base.Substring($split + 1).Trim().ToUpperInvariant()
        if (-not [string]::IsNullOrWhiteSpace($tail) -and -not $keys.Contains($tail)) {
            [void]$keys.Add($tail)
        }
    }
    foreach ($key in $keys) {
        if (-not $Map.ContainsKey($key)) {
            continue
        }
        foreach ($cy in $Map[$key]) {
            if (-not $found.Contains($cy)) {
                [void]$found.Add($cy)
            }
        }
    }
    Write-Output -NoEnumerate $found
}

function New-IndicePlanLine {
    $line = New-Object string[] $script:IndicePlanColumnCount
    for ($i = 0; $i -lt $line.Length; $i++) {
        $line[$i] = ''
    }
    Write-Output -NoEnumerate $line
}

function Test-CompareCellHasCy {
    param(
        [AllowNull()][string]$Cell,
        [AllowNull()][string]$Cy
    )

    if ([string]::IsNullOrWhiteSpace($Cell) -or [string]::IsNullOrWhiteSpace($Cy)) {
        return $false
    }
    $trimmed = $Cell.Trim()
    if ($trimmed.Equals($Cy, [System.StringComparison]::OrdinalIgnoreCase)) {
        return $true
    }
    return $trimmed.IndexOf($Cy, [System.StringComparison]::OrdinalIgnoreCase) -ge 0
}

function Get-ComparePlanMention {
    param(
        [bool]$Cycle,
        [bool]$Ref
    )

    if ($Cycle -and $Ref) {
        return 'Cycle / Ref'
    }
    if ($Cycle) {
        return 'Cycle'
    }
    if ($Ref) {
        return 'Ref'
    }
    return ''
}

function Get-IndicePlanEntries {
    param(
        [Parameter(Mandatory = $true)]
        [string]$OldMarketPath,

        [Parameter(Mandatory = $true)]
        [string]$NewMarketPath,

        [string]$ConstitPath,

        $Warnings
    )

    $oldFiles = Get-IndicePlanMarketFiles -MarketRoot $OldMarketPath -Warnings $Warnings
    $newFiles = Get-IndicePlanMarketFiles -MarketRoot $NewMarketPath -Warnings $Warnings
    $cyMap = Import-IndicePlanConstitMap -Path $ConstitPath

    $oldByBase = @{}
    foreach ($file in $oldFiles) {
        $key = $file.Base.ToUpperInvariant()
        if (-not $oldByBase.ContainsKey($key)) {
            $oldByBase[$key] = New-Object System.Collections.Generic.List[object]
        }
        [void]$oldByBase[$key].Add($file)
    }
    $newByBase = @{}
    foreach ($file in $newFiles) {
        $key = $file.Base.ToUpperInvariant()
        if (-not $newByBase.ContainsKey($key)) {
            $newByBase[$key] = New-Object System.Collections.Generic.List[object]
        }
        [void]$newByBase[$key].Add($file)
    }

    $baseKeys = New-Object System.Collections.Generic.List[string]
    foreach ($key in $oldByBase.Keys) {
        if (-not $baseKeys.Contains($key)) { [void]$baseKeys.Add($key) }
    }
    foreach ($key in $newByBase.Keys) {
        if (-not $baseKeys.Contains($key)) { [void]$baseKeys.Add($key) }
    }

    $entries = New-Object System.Collections.Generic.List[object]
    foreach ($baseKey in $baseKeys) {
        $oldList = New-Object System.Collections.Generic.List[object]
        if ($oldByBase.ContainsKey($baseKey)) {
            $oldList = $oldByBase[$baseKey]
        }
        $newList = New-Object System.Collections.Generic.List[object]
        if ($newByBase.ContainsKey($baseKey)) {
            $newList = $newByBase[$baseKey]
        }
        $newKeys = @{}
        foreach ($file in $newList) { $newKeys[$file.IndexKey] = $true }
        $oldKeys = @{}
        foreach ($file in $oldList) { $oldKeys[$file.IndexKey] = $true }

        $oldRemain = New-Object System.Collections.Generic.List[object]
        foreach ($file in $oldList) {
            if (-not $newKeys.ContainsKey($file.IndexKey)) { [void]$oldRemain.Add($file) }
        }
        $newRemain = New-Object System.Collections.Generic.List[object]
        foreach ($file in $newList) {
            if (-not $oldKeys.ContainsKey($file.IndexKey)) { [void]$newRemain.Add($file) }
        }
        if ($oldRemain.Count -eq 0 -and $newRemain.Count -eq 0) {
            continue
        }

        $case = 'D'
        if ($oldList.Count -eq 0) { $case = 'P' }
        elseif ($newList.Count -eq 0) { $case = 'M' }

        $oldSorted = @($oldRemain.ToArray())
        if ($oldSorted.Length -gt 1) {
            $oldSorted = @($oldSorted | Sort-Object -Property IndexText)
        }
        $newSorted = @($newRemain.ToArray())
        if ($newSorted.Length -gt 1) {
            $newSorted = @($newSorted | Sort-Object -Property IndexText)
        }
        $rowCount = [Math]::Max($oldSorted.Count, $newSorted.Count)
        $baseName = ''
        if ($newSorted.Count -gt 0) { $baseName = [string]$newSorted[0].Base }
        elseif ($oldSorted.Count -gt 0) { $baseName = [string]$oldSorted[0].Base }
        $cys = Get-IndicePlanCyList -Base $baseName -Map $cyMap

        $fallbackOldIndex = ''
        if ($case -eq 'D' -and $oldSorted.Count -gt 0) {
            $oldIndexParts = New-Object System.Collections.Generic.List[string]
            foreach ($oldItem in $oldSorted) {
                [void]$oldIndexParts.Add([string]$oldItem.IndexText)
            }
            $fallbackOldIndex = ($oldIndexParts.ToArray() -join '; ')
        }
        for ($i = 0; $i -lt $rowCount; $i++) {
            $oldFile = $null
            $newFile = $null
            if ($i -lt $oldSorted.Count) { $oldFile = $oldSorted[$i] }
            if ($i -lt $newSorted.Count) { $newFile = $newSorted[$i] }
            $oldIndexText = $fallbackOldIndex
            if ($null -ne $oldFile) { $oldIndexText = [string]$oldFile.IndexText }
            $sortName = $baseName
            $sortIndex = ''
            if ($null -ne $newFile) { $sortIndex = [string]$newFile.IndexText }
            elseif ($null -ne $oldFile) { $sortIndex = [string]$oldFile.IndexText }
            [void]$entries.Add([PSCustomObject]@{
                Case      = $case
                Old       = $oldFile
                New       = $newFile
                OldIndex  = $oldIndexText
                SortName  = $sortName.ToUpperInvariant()
                SortIndex = $sortIndex.ToUpperInvariant()
                Cys       = $cys
            })
        }
    }

    $caseOrder = @{ P = 0; M = 1; D = 2 }
    $ordered = @($entries.ToArray() | Sort-Object @{ Expression = { $caseOrder[$_.Case] } }, SortName, SortIndex)
    return [PSCustomObject]@{
        Entries       = $ordered
        RelationCount = $cyMap.Count
    }
}

function Build-IndicePlanSheet {
    param(
        [Parameter(Mandatory = $true)]
        [string]$OldMarketPath,

        [Parameter(Mandatory = $true)]
        [string]$NewMarketPath,

        [string]$ConstitPath,

        $CompareRows,

        $Warnings
    )

    $built = Get-IndicePlanEntries -OldMarketPath $OldMarketPath -NewMarketPath $NewMarketPath -ConstitPath $ConstitPath -Warnings $Warnings
    $ordered = @($built.Entries)

    $cyUniverse = New-Object System.Collections.Generic.List[string]
    foreach ($entry in $ordered) {
        foreach ($cy in $entry.Cys) {
            if (-not $cyUniverse.Contains($cy)) { [void]$cyUniverse.Add($cy) }
        }
    }

    $compareList = $CompareRows
    if ($null -eq $compareList) {
        $compareList = New-Object System.Collections.Generic.List[object]
    }

    $lines = New-Object System.Collections.Generic.List[object]
    $counts = @{ P = 0; M = 0; D = 0 }
    foreach ($entry in $ordered) {
        $line = New-IndicePlanLine
        if ($null -ne $entry.Old) {
            $line[0] = [string]$entry.Old.Base
            $line[1] = [string]$entry.Old.Index1
            $line[2] = [string]$entry.Old.Index2
            $line[3] = '1'
        }
        if ($null -ne $entry.New) {
            $line[5] = [string]$entry.New.Base
            $line[6] = [string]$entry.New.Index1
            $line[7] = [string]$entry.New.Index2
            $line[10] = '1'
        }
        if ($entry.Case -eq 'D') {
            $line[8] = [string]$entry.OldIndex
            $line[9] = '1'
        }
        $line[11] = [string]$entry.Case
        $cyText = New-Object System.Collections.Generic.List[string]
        foreach ($cy in $entry.Cys) { [void]$cyText.Add($cy) }
        $line[12] = ($cyText.ToArray() -join '; ')

        $cycle = $false
        $refHit = $false
        foreach ($cy in $entry.Cys) {
            foreach ($compareRow in $compareList) {
                $fields = $compareRow.Fields
                if ($null -eq $fields) { continue }
                if ($fields.Count -gt $script:NomenclatureCycleColumnIndex -and (Test-CompareCellHasCy -Cell $fields[$script:NomenclatureCycleColumnIndex] -Cy $cy)) {
                    $cycle = $true
                }
                if ($fields.Count -gt $script:NomenclatureRefColumnIndex -and (Test-CompareCellHasCy -Cell $fields[$script:NomenclatureRefColumnIndex] -Cy $cy)) {
                    $refHit = $true
                }
            }
        }
        $line[13] = Get-ComparePlanMention -Cycle $cycle -Ref $refHit
        [void]$lines.Add($line)
        $counts[$entry.Case] = [int]$counts[$entry.Case] + 1
    }

    $updated = 0
    if ($cyUniverse.Count -gt 0) {
        foreach ($compareRow in $compareList) {
            $fields = $compareRow.Fields
            if ($null -eq $fields -or $fields.Count -le $script:NomenclaturePlanColumnIndex) {
                continue
            }
            $cycle = $false
            $refHit = $false
            foreach ($cy in $cyUniverse) {
                if (Test-CompareCellHasCy -Cell $fields[$script:NomenclatureCycleColumnIndex] -Cy $cy) { $cycle = $true }
                if (Test-CompareCellHasCy -Cell $fields[$script:NomenclatureRefColumnIndex] -Cy $cy) { $refHit = $true }
            }
            $mention = Get-ComparePlanMention -Cycle $cycle -Ref $refHit
            if (-not [string]::IsNullOrWhiteSpace($mention)) {
                $fields[$script:NomenclaturePlanColumnIndex] = $mention
                $updated++
            }
        }
    }

    $header = New-Object string[] $script:IndicePlanColumnCount
    $header[0] = 'Ancien plan'
    $header[1] = 'Ancien indice 1'
    $header[2] = 'Ancien indice 2'
    $header[3] = 'Nb ancien'
    $header[4] = ''
    $header[5] = 'Nouveau plan'
    $header[6] = 'Nouvel indice 1'
    $header[7] = 'Nouvel indice 2'
    $header[8] = 'Ancien indice'
    $header[9] = 'Nb evolution'
    $header[10] = 'Nb nouveau'
    $header[11] = 'Cas'
    $header[12] = 'CY'
    $header[13] = 'Compare'

    return [PSCustomObject]@{
        Header          = $header
        Rows            = $lines
        Added           = [int]$counts['P']
        Removed         = [int]$counts['M']
        Evolved         = [int]$counts['D']
        UpdatedPlanRows = $updated
        RelationCount   = [int]$built.RelationCount
    }
}

function Build-EvolPlansSheet {
    param(
        [Parameter(Mandatory = $true)]
        [string]$OldMarketPath,

        [Parameter(Mandatory = $true)]
        [string]$NewMarketPath,

        [string]$ConstitPath,

        $Warnings
    )

    $built = Get-IndicePlanEntries -OldMarketPath $OldMarketPath -NewMarketPath $NewMarketPath -ConstitPath $ConstitPath -Warnings $Warnings
    $lines = New-Object System.Collections.Generic.List[object]
    $oldCount = 0
    $diffCount = 0
    $newCount = 0
    foreach ($entry in @($built.Entries)) {
        $line = New-IndicePlanLine
        if ($null -ne $entry.Old) {
            $line[0] = [string]$entry.Old.Base
            $line[1] = [string]$entry.Old.IndexText
            $line[2] = [string]$entry.Old.Extension
            $line[3] = '1'
            $oldCount++
        }
        if ($null -ne $entry.New) {
            $line[5] = [string]$entry.New.Base
            $line[6] = [string]$entry.New.IndexText
            $line[7] = [string]$entry.New.Extension
            $line[10] = '1'
            $newCount++
        }
        if ($entry.Case -eq 'D') {
            $line[8] = [string]$entry.OldIndex
            $line[9] = '1'
            $diffCount++
        }
        $line[11] = [string]$entry.Case
        $cyParts = New-Object System.Collections.Generic.List[string]
        foreach ($cy in $entry.Cys) {
            [void]$cyParts.Add([string]$cy)
        }
        $line[12] = ($cyParts.ToArray() -join '; ')
        [void]$lines.Add($line)
    }

    $header = New-IndicePlanLine
    $header[0] = 'Anciens plans'
    $header[1] = 'Indice'
    $header[2] = '---'
    $header[3] = ('{0} fic-' -f $oldCount)
    $header[4] = '-'
    $header[5] = 'Nouveaux plans'
    $header[6] = 'Indice'
    $header[7] = '---'
    $header[8] = 'Vieux indice'
    $header[9] = ('{0} dif' -f $diffCount)
    $header[10] = ('{0} fic+' -f $newCount)
    $header[11] = 'Cas'
    $header[12] = 'CY'

    return [PSCustomObject]@{
        Header  = $header
        Rows    = $lines
        Added   = $newCount
        Removed = $oldCount
        Evolved = $diffCount
    }
}

function Invoke-NomenclatureCompare {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string[]]$V1Path,

        [Parameter(Mandatory = $true)]
        [string[]]$V2Path,

        [Parameter(Mandatory = $true)]
        [string]$OutputPath,

        [bool]$HasHeader = $true,

        [switch]$PreviewOnly,

        [switch]$CleanFic,

        [switch]$V1Archive,

        [string]$OldMarketPath = '',

        [string]$NewMarketPath = '',

        [string]$ConstitPath = '',

        [string]$EvolPlanModelPath = '',

        [scriptblock]$ProgressCallback
    )

    $warnings = New-Object System.Collections.Generic.List[string]
    $messages = New-Object System.Collections.Generic.List[string]
    $oldMarket = if ([string]::IsNullOrWhiteSpace($OldMarketPath)) { '' } else { $OldMarketPath.Trim() }
    $newMarket = if ([string]::IsNullOrWhiteSpace($NewMarketPath)) { '' } else { $NewMarketPath.Trim() }
    $constitName = if ([string]::IsNullOrWhiteSpace($ConstitPath)) { '' } else { [System.IO.Path]::GetFileName($ConstitPath.Trim().Trim('"')) }
    $evolModel = if ([string]::IsNullOrWhiteSpace($EvolPlanModelPath)) { '' } else { $EvolPlanModelPath.Trim().Trim('"') }
    if (-not [string]::IsNullOrWhiteSpace($evolModel)) {
        if (-not (Test-Path -LiteralPath $evolModel -PathType Leaf)) {
            throw "Fichier modèle EvolPlan introuvable : $evolModel"
        }
        if ([string]::IsNullOrWhiteSpace($oldMarket) -or -not (Test-Path -LiteralPath $oldMarket -PathType Container)) {
            throw "Dossier de l'ancien marché introuvable : $oldMarket"
        }
        if ([string]::IsNullOrWhiteSpace($newMarket) -or -not (Test-Path -LiteralPath $newMarket -PathType Container)) {
            throw "Dossier du nouveau marché introuvable : $newMarket"
        }
        if ([string]::IsNullOrWhiteSpace($constitName)) {
            throw 'Indiquez le nom du fichier de constit.'
        }
    }

    $v1Paths = Get-NomenclatureInputPathList -Paths $V1Path -SourceLabel 'V1'
    if ($V1Archive) {
        foreach ($path in $v1Paths) {
            if ([System.IO.Path]::GetExtension($path) -ine '.csv') {
                throw "V1 archive : un fichier .csv est attendu ($path)."
            }
        }
        [void]$messages.Add("V1 archive CSV : $($v1Paths -join ' + ').")
    }
    $resolvedV1Display = ($v1Paths -join ' + ')
    $v2Paths = Get-NomenclatureInputPathList -Paths $V2Path -SourceLabel 'V2'
    $resolvedV2Display = ($v2Paths -join ' + ')

    $resolvedOutput = [System.IO.Path]::GetFullPath($OutputPath)
    if (-not [string]::IsNullOrWhiteSpace($evolModel)) {
        if ([System.IO.Path]::GetExtension($resolvedOutput) -ine '.xlsm') {
            $resolvedOutput = [System.IO.Path]::ChangeExtension($resolvedOutput, '.xlsm')
        }
    }
    elseif ([System.IO.Path]::GetExtension($resolvedOutput) -notin @('.xlsx', '.xlsm')) {
        $resolvedOutput = [System.IO.Path]::ChangeExtension($resolvedOutput, '.xlsx')
    }

    Invoke-CleanupProgress -Callback $ProgressCallback -Message 'Chargement V1...'
    $mergeV1 = Merge-NomenclatureInputFiles -Paths $v1Paths -SourceLabel 'V1' -HasHeader $HasHeader -ProgressCallback $ProgressCallback
    foreach ($message in $mergeV1.Messages) { [void]$messages.Add($message) }
    foreach ($warning in $mergeV1.Warnings) { [void]$warnings.Add($warning) }
    $v1Table = $mergeV1.Table

    Invoke-CleanupProgress -Callback $ProgressCallback -Message 'Chargement V2...'
    $mergeV2 = Merge-NomenclatureInputFiles -Paths $v2Paths -SourceLabel 'V2' -HasHeader $HasHeader -ProgressCallback $ProgressCallback
    foreach ($message in $mergeV2.Messages) { [void]$messages.Add($message) }
    foreach ($warning in $mergeV2.Warnings) { [void]$warnings.Add($warning) }
    $v2Table = $mergeV2.Table

    $compareConfig = Get-CompareConfig
    Invoke-CleanupProgress -Callback $ProgressCallback -Message 'V2 : suppression des lignes sans Section...'
    $noSecV2Load = Remove-NomenclatureRowsWithoutSection -Table $v2Table -ColumnIndex $compareConfig.ArchiveSectionXlsxIndex
    if ($noSecV2Load -gt 0) {
        [void]$messages.Add("V2 : $noSecV2Load ligne(s) sans Section ignoree(s) (col. $($compareConfig.ArchiveSectionXlsxIndex + 1)).")
    }
    if (-not $V1Archive) {
        Invoke-CleanupProgress -Callback $ProgressCallback -Message 'V1 : suppression des lignes sans Section...'
        $noSecV1Load = Remove-NomenclatureRowsWithoutSection -Table $v1Table -ColumnIndex $compareConfig.ArchiveSectionXlsxIndex
        if ($noSecV1Load -gt 0) {
            [void]$messages.Add("V1 : $noSecV1Load ligne(s) sans Section ignoree(s) (col. $($compareConfig.ArchiveSectionXlsxIndex + 1)).")
        }
    }

    $qtyIndex = $script:NomenclatureQuantityColumnIndex
    if ($V1Archive) {
        if (Test-Path -LiteralPath $compareConfig.ConfigPath -PathType Leaf) {
            [void]$messages.Add("Config archive : $($compareConfig.ConfigPath)")
        }
        else {
            [void]$warnings.Add("Config compare introuvable ($($compareConfig.ConfigPath)) : mapping archive par defaut.")
        }
        Invoke-CleanupProgress -Callback $ProgressCallback -Message 'V1 archive : suppression des lignes sans Section...'
        $noSecV1 = Remove-NomenclatureRowsWithoutSection -Table $v1Table -ColumnIndex $compareConfig.ArchiveSectionCsvIndex
        if ($noSecV1 -gt 0) {
            [void]$messages.Add("V1 archive : $noSecV1 ligne(s) sans Section ignoree(s) (CSV col. $($compareConfig.ArchiveSectionCsvIndex + 1)).")
        }
        Invoke-CleanupProgress -Callback $ProgressCallback -Message 'V1 archive : Clean CSV (col. 23 / somme col. 17)...'
        $archiveClean = Invoke-ArchiveCsvCleanFic -Table $v1Table -Config $compareConfig -SourceLabel 'V1 archive' -ProgressCallback $ProgressCallback
        $v1Table = $archiveClean.Table
        foreach ($message in $archiveClean.Messages) { [void]$messages.Add($message) }
        Invoke-CleanupProgress -Callback $ProgressCallback -Message 'Conversion colonnes archive CSV -> Excel...'
        foreach ($row in $v1Table.Rows) {
            $row.Fields = Convert-ArchiveCsvFieldsToXlsx -Fields (Get-NomenclatureFieldArray -Values $row.Fields) -Config $compareConfig
        }
        Update-NomenclatureTableMatchKeys -Table $v1Table -KeyIndexes $compareConfig.ArchiveKeyXlsxIndexes
        Update-NomenclatureTableMatchKeys -Table $v2Table -KeyIndexes $compareConfig.ArchiveKeyXlsxIndexes
        $qtyIndex = [int]$compareConfig.ArchiveQuantityXlsxIndex
        [void]$messages.Add('V1 archive : colonnes CSV converties (unicite +1/-1 et quantite) via _CONFIG\compare.ps1.')
        [void]$messages.Add('V1 archive : valeurs numeriques CSV comparees comme des nombres (4 / 4,0 / 04).')
        $blankAfterMap = Remove-NomenclatureBlankRows -Table $v1Table
        if ($blankAfterMap -gt 0) {
            [void]$messages.Add("V1 archive : $blankAfterMap ligne(s) vide(s) ignoree(s) apres mapping.")
        }
    }

    if ($CleanFic) {
        [void]$messages.Add('Clean-Fic activé : nettoyage des doublons (col. 20 vide) sur V1 et V2.')

        $cleanV1 = Invoke-NomenclatureCleanFic -Table $v1Table -SourceLabel 'V1' -HasHeader $HasHeader -ProgressCallback $ProgressCallback
        $v1Table = $cleanV1.Table
        foreach ($message in $cleanV1.Messages) { [void]$messages.Add("Clean-Fic V1 : $message") }
        foreach ($warning in $cleanV1.Warnings) { [void]$warnings.Add("Clean-Fic V1 : $warning") }
        [void]$messages.Add("Clean-Fic V1 : $($cleanV1.RemovedCount) ligne(s) supprimée(s).")

        $cleanV2 = Invoke-NomenclatureCleanFic -Table $v2Table -SourceLabel 'V2' -HasHeader $HasHeader -ProgressCallback $ProgressCallback
        $v2Table = $cleanV2.Table
        foreach ($message in $cleanV2.Messages) { [void]$messages.Add("Clean-Fic V2 : $message") }
        foreach ($warning in $cleanV2.Warnings) { [void]$warnings.Add("Clean-Fic V2 : $warning") }
        [void]$messages.Add("Clean-Fic V2 : $($cleanV2.RemovedCount) ligne(s) supprimée(s).")
        if ($V1Archive -and $null -ne $compareConfig) {
            Update-NomenclatureTableMatchKeys -Table $v1Table -KeyIndexes $compareConfig.ArchiveKeyXlsxIndexes
            Update-NomenclatureTableMatchKeys -Table $v2Table -KeyIndexes $compareConfig.ArchiveKeyXlsxIndexes
        }
    }

    # Operation de boost_export (Clean-Fic, etape 1) refaite ici : V1 / V2 non passes par boost_export
    Invoke-CleanupProgress -Callback $ProgressCallback -Message 'Doublons de colonne 20 differente (V1 / V2)...'
    $collapsedV1 = 0
    if (-not $V1Archive) {
        $collapsedV1 = Invoke-NomenclatureCol20Collapse -Table $v1Table
    }
    $collapsedV2 = Invoke-NomenclatureCol20Collapse -Table $v2Table
    if ($collapsedV1 -gt 0) {
        [void]$messages.Add("V1 : $collapsedV1 doublon(s) de colonne 20 differente supprime(s) (cles 1,2,3,4,5,7,9,10,12).")
    }
    if ($collapsedV2 -gt 0) {
        [void]$messages.Add("V2 : $collapsedV2 doublon(s) de colonne 20 differente supprime(s) (cles 1,2,3,4,5,7,9,10,12).")
    }

    $sectionXlsxIndex = 0
    if ($null -ne $compareConfig) {
        $sectionXlsxIndex = [int]$compareConfig.ArchiveSectionXlsxIndex
    }
    else {
        $sectionXlsxIndex = [int](Get-CompareConfig).ArchiveSectionXlsxIndex
    }
    $noSecV1 = Remove-NomenclatureRowsWithoutSection -Table $v1Table -ColumnIndex $sectionXlsxIndex
    $noSecV2 = Remove-NomenclatureRowsWithoutSection -Table $v2Table -ColumnIndex $sectionXlsxIndex
    if ($noSecV1 -gt 0) {
        [void]$messages.Add("V1 : $noSecV1 ligne(s) sans Section ignoree(s) (col. $($sectionXlsxIndex + 1)).")
    }
    if ($noSecV2 -gt 0) {
        [void]$messages.Add("V2 : $noSecV2 ligne(s) sans Section ignoree(s) (col. $($sectionXlsxIndex + 1)).")
    }

    $blankV1 = Remove-NomenclatureBlankRows -Table $v1Table
    $blankV2 = Remove-NomenclatureBlankRows -Table $v2Table
    if ($blankV1 -gt 0) {
        [void]$messages.Add("V1 : $blankV1 ligne(s) vide(s) ignoree(s).")
    }
    if ($blankV2 -gt 0) {
        [void]$messages.Add("V2 : $blankV2 ligne(s) vide(s) ignoree(s).")
    }

    foreach ($warning in $v1Table.Warnings) { [void]$warnings.Add($warning) }
    foreach ($warning in $v2Table.Warnings) { [void]$warnings.Add($warning) }

    [void]$messages.Add("V1 chargée en mémoire : $($v1Table.Rows.Count) ligne(s).")
    [void]$messages.Add("V2 chargée en mémoire : $($v2Table.Rows.Count) ligne(s).")
    Invoke-CleanupProgress -Callback $ProgressCallback -Message ("V1 : {0} ligne(s) | V2 : {1} ligne(s)" -f $v1Table.Rows.Count, $v2Table.Rows.Count)

    Invoke-CleanupProgress -Callback $ProgressCallback -Message 'Comparaison V1 / V2...'
    $v1Buckets = @{}
    foreach ($row in $v1Table.Rows) {
        if (Test-NomenclatureFieldsBlank -Fields $row.Fields) {
            continue
        }
        if (-not $v1Buckets.ContainsKey($row.MatchKey)) {
            $v1Buckets[$row.MatchKey] = New-Object System.Collections.Generic.List[object]
        }
        [void]$v1Buckets[$row.MatchKey].Add($row)
    }

    $v1Used = New-Object System.Collections.Generic.HashSet[object]
    $outputRows = New-Object System.Collections.Generic.List[object]
    $duplicateKeyHits = 0
    $stats = [PSCustomObject]@{
        Identical = 0
        Added     = 0
        Removed   = 0
        QtyDiff   = 0
    }

    $v2Count = [int]$v2Table.Rows.Count
    $v2Index = 0
    $lastReport = [datetime]::MinValue
    $reportEvery = 100
    if ($v2Count -gt 0) {
        $step = [int]([Math]::Ceiling($v2Count / 20.0))
        if ($step -gt $reportEvery) {
            $reportEvery = $step
        }
    }

    foreach ($v2Row in $v2Table.Rows) {
        if (Test-NomenclatureSectionBlank -Fields $v2Row.Fields -ColumnIndex $sectionXlsxIndex) {
            continue
        }
        if (Test-NomenclatureFieldsBlank -Fields $v2Row.Fields) {
            continue
        }
        $v2Index++
        $now = Get-Date
        if (($v2Index -eq 1) -or ($v2Index -eq $v2Count) -or (($v2Index % $reportEvery) -eq 0) -or (($now - $lastReport).TotalMilliseconds -ge 400)) {
            Invoke-CleanupProgress -Callback $ProgressCallback -Message ("Comparaison : {0}/{1} lignes V2..." -f $v2Index, $v2Count)
            $lastReport = $now
        }

        $matchedV1Row = $null

        if ($v1Buckets.ContainsKey($v2Row.MatchKey)) {
            foreach ($candidate in $v1Buckets[$v2Row.MatchKey]) {
                if (-not $v1Used.Contains($candidate)) {
                    $matchedV1Row = $candidate
                    [void]$v1Used.Add($candidate)
                    break
                }
            }

            if ($null -eq $matchedV1Row -and $v1Buckets[$v2Row.MatchKey].Count -gt 0) {
                $duplicateKeyHits++
            }
        }

        if ($null -ne $matchedV1Row) {
            $v1Qty = ''
            if ($qtyIndex -lt $matchedV1Row.Fields.Count -and $null -ne $matchedV1Row.Fields[$qtyIndex]) {
                $v1Qty = $matchedV1Row.Fields[$qtyIndex]
            }
            $v2Qty = ''
            if ($qtyIndex -lt $v2Row.Fields.Count -and $null -ne $v2Row.Fields[$qtyIndex]) {
                $v2Qty = $v2Row.Fields[$qtyIndex]
            }
            $qtyEqual = Test-NomenclatureQuantitiesEqual -Left $v1Qty -Right $v2Qty
            $qt1Value = if ($qtyEqual) { '' } else { $v1Qty }

            if ($qtyEqual) {
                $stats.Identical++
            }
            else {
                $stats.QtyDiff++
            }

            [void]$outputRows.Add([PSCustomObject]@{
                Fields  = (New-NomenclatureOutputRow -SourceFields $v2Row.Fields -PmValue '' -Qt1Value $qt1Value -FillSecPos)
                SortKey = Get-NomenclatureSortKey -Fields $v2Row.Fields
            })
        }
        else {
            $stats.Added++
            [void]$outputRows.Add([PSCustomObject]@{
                Fields  = (New-NomenclatureOutputRow -SourceFields $v2Row.Fields -PmValue '+1' -Qt1Value '' -FillSecPos)
                SortKey = Get-NomenclatureSortKey -Fields $v2Row.Fields
            })
        }
    }

    if ($duplicateKeyHits -gt 0) {
        [void]$warnings.Add("Cle deja consommee dans V1 pour $duplicateKeyHits ligne(s) V2 (fusion : des cles identiques entre fichiers sont possibles).")
    }

    foreach ($v1Row in $v1Table.Rows) {
        if ($v1Used.Contains($v1Row)) {
            continue
        }
        if (Test-NomenclatureSectionBlank -Fields $v1Row.Fields -ColumnIndex $sectionXlsxIndex) {
            continue
        }
        if (Test-NomenclatureFieldsBlank -Fields $v1Row.Fields) {
            continue
        }

        $stats.Removed++
        [void]$outputRows.Add([PSCustomObject]@{
            Fields  = (New-NomenclatureOutputRow -SourceFields $v1Row.Fields -PmValue '-1' -Qt1Value '' -FillSecPos)
            SortKey = Get-NomenclatureSortKey -Fields $v1Row.Fields
        })
    }

    Invoke-CleanupProgress -Callback $ProgressCallback -Message 'Tri final...'
    $sortedRows = @($outputRows | Sort-Object -Property SortKey)
    $sortedRowCount = @($sortedRows).Count
    [void]$messages.Add('Tri final effectué sur les colonnes 1, 2, 3, 4, 5 et 11.')
    [void]$messages.Add("Identiques : $($stats.Identical) | Quantités différentes : $($stats.QtyDiff) | Ajouts (+1) : $($stats.Added) | Suppressions (-1) : $($stats.Removed)")
    Invoke-CleanupProgress -Callback $ProgressCallback -Message ("Identiques : {0} | Qt diff : {1} | +1 : {2} | -1 : {3}" -f $stats.Identical, $stats.QtyDiff, $stats.Added, $stats.Removed)

    if ($PreviewOnly) {
        [void]$messages.Add('Aperçu uniquement : aucun fichier écrit.')
        Invoke-CleanupProgress -Callback $ProgressCallback -Message 'Apercu uniquement : aucun fichier ecrit.'
        return [PSCustomObject]@{
            Success     = $true
            V1Path      = $resolvedV1Display
            V2Path      = $resolvedV2Display
            OutputPath  = $resolvedOutput
            OutputRows  = @()
            RowCount    = $sortedRowCount
            Stats       = $stats
            Warnings    = $warnings.ToArray()
            Messages    = $messages.ToArray()
            PreviewOnly = $true
            CleanFic    = [bool]$CleanFic
        }
    }

    $outputHeader = New-Object string[] $script:NomenclatureOutputColumnCount
    for ($i = 0; $i -lt $script:NomenclatureOutputColumnCount; $i++) {
        $outputHeader[$i] = ''
    }
    if ($null -ne $v2Table.Header -and $v2Table.Header.Count -ge $script:NomenclatureCopiedColumnCount) {
        for ($i = 0; $i -lt $script:NomenclatureCopiedColumnCount; $i++) {
            $outputHeader[$i] = $v2Table.Header[$i]
        }
    }
    else {
        for ($i = 0; $i -lt $script:NomenclatureCopiedColumnCount; $i++) {
            $outputHeader[$i] = "Col$($i + 1)"
        }
    }
    $secPosHeader = [string]$outputHeader[$script:NomenclatureDiscardColumnIndex]
    if ([string]::IsNullOrWhiteSpace($secPosHeader) -or $secPosHeader -eq 'Col20') {
        $outputHeader[$script:NomenclatureDiscardColumnIndex] = 'SecPos'
    }
    $outputHeader[$script:NomenclaturePmColumnIndex] = 'PM'
    $outputHeader[$script:NomenclatureQt1ColumnIndex] = 'Qt1'

    if (-not [string]::IsNullOrWhiteSpace($evolModel)) {
        Invoke-CleanupProgress -Callback $ProgressCallback -Message 'Ecriture du modèle EvolPlan...'
        Export-EvolPlanModel -ModelPath $evolModel -DestinationPath $resolvedOutput `
            -OldMarket $oldMarket -NewMarket $newMarket -ConstitName $constitName `
            -Header $outputHeader -Rows $sortedRows -ColumnCount $script:NomenclatureOutputColumnCount `
            -ProgressCallback $ProgressCallback
        [void]$messages.Add("EvolPlans : chemins en B1 et B2, constit en B3.")
        [void]$messages.Add("exportFICCON_R : $sortedRowCount ligne(s).")
    }
    else {
        Export-XlsxSheetFromRows -Path $resolvedOutput -Header $outputHeader `
            -Rows $sortedRows -ColumnCount $script:NomenclatureOutputColumnCount `
            -ProgressCallback $ProgressCallback
    }
    [void]$messages.Add("Fichier écrit : $resolvedOutput ($sortedRowCount ligne(s)).")
    Invoke-CleanupProgress -Callback $ProgressCallback -Message ("Fichier ecrit : {0} ({1} ligne(s))" -f $resolvedOutput, $sortedRowCount)

    return [PSCustomObject]@{
        Success     = $true
        V1Path      = $resolvedV1Display
        V2Path      = $resolvedV2Display
        OutputPath  = $resolvedOutput
        OutputRows  = @()
        RowCount    = $sortedRowCount
        Stats       = $stats
        Warnings    = $warnings.ToArray()
        Messages    = $messages.ToArray()
        PreviewOnly = $false
        CleanFic    = [bool]$CleanFic
    }
}
