#Requires -Version 5.1

$script:CompilV1IndexColumnIndex = 4      # colonne 5 V1 : index de jointure
$script:CompilCopiedColumnCount = 19      # colonnes 1-19 recopiees telles quelles
$script:CompilCol20ColumnIndex = 19       # colonne 20 sortie : col1_col2
$script:CompilOutputValueColumnIndex = 20 # colonne 21 sortie : SOP
$script:CompilOutputColumnCount = 21
$script:CompilCleanFicKeyIndexes = @(0, 1, 2, 3, 4, 6, 8, 9, 11)  # 1,2,3,4,5,7,9,10,12
$script:CompilQuantityColumnIndex = 13    # colonne 14
$script:CompilPlanColumnIndex = 16        # colonne 17 (Q) : ref de plan -> renommee Evol_plan
$script:CompilPlanDescColumnIndex = 17    # colonne 18 (R) : desc du plan -> renommee Plans (Plans du Cycle)
$script:CompilPlanHeaderName = 'Evol_plan'
$script:CompilPlansHeaderName = 'Plans'
$script:CompilPlansListFileName = 'Lst_plans_boost.txt'
$script:CompilCol20HeaderName = 'SecPos'
$script:CompilSopHeaderName = 'SOP'
$script:CompilSopPdfRewriteBase = 'https://ifrann01wbcp02v/Fichier/SOPT/'

$script:CompareCorePath = Join-Path (Split-Path -Parent (Split-Path -Parent $PSScriptRoot)) 'compare_export\lib\NomenclatureCompareCore.ps1'
if (-not (Test-Path -LiteralPath $script:CompareCorePath -PathType Leaf)) {
    throw "Bibliothèque compare_export introuvable : $($script:CompareCorePath)"
}
. $script:CompareCorePath

function Get-CompilConfigPath {
    $nonoRoot = Split-Path -Parent (Split-Path -Parent (Split-Path -Parent $PSScriptRoot))
    return (Join-Path $nonoRoot '_CONFIG\compil.ps1')
}

function Get-CompilConfig {
    $configPath = Get-CompilConfigPath
    $sopIndexColumn = 6
    $sopValueColumn = 21
    $nonoRoot = Split-Path -Parent (Split-Path -Parent (Split-Path -Parent $PSScriptRoot))
    $soptZipPath = Join-Path $nonoRoot '_DATA\SOPT.zip'
    $soptHttpBase = $script:CompilSopPdfRewriteBase
    $soptConfigPath = Join-Path $nonoRoot '_CONFIG\sopt.ps1'

    if (Test-Path -LiteralPath $soptConfigPath -PathType Leaf) {
        $soptLoaded = . $soptConfigPath
        if ($null -ne $soptLoaded -and $soptLoaded -is [hashtable]) {
            if ($soptLoaded.ContainsKey('ExtractXmlDataPath') -and -not [string]::IsNullOrWhiteSpace([string]$soptLoaded.ExtractXmlDataPath)) {
                $soptZipPath = [string]$soptLoaded.ExtractXmlDataPath
                if ([System.IO.Path]::GetExtension($soptZipPath) -ine '.zip') {
                    $soptZipPath = $soptZipPath + '.zip'
                }
            }
            if ($soptLoaded.ContainsKey('SoptRootPath') -and [string]$soptLoaded.SoptRootPath -match '^(?i)https?://') {
                $soptHttpBase = ([string]$soptLoaded.SoptRootPath).TrimEnd('/') + '/'
            }
        }
    }

    if (Test-Path -LiteralPath $configPath -PathType Leaf) {
        $loaded = . $configPath
        if ($null -ne $loaded -and $loaded -is [hashtable]) {
            if ($loaded.ContainsKey('SopIndexColumn') -and $null -ne $loaded.SopIndexColumn) {
                $sopIndexColumn = [int]$loaded.SopIndexColumn
            }
            if ($loaded.ContainsKey('SopValueColumn') -and $null -ne $loaded.SopValueColumn) {
                $sopValueColumn = [int]$loaded.SopValueColumn
            }
            if ($loaded.ContainsKey('SoptZipPath') -and -not [string]::IsNullOrWhiteSpace([string]$loaded.SoptZipPath)) {
                $soptZipPath = [string]$loaded.SoptZipPath
            }
            if ($loaded.ContainsKey('SoptHttpBase') -and -not [string]::IsNullOrWhiteSpace([string]$loaded.SoptHttpBase)) {
                $soptHttpBase = ([string]$loaded.SoptHttpBase).TrimEnd('/') + '/'
            }
        }
    }

    if ($sopIndexColumn -lt 1) {
        throw "Config compil : SopIndexColumn invalide ($sopIndexColumn). Attendu >= 1."
    }
    if ($sopValueColumn -lt 1) {
        throw "Config compil : SopValueColumn invalide ($sopValueColumn). Attendu >= 1."
    }

    return [PSCustomObject]@{
        ConfigPath      = $configPath
        SopIndexColumn  = $sopIndexColumn
        SopValueColumn  = $sopValueColumn
        SopIndexIndex   = $sopIndexColumn - 1
        SopValueIndex   = $sopValueColumn - 1
        SopColumnCount  = [Math]::Max(20, [Math]::Max($sopIndexColumn, $sopValueColumn))
        SoptZipPath     = $soptZipPath
        SoptHttpBase    = $soptHttpBase
    }
}

function Get-CompilColumn20Value {
    param(
        [AllowEmptyString()]
        [AllowEmptyCollection()]
        [string[]]$Fields
    )

    $col1 = ''
    $col2 = ''
    if ($null -ne $Fields -and $Fields.Count -gt 0 -and $null -ne $Fields[0]) {
        $col1 = ([string]$Fields[0]).Trim()
    }
    if ($null -ne $Fields -and $Fields.Count -gt 1 -and $null -ne $Fields[1]) {
        $col2 = ([string]$Fields[1]).Trim()
    }

    if ([string]::IsNullOrWhiteSpace($col1)) {
        return ''
    }

    $suffix = $col2
    $number = 0
    if ([int]::TryParse($col2, [ref]$number) -and $number -ge 0) {
        $suffix = $number.ToString('00')
    }
    elseif ([string]::IsNullOrWhiteSpace($col2)) {
        $suffix = '00'
    }

    return ($col1 + '_' + $suffix)
}

function Get-CompilIndexKey {
    param(
        [AllowEmptyString()]
        [AllowNull()]
        $Value
    )

    if ($null -eq $Value) {
        return ''
    }

    $text = ([string]$Value).Trim()
    if ([string]::IsNullOrWhiteSpace($text)) {
        return ''
    }

    $number = 0.0
    if ([double]::TryParse($text, [System.Globalization.NumberStyles]::Any, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$number)) {
        $rounded = [Math]::Round($number, 0, [MidpointRounding]::AwayFromZero)
        if ([Math]::Abs($number - $rounded) -lt 0.0000001) {
            return $rounded.ToString('0', [System.Globalization.CultureInfo]::InvariantCulture)
        }
    }

    return $text
}

function Test-SopFilePath {
    param(
        [AllowEmptyString()]
        [AllowNull()]
        [string]$Value
    )

    if ([string]::IsNullOrWhiteSpace($Value)) {
        return $false
    }

    if ($Value -match '[\\/]') { return $true }
    if ($Value -match '^[A-Za-z]:') { return $true }
    if ($Value -match '(?i)^file:') { return $true }
    if ($Value -match '(?i)\.(pptx?|xlsx?|xlsb|xlsm|pdf|docx?)$') { return $true }
    return $false
}

function Get-SopHyperlinkPath {
    param(
        [AllowEmptyString()]
        [AllowNull()]
        [string]$Value
    )

    if ([string]::IsNullOrWhiteSpace($Value)) {
        return ''
    }

    $invisible = '[\u200B-\u200F\u202A-\u202E\u2066-\u2069\uFEFF]'
    $text = ([string]$Value) -replace $invisible, ''
    $text = $text.Trim()
    if ([string]::IsNullOrWhiteSpace($text)) {
        return ''
    }

    $extracted = $null
    if ($text -match '(?i)(?:LIEN_HYPERTEXTE|HYPERLINK)\s*\(\s*"([^"]*)"') {
        $extracted = $Matches[1]
    }
    elseif ($text -match "(?i)(?:LIEN_HYPERTEXTE|HYPERLINK)\s*\(\s*'([^']*)'") {
        $extracted = $Matches[1]
    }
    elseif ($text.StartsWith('=') -and $text -match '"([^"]+)"') {
        $extracted = $Matches[1]
    }
    elseif ($text -match '^"(.*)"$') {
        $extracted = $Matches[1]
    }
    else {
        $extracted = $text
    }

    $extracted = ([string]$extracted) -replace $invisible, ''
    $extracted = $extracted.Trim()
    if (-not (Test-SopFilePath -Value $extracted)) {
        return ''
    }
    return $extracted
}

function Get-SopOpenXmlHyperlinkFormula {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Url,
        [string]$Display
    )

    $urlText = $Url.Replace(',', '.')
    $displayText = if ([string]::IsNullOrWhiteSpace($Display)) { $urlText } else { $Display.Replace(',', '.') }
    $escapedUrl = $urlText.Replace('"', '""')
    $escapedDisplay = $displayText.Replace('"', '""')
    return ('=HYPERLINK("{0}","{1}")' -f $escapedUrl, $escapedDisplay)
}

function Get-SopHyperlinkFormula {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Path
    )

    return (Get-SopOpenXmlHyperlinkFormula -Url $Path -Display $Path)
}

function Get-SoptLienHypertexteFormula {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Url,
        [Parameter(Mandatory = $true)]
        [string]$Display
    )

    return (Get-SopOpenXmlHyperlinkFormula -Url $Url -Display $Display)
}

function Get-CompilSoptFileStem {
    param([string]$FileName)

    if ([string]::IsNullOrWhiteSpace($FileName)) {
        return ''
    }
    $name = [System.IO.Path]::GetFileName($FileName.Trim())
    if ([string]::IsNullOrWhiteSpace($name)) {
        return ''
    }
    return [System.IO.Path]::GetFileNameWithoutExtension($name)
}

function Get-CompilSoptCyclePrefix {
    param([string]$Stem)

    if ([string]::IsNullOrWhiteSpace($Stem)) {
        return ''
    }
    if ($Stem -match '^(.*)_\d{3}$') {
        return $Matches[1]
    }
    return ''
}

function Select-CompilSoptLatestIndice {
    param([object[]]$Hits)

    $best = $null
    foreach ($hit in $Hits) {
        if ($null -eq $hit) {
            continue
        }
        if ($null -eq $best) {
            $best = $hit
            continue
        }
        $rankCompare = ([int]$hit.VersionRank).CompareTo([int]$best.VersionRank)
        if ($rankCompare -gt 0) {
            $best = $hit
            continue
        }
        if ($rankCompare -lt 0) {
            continue
        }
        if ($hit.HasDate -and $best.HasDate) {
            $dateCompare = ([datetime]$hit.Date).CompareTo([datetime]$best.Date)
            if ($dateCompare -gt 0) {
                $best = $hit
                continue
            }
            if ($dateCompare -lt 0) {
                continue
            }
        }
        if ([string]::Compare([string]$hit.Sop, [string]$best.Sop, [StringComparison]::OrdinalIgnoreCase) -gt 0) {
            $best = $hit
        }
    }
    return $best
}

function Select-CompilSoptEarliestDate {
    param([object[]]$Hits)

    $best = $null
    foreach ($hit in $Hits) {
        if ($null -eq $hit -or -not $hit.HasDate) {
            continue
        }
        if ($null -eq $best) {
            $best = $hit
            continue
        }
        $dateCompare = ([datetime]$hit.Date).CompareTo([datetime]$best.Date)
        if ($dateCompare -lt 0) {
            $best = $hit
            continue
        }
        if ($dateCompare -gt 0) {
            continue
        }
        $rankCompare = ([int]$hit.VersionRank).CompareTo([int]$best.VersionRank)
        if ($rankCompare -gt 0) {
            $best = $hit
            continue
        }
        if ($rankCompare -lt 0) {
            continue
        }
        if ([string]::Compare([string]$hit.Sop, [string]$best.Sop, [StringComparison]::OrdinalIgnoreCase) -gt 0) {
            $best = $hit
        }
    }
    return $best
}

function Select-CompilSoptLatestDate {
    param([object[]]$Hits)

    $best = $null
    foreach ($hit in $Hits) {
        if ($null -eq $hit -or -not $hit.HasDate) {
            continue
        }
        if ($null -eq $best) {
            $best = $hit
            continue
        }
        $dateCompare = ([datetime]$hit.Date).CompareTo([datetime]$best.Date)
        if ($dateCompare -gt 0) {
            $best = $hit
            continue
        }
        if ($dateCompare -lt 0) {
            continue
        }
        $rankCompare = ([int]$hit.VersionRank).CompareTo([int]$best.VersionRank)
        if ($rankCompare -gt 0) {
            $best = $hit
            continue
        }
        if ($rankCompare -lt 0) {
            continue
        }
        if ([string]::Compare([string]$hit.Sop, [string]$best.Sop, [StringComparison]::OrdinalIgnoreCase) -gt 0) {
            $best = $hit
        }
    }
    return $best
}

function Select-CompilSoptFirstName {
    param([object[]]$Hits)

    $best = $null
    foreach ($hit in $Hits) {
        if ($null -eq $hit) {
            continue
        }
        if ($null -eq $best) {
            $best = $hit
            continue
        }
        if ([string]::Compare([string]$hit.Sop, [string]$best.Sop, [StringComparison]::OrdinalIgnoreCase) -lt 0) {
            $best = $hit
        }
    }
    return $best
}

function Select-CompilSoptHitInFamily {
    param(
        [object[]]$Hits,
        [switch]$AcrossFamilies
    )

    $today = (Get-Date).Date
    $applicable = New-Object System.Collections.Generic.List[object]
    $future = New-Object System.Collections.Generic.List[object]
    $versioned = New-Object System.Collections.Generic.List[object]
    $plain = New-Object System.Collections.Generic.List[object]

    foreach ($hit in $Hits) {
        if ($null -eq $hit) {
            continue
        }
        if ($hit.HasDate -and ([datetime]$hit.Date) -le $today) {
            [void]$applicable.Add($hit)
            continue
        }
        if ($hit.HasDate -and ([datetime]$hit.Date) -gt $today) {
            [void]$future.Add($hit)
            continue
        }
        if ($hit.IsVersioned) {
            [void]$versioned.Add($hit)
            continue
        }
        [void]$plain.Add($hit)
    }

    if ($applicable.Count -gt 0) {
        if ($AcrossFamilies) {
            return (Select-CompilSoptLatestDate -Hits @($applicable.ToArray()))
        }
        return (Select-CompilSoptLatestIndice -Hits @($applicable.ToArray()))
    }
    if ($future.Count -gt 0) {
        return (Select-CompilSoptEarliestDate -Hits @($future.ToArray()))
    }
    if ($versioned.Count -gt 0) {
        return (Select-CompilSoptLatestIndice -Hits @($versioned.ToArray()))
    }
    return (Select-CompilSoptFirstName -Hits @($plain.ToArray()))
}

function Get-CompilSoptPreferredHit {
    param([object[]]$Hits)

    $list = @($Hits | Where-Object { $null -ne $_ -and -not [string]::IsNullOrWhiteSpace([string]$_.Formula) })
    if ($list.Count -eq 0) {
        return $null
    }
    if ($list.Count -eq 1) {
        return $list[0]
    }

    $groups = @{}
    foreach ($hit in $list) {
        $base = [string]$hit.BaseName
        if ([string]::IsNullOrWhiteSpace($base)) {
            $base = [string]$hit.Sop
        }
        $key = $base.ToUpperInvariant()
        if (-not $groups.ContainsKey($key)) {
            $groups[$key] = New-Object System.Collections.Generic.List[object]
        }
        [void]$groups[$key].Add($hit)
    }

    $winners = New-Object System.Collections.Generic.List[object]
    foreach ($group in $groups.Values) {
        $chosen = Select-CompilSoptHitInFamily -Hits @($group.ToArray())
        if ($null -ne $chosen) {
            [void]$winners.Add($chosen)
        }
    }
    if ($winners.Count -le 1) {
        if ($winners.Count -eq 0) {
            return $null
        }
        return $winners[0]
    }
    return (Select-CompilSoptHitInFamily -Hits @($winners.ToArray()) -AcrossFamilies)
}

function New-CompilSoptFallbackLookup {
    param(
        [Parameter(Mandatory = $true)]
        [object]$Config
    )

    $exact = New-Object 'System.Collections.Generic.Dictionary[string,string]' ([StringComparer]::OrdinalIgnoreCase)
    $byCycle = New-Object 'System.Collections.Generic.Dictionary[string,object]' ([StringComparer]::OrdinalIgnoreCase)
    $byReference = New-Object 'System.Collections.Generic.Dictionary[string,object]' ([StringComparer]::OrdinalIgnoreCase)
    $result = [PSCustomObject]@{
        Exact        = $exact
        ByCycle      = $byCycle
        ByReference  = $byReference
        ZipPath      = [string]$Config.SoptZipPath
        EntryCount   = 0
        Loaded       = $false
        Warning      = ''
    }

    $zipPath = [string]$Config.SoptZipPath
    if ([string]::IsNullOrWhiteSpace($zipPath) -or -not (Test-Path -LiteralPath $zipPath -PathType Leaf)) {
        $result.Warning = "Base SOPT introuvable ($zipPath) : pas de complement colonne 21."
        return $result
    }

    $soptCore = Join-Path (Split-Path -Parent (Split-Path -Parent (Split-Path -Parent $PSScriptRoot))) '_ROBOTS\drainer\lib\SoptDrainerCore.ps1'
    if (-not (Test-Path -LiteralPath $soptCore -PathType Leaf)) {
        $result.Warning = "SoptDrainerCore introuvable : $soptCore"
        return $result
    }
    if (-not (Test-Path -Path 'function:ConvertTo-SoptSlimEntries')) {
        . $soptCore
    }

    $index = Import-SoptIndexFromZip -ZipPath $zipPath
    $entries = ConvertTo-SoptSlimEntries -Index $index

    $httpBase = [string]$Config.SoptHttpBase
    if ([string]::IsNullOrWhiteSpace($httpBase)) {
        $httpBase = $script:CompilSopPdfRewriteBase
    }
    $httpBase = $httpBase.TrimEnd('/') + '/'

    foreach ($entry in $entries) {
        $sopName = ''
        if ($null -ne $entry.PSObject.Properties['SOP'] -and -not [string]::IsNullOrWhiteSpace([string]$entry.SOP)) {
            $sopName = [System.IO.Path]::GetFileName(([string]$entry.SOP).Trim())
        }
        if ([string]::IsNullOrWhiteSpace($sopName) -and $null -ne $entry.PSObject.Properties['Path']) {
            $sopName = Get-SopPathFileName -Path ([string]$entry.Path)
        }
        if ([string]::IsNullOrWhiteSpace($sopName)) {
            continue
        }

        $url = $httpBase + $sopName
        $formula = Get-SoptLienHypertexteFormula -Url $url -Display $sopName
        $stem = Get-CompilSoptFileStem -FileName $sopName
        $identity = Get-SoptVersionIdentity -FileName $sopName
        $applicationDate = Get-SoptItemApplicationDate -Item $entry
        $baseName = [string]$identity.BaseName
        if ([string]::IsNullOrWhiteSpace($baseName)) {
            $baseName = $stem
        }

        if ($identity.IsVersioned) {
            foreach ($key in @($sopName, $stem)) {
                if (-not [string]::IsNullOrWhiteSpace($key) -and -not $exact.ContainsKey($key)) {
                    [void]$exact.Add($key, $formula)
                }
            }
        }
        elseif (-not [string]::IsNullOrWhiteSpace($sopName) -and -not $exact.ContainsKey($sopName)) {
            [void]$exact.Add($sopName, $formula)
        }

        $hit = [PSCustomObject]@{
            Sop         = $sopName
            Formula     = $formula
            HasDate     = ($null -ne $applicationDate)
            Date        = $(if ($null -ne $applicationDate) { [datetime]$applicationDate } else { [datetime]::MinValue })
            VersionRank = [int]$identity.VersionRank
            IsVersioned = [bool]$identity.IsVersioned
            BaseName    = $baseName
        }

        if (-not [string]::IsNullOrWhiteSpace($baseName)) {
            if (-not $byCycle.ContainsKey($baseName)) {
                $byCycle[$baseName] = New-Object System.Collections.Generic.List[object]
            }
            [void]$byCycle[$baseName].Add($hit)
        }

        $references = @()
        if ($null -ne $entry.PSObject.Properties['References'] -and $null -ne $entry.References) {
            $references = [string[]]$entry.References
        }
        foreach ($refText in $references) {
            $refKey = Get-CompilIndexKey -Value $refText
            if ([string]::IsNullOrWhiteSpace($refKey)) {
                continue
            }
            if (-not $byReference.ContainsKey($refKey)) {
                $byReference[$refKey] = New-Object System.Collections.Generic.List[object]
            }
            [void]$byReference[$refKey].Add($hit)
        }
        $result.EntryCount++
    }

    $result.Loaded = $true
    return $result
}

function Resolve-CompilSoptFallbackFormula {
    param(
        [Parameter(Mandatory = $true)]
        [object]$Lookup,
        [string]$Key
    )

    if ($null -eq $Lookup -or -not $Lookup.Loaded -or [string]::IsNullOrWhiteSpace($Key)) {
        return ''
    }

    if ($Key -match '(?i)_\d{3}(\.pptx)?$' -and $Lookup.Exact.ContainsKey($Key)) {
        return [string]$Lookup.Exact[$Key]
    }

    if ($Lookup.ByCycle.ContainsKey($Key)) {
        $chosen = Get-CompilSoptPreferredHit -Hits $Lookup.ByCycle[$Key].ToArray()
        if ($null -ne $chosen) {
            return [string]$chosen.Formula
        }
    }

    if ($Lookup.Exact.ContainsKey($Key)) {
        return [string]$Lookup.Exact[$Key]
    }

    if ($Key -notmatch '(?i)\.pptx$' -and $Lookup.Exact.ContainsKey($Key + '.pptx')) {
        return [string]$Lookup.Exact[$Key + '.pptx']
    }

    if ($null -ne $Lookup.PSObject.Properties['ByReference'] -and $null -ne $Lookup.ByReference -and $Lookup.ByReference.ContainsKey($Key)) {
        $chosen = Get-CompilSoptPreferredHit -Hits $Lookup.ByReference[$Key].ToArray()
        if ($null -ne $chosen) {
            return [string]$chosen.Formula
        }
    }

    return ''
}

function Get-SopHyperlinkFormulaParts {
    param(
        [AllowEmptyString()]
        [AllowNull()]
        [string]$Value
    )

    if ([string]::IsNullOrWhiteSpace($Value)) {
        return $null
    }

    $text = ([string]$Value).Trim()
    if (-not $text.StartsWith('=')) {
        return $null
    }

    $rest = $text.Substring(1).TrimStart()
    if ($rest -notmatch '(?i)^(LIEN_HYPERTEXTE|HYPERLINK)\s*\(') {
        return $null
    }

    $functionName = $Matches[1]
    $openIdx = $text.IndexOf('(')
    if ($openIdx -lt 0) {
        return $null
    }

    $args = New-Object System.Collections.Generic.List[string]
    $separator = ';'
    $i = $openIdx + 1
    $n = $text.Length

    while ($i -lt $n) {
        while ($i -lt $n -and [char]::IsWhiteSpace($text[$i])) {
            $i++
        }
        if ($i -ge $n -or $text[$i] -eq ')') {
            break
        }

        $quote = $text[$i]
        if ($quote -ne '"' -and $quote -ne "'") {
            return $null
        }

        $i++
        $sb = New-Object System.Text.StringBuilder
        while ($i -lt $n) {
            if ($text[$i] -eq $quote) {
                if ($quote -eq '"' -and ($i + 1) -lt $n -and $text[$i + 1] -eq '"') {
                    [void]$sb.Append('"')
                    $i += 2
                    continue
                }
                $i++
                break
            }
            [void]$sb.Append($text[$i])
            $i++
        }

        [void]$args.Add($sb.ToString())

        while ($i -lt $n -and [char]::IsWhiteSpace($text[$i])) {
            $i++
        }
        if ($i -lt $n -and ($text[$i] -eq ';' -or $text[$i] -eq ',')) {
            $separator = [string]$text[$i]
            $i++
        }
    }

    if ($args.Count -lt 1) {
        return $null
    }

    return [PSCustomObject]@{
        FunctionName = $functionName
        Separator    = $separator
        Path         = $args[0]
        Display      = $(if ($args.Count -ge 2) { $args[1] } else { '' })
        HasDisplay   = ($args.Count -ge 2)
    }
}

function Get-SopPathFileName {
    param(
        [AllowEmptyString()]
        [AllowNull()]
        [string]$Path
    )

    if ([string]::IsNullOrWhiteSpace($Path)) {
        return ''
    }

    $clean = ([string]$Path).Trim()
    $query = $clean.IndexOf('?')
    if ($query -ge 0) {
        $clean = $clean.Substring(0, $query)
    }
    $hash = $clean.IndexOf('#')
    if ($hash -ge 0) {
        $clean = $clean.Substring(0, $hash)
    }

    $slash = [Math]::Max($clean.LastIndexOf('/'), $clean.LastIndexOf([char]'\'))
    if ($slash -ge 0) {
        return $clean.Substring($slash + 1)
    }

    return $clean
}

function Test-SopPdfFileName {
    param(
        [AllowEmptyString()]
        [AllowNull()]
        [string]$FileName
    )

    if ([string]::IsNullOrWhiteSpace($FileName)) {
        return $false
    }

    return (($FileName.Replace(',', '.')) -match '(?i)\.pdf$')
}

function Get-SopPdfRewriteFileName {
    param(
        [Parameter(Mandatory = $true)]
        [string]$FileName
    )

    $stem = $FileName.Replace(',', '.')
    if ($stem -match '(?i)\.pdf$') {
        $stem = $stem.Substring(0, $stem.Length - 4)
    }

    if ($stem.Length -gt 13) {
        $stem = $stem.Substring($stem.Length - 13)
    }

    if ($stem.Length -gt 3) {
        $stem = $stem.Substring(0, $stem.Length - 3) + '_' + $stem.Substring($stem.Length - 3)
    }

    return ($stem.Replace(',', '.') + '.pptx')
}

function Convert-SopFormulaQuotedCommas {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Formula
    )

    $sb = New-Object System.Text.StringBuilder
    $inQuote = $false
    $quote = [char]0
    $n = $Formula.Length

    for ($i = 0; $i -lt $n; $i++) {
        $ch = $Formula[$i]
        if (-not $inQuote -and ($ch -eq '"' -or $ch -eq "'")) {
            $inQuote = $true
            $quote = $ch
            [void]$sb.Append($ch)
            continue
        }

        if ($inQuote -and $ch -eq $quote) {
            if ($quote -eq '"' -and ($i + 1) -lt $n -and $Formula[$i + 1] -eq '"') {
                [void]$sb.Append('""')
                $i++
                continue
            }
            $inQuote = $false
            [void]$sb.Append($ch)
            continue
        }

        if ($inQuote -and $ch -eq ',') {
            [void]$sb.Append('.')
            continue
        }

        [void]$sb.Append($ch)
    }

    return $sb.ToString()
}

function Get-SopHyperlinkOutputValue {
    param(
        [AllowEmptyString()]
        [AllowNull()]
        [string]$Value
    )

    $invisible = '[\u200B-\u200F\u202A-\u202E\u2066-\u2069\uFEFF]'
    $text = if ($null -eq $Value) { '' } else { ([string]$Value) -replace $invisible, '' }
    $text = $text.Trim()
    if ([string]::IsNullOrWhiteSpace($text)) {
        return ''
    }

    $parts = Get-SopHyperlinkFormulaParts -Value $text
    if ($null -eq $parts -or [string]::IsNullOrWhiteSpace($parts.Path)) {
        return ''
    }

    $fileName = Get-SopPathFileName -Path $parts.Path
    if (Test-SopPdfFileName -FileName $fileName) {
        $newName = Get-SopPdfRewriteFileName -FileName $fileName
        $newPath = $script:CompilSopPdfRewriteBase + $newName
        return (Get-SopOpenXmlHyperlinkFormula -Url $newPath -Display $newName)
    }

    $display = if ($parts.HasDisplay -and -not [string]::IsNullOrWhiteSpace($parts.Display)) {
        $parts.Display
    }
    else {
        $parts.Path
    }
    return (Get-SopOpenXmlHyperlinkFormula -Url $parts.Path -Display $display)
}

function Merge-CompilSopFiles {
    param(
        [Parameter(Mandatory = $true)]
        [string[]]$Paths,

        [Parameter(Mandatory = $true)]
        [object]$Config,

        [bool]$HasHeader = $true,

        [scriptblock]$ProgressCallback
    )

    $messages = New-Object System.Collections.Generic.List[string]
    $warnings = New-Object System.Collections.Generic.List[string]
    $allRows = New-Object System.Collections.Generic.List[object]
    $header = $null

    for ($i = 0; $i -lt $Paths.Count; $i++) {
        $fileLabel = if ($Paths.Count -eq 1) { 'SOP' } else { "SOP fichier $($i + 1)" }
        Invoke-CleanupProgress -Callback $ProgressCallback -Message ("Chargement $fileLabel...")
        $import = Import-XlsxSheetAsRows -Path $Paths[$i] -ExpectedColumnCount $Config.SopColumnCount `
            -HasHeader $HasHeader -SourceLabel $fileLabel -PreferFormula -ProgressCallback $ProgressCallback

        foreach ($warning in @($import.Warnings)) {
            [void]$warnings.Add($warning)
        }

        if ($i -eq 0) {
            $header = $import.Header
        }

        foreach ($row in $import.Rows) {
            [void]$allRows.Add($row)
        }

        [void]$messages.Add("$fileLabel : $($import.Rows.Count) ligne(s) de données.")
    }

    if ($Paths.Count -gt 1) {
        [void]$messages.Add("SOP fusionné : $($allRows.Count) ligne(s) de données.")
    }

    return [PSCustomObject]@{
        Header   = $header
        Rows     = $allRows
        Messages = @($messages.ToArray())
        Warnings = @($warnings.ToArray())
    }
}

function New-CompilSopLookup {
    param(
        [Parameter(Mandatory = $true)]
        [object]$SopTable,

        [Parameter(Mandatory = $true)]
        [object]$Config
    )

    $lookup = New-Object 'System.Collections.Generic.Dictionary[string,string]' ([StringComparer]::OrdinalIgnoreCase)
    $emptyKeys = 0
    $duplicates = 0
    $extracted = 0
    $unparsed = 0

    foreach ($row in $SopTable.Rows) {
        $fields = $row.Fields
        if ($Config.SopIndexIndex -ge $fields.Count) {
            continue
        }

        $key = Get-CompilIndexKey -Value $fields[$Config.SopIndexIndex]
        if ([string]::IsNullOrWhiteSpace($key)) {
            $emptyKeys++
            continue
        }

        $rawValue = ''
        if ($Config.SopValueIndex -lt $fields.Count -and $null -ne $fields[$Config.SopValueIndex]) {
            $rawValue = [string]$fields[$Config.SopValueIndex]
        }

        $outputValue = Get-SopHyperlinkOutputValue -Value $rawValue
        if ([string]::IsNullOrWhiteSpace($outputValue)) {
            $unparsed++
            continue
        }

        if ($lookup.ContainsKey($key)) {
            $duplicates++
        }
        else {
            [void]$lookup.Add($key, $outputValue)
            $extracted++
        }
    }

    return [PSCustomObject]@{
        Lookup     = $lookup
        EmptyKeys  = $emptyKeys
        Duplicates = $duplicates
        Extracted  = $extracted
        Unparsed   = $unparsed
    }
}

function Get-CompilCleanFicKey {
    param(
        [AllowNull()]
        [AllowEmptyString()]
        [AllowEmptyCollection()]
        $Fields
    )

    return Get-NomenclatureMatchKey -Fields $Fields -KeyIndexes $script:CompilCleanFicKeyIndexes
}

function Get-CompilFieldText {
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

function ConvertTo-CompilQuantityNumber {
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

function Format-CompilQuantityValue {
    param([double]$Value)

    $rounded = [Math]::Round($Value, 6)
    if ([Math]::Abs($rounded - [Math]::Round($rounded, 0)) -lt 0.0000001) {
        return ([Math]::Round($rounded, 0)).ToString('0', [System.Globalization.CultureInfo]::InvariantCulture)
    }
    return $rounded.ToString('0.######', [System.Globalization.CultureInfo]::InvariantCulture)
}

function Invoke-CompilCleanFic {
    param(
        [Parameter(Mandatory = $true)]
        [object]$Table,

        [Parameter(Mandatory = $true)]
        [string]$SourceLabel,

        [scriptblock]$ProgressCallback
    )

    $messages = New-Object System.Collections.Generic.List[string]
    $warnings = New-Object System.Collections.Generic.List[string]
    $sourceRows = $Table.Rows
    $count = 0
    if ($null -ne $sourceRows) {
        $count = [int]$sourceRows.Count
    }

    $normalized = New-Object System.Collections.Generic.List[object]
    for ($i = 0; $i -lt $count; $i++) {
        $row = $sourceRows[$i]
        $row.Fields = Get-NomenclatureFieldArray -Values $row.Fields
        [void]$normalized.Add($row)
    }

    Invoke-CleanupProgress -Callback $ProgressCallback -Message ("Clean-Fic $SourceLabel : doublons col. 20 differente...")
    $col20ByKey = @{}
    foreach ($row in $normalized) {
        $key = Get-CompilCleanFicKey -Fields $row.Fields
        $col20 = Get-CompilFieldText -Fields $row.Fields -Index $script:CompilCol20ColumnIndex
        if (-not $col20ByKey.ContainsKey($key)) {
            $col20ByKey[$key] = New-Object 'System.Collections.Generic.HashSet[string]'
        }
        [void]$col20ByKey[$key].Add($col20)
    }

    $collapseCol20Keys = New-Object 'System.Collections.Generic.HashSet[string]'
    foreach ($key in $col20ByKey.Keys) {
        if ($col20ByKey[$key].Count -gt 1) {
            [void]$collapseCol20Keys.Add($key)
        }
    }

    $keptAfterCol20 = New-Object System.Collections.Generic.List[object]
    $seenCol20 = New-Object 'System.Collections.Generic.HashSet[string]'
    $removedCol20 = 0
    foreach ($row in $normalized) {
        $key = Get-CompilCleanFicKey -Fields $row.Fields
        if ($collapseCol20Keys.Contains($key)) {
            if (-not $seenCol20.Add($key)) {
                $removedCol20++
                continue
            }
        }
        [void]$keptAfterCol20.Add($row)
    }
    [void]$messages.Add("Doublons col. 20 differente : $removedCol20 ligne(s) supprimee(s) (cles 1,2,3,4,5,7,9,10,12).")

    Invoke-CleanupProgress -Callback $ProgressCallback -Message ("Clean-Fic $SourceLabel : vidage colonne 20...")
    foreach ($row in $keptAfterCol20) {
        $row.Fields[$script:CompilCol20ColumnIndex] = ''
    }
    [void]$messages.Add('Colonne 20 videe.')

    Invoke-CleanupProgress -Callback $ProgressCallback -Message ("Clean-Fic $SourceLabel : somme des quantites (col. 14)...")
    $qtyBySign = @{}
    $countBySign = @{}
    foreach ($row in $keptAfterCol20) {
        $key = Get-CompilCleanFicKey -Fields $row.Fields
        $qty = ConvertTo-CompilQuantityNumber -Value (Get-CompilFieldText -Fields $row.Fields -Index $script:CompilQuantityColumnIndex)
        $sign = '0'
        if ($qty -gt 0) { $sign = '+' }
        elseif ($qty -lt 0) { $sign = '-' }
        $signKey = $key + [char]0x1F + $sign
        if (-not $qtyBySign.ContainsKey($signKey)) {
            $qtyBySign[$signKey] = 0.0
            $countBySign[$signKey] = 0
        }
        $qtyBySign[$signKey] = [double]$qtyBySign[$signKey] + $qty
        $countBySign[$signKey] = [int]$countBySign[$signKey] + 1
    }

    $finalRows = New-Object System.Collections.Generic.List[object]
    $seenQty = New-Object 'System.Collections.Generic.HashSet[string]'
    $removedQty = 0
    $summedGroups = 0
    foreach ($row in $keptAfterCol20) {
        $key = Get-CompilCleanFicKey -Fields $row.Fields
        $qty = ConvertTo-CompilQuantityNumber -Value (Get-CompilFieldText -Fields $row.Fields -Index $script:CompilQuantityColumnIndex)
        $sign = '0'
        if ($qty -gt 0) { $sign = '+' }
        elseif ($qty -lt 0) { $sign = '-' }
        $signKey = $key + [char]0x1F + $sign
        if ([int]$countBySign[$signKey] -le 1) {
            [void]$finalRows.Add($row)
            continue
        }
        if (-not $seenQty.Add($signKey)) {
            $removedQty++
            continue
        }
        $row.Fields[$script:CompilQuantityColumnIndex] = Format-CompilQuantityValue -Value ([double]$qtyBySign[$signKey])
        $summedGroups++
        [void]$finalRows.Add($row)
    }
    [void]$messages.Add("Doublons restants : $removedQty ligne(s) supprimee(s), $summedGroups groupe(s) avec somme col. 14 (positifs et negatifs separes).")

    $Table | Add-Member -MemberType NoteProperty -Name Rows -Value $finalRows -Force

    return [PSCustomObject]@{
        Table        = $Table
        RemovedCount = ($removedCol20 + $removedQty)
        Messages     = @($messages.ToArray())
        Warnings     = @($warnings.ToArray())
    }
}

function ConvertTo-CompilPlanText {
    # Texte sur une ligne, sans les separateurs de la base (; et |)
    param([AllowNull()][AllowEmptyString()]$Value)

    if ($null -eq $Value) { return '' }
    $text = [string]$Value
    $text = $text -replace '[;|\r\n\t]+', ' '
    $text = $text -replace '\s{2,}', ' '
    return $text.Trim()
}

function New-CompilPlanBase {
    # Base Cycle -> Plans construite avec les lignes sans Section (colonne A vide) qui ont une
    # ref de plan (colonne Q). Syntaxe de la valeur Plans : "plan;desc|plan;desc|..."
    # (colonne Q = plan, colonne R = description du plan, ordre d'apparition, doublons ignores).
    param(
        [AllowNull()]
        [AllowEmptyCollection()]
        $NoSectionRows,

        [AllowNull()]
        [AllowEmptyCollection()]
        $TableRows
    )

    $lists = New-Object 'System.Collections.Generic.Dictionary[string,System.Collections.Generic.List[string]]'
    $order = New-Object System.Collections.Generic.List[string]
    $lineCount = 0

    $candidates = New-Object System.Collections.Generic.List[object]
    if ($null -ne $NoSectionRows) {
        foreach ($row in $NoSectionRows) {
            if ($null -ne $row) { [void]$candidates.Add($row) }
        }
    }
    # Fichiers CSV : les lignes sans Section restent dans la table
    if ($null -ne $TableRows) {
        foreach ($row in $TableRows) {
            if ($null -eq $row) { continue }
            if ([string]::IsNullOrWhiteSpace((Get-CompilFieldText -Fields $row.Fields -Index 0))) {
                [void]$candidates.Add($row)
            }
        }
    }

    foreach ($row in $candidates) {
        if (-not [string]::IsNullOrWhiteSpace((Get-CompilFieldText -Fields $row.Fields -Index 0))) { continue }
        $plan = ConvertTo-CompilPlanText (Get-CompilFieldText -Fields $row.Fields -Index $script:CompilPlanColumnIndex)
        if ([string]::IsNullOrWhiteSpace($plan)) { continue }
        $cycle = Get-CompilFieldText -Fields $row.Fields -Index $script:CompilV1IndexColumnIndex
        if ([string]::IsNullOrWhiteSpace($cycle)) { continue }
        $desc = ConvertTo-CompilPlanText (Get-CompilFieldText -Fields $row.Fields -Index $script:CompilPlanDescColumnIndex)
        $entry = $plan + ';' + $desc

        if (-not $lists.ContainsKey($cycle)) {
            $lists[$cycle] = New-Object System.Collections.Generic.List[string]
            [void]$order.Add($cycle)
        }
        $lineCount++
        if (-not $lists[$cycle].Contains($entry)) {
            [void]$lists[$cycle].Add($entry)
        }
    }

    $map = @{}
    $items = New-Object System.Collections.Generic.List[object]
    foreach ($cycle in $order) {
        $plans = ($lists[$cycle].ToArray()) -join '|'
        $map[$cycle] = $plans
        [void]$items.Add([PSCustomObject]@{
            Cycle = $cycle
            Plans = $plans
        })
    }

    return [PSCustomObject]@{
        Map       = $map
        Items     = $items
        LineCount = $lineCount
    }
}

function Invoke-CompilExport {    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string[]]$V1Path,

        [AllowEmptyCollection()]
        [AllowNull()]
        [string[]]$SopPath,

        [Parameter(Mandatory = $true)]
        [string]$OutputPath,

        [bool]$HasHeader = $true,

        [switch]$PreviewOnly,

        [switch]$CleanFic,

        [switch]$SoptComplement,

        [scriptblock]$ProgressCallback
    )

    $warnings = New-Object System.Collections.Generic.List[string]
    $messages = New-Object System.Collections.Generic.List[string]
    $config = Get-CompilConfig
    [void]$messages.Add("Config SOP : index colonne $($config.SopIndexColumn), valeur colonne $($config.SopValueColumn).")
    if (Test-Path -LiteralPath $config.ConfigPath -PathType Leaf) {
        [void]$messages.Add("Fichier config : $($config.ConfigPath)")
    }
    else {
        [void]$warnings.Add("Config compil introuvable ($($config.ConfigPath)) : colonnes SOP 5 et 20 par défaut.")
    }

    $v1Paths = Get-NomenclatureInputPathList -Paths $V1Path -SourceLabel 'V1'
    $resolvedV1Display = ($v1Paths -join ' + ')

    $sopPaths = @()
    $providedSop = @(@($SopPath) | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
    if ($providedSop.Count -gt 0) {
        $sopPaths = Get-NomenclatureInputPathList -Paths $SopPath -SourceLabel 'SOP'
    }
    $resolvedSopDisplay = if ($sopPaths.Count -gt 0) { ($sopPaths -join ' + ') } else { '(aucun fichier SOP)' }

    $resolvedOutput = [System.IO.Path]::GetFullPath($OutputPath)
    if ([System.IO.Path]::GetExtension($resolvedOutput) -notin @('.xlsx', '.xlsm')) {
        $resolvedOutput = [System.IO.Path]::ChangeExtension($resolvedOutput, '.xlsx')
    }

    Invoke-CleanupProgress -Callback $ProgressCallback -Message 'Chargement V1...'
    $mergeV1 = Merge-NomenclatureInputFiles -Paths $v1Paths -SourceLabel 'V1' -HasHeader $HasHeader -ProgressCallback $ProgressCallback
    foreach ($message in $mergeV1.Messages) { [void]$messages.Add($message) }
    foreach ($warning in $mergeV1.Warnings) { [void]$warnings.Add($warning) }
    $v1Table = $mergeV1.Table

    # Base Cycle / Plans : lignes sans Section (col. A vide) avec une ref de plan (col. Q)
    $noSectionRows = $null
    if ($null -ne $v1Table.PSObject.Properties['NoSectionRows']) {
        $noSectionRows = $v1Table.NoSectionRows
    }
    $planBase = New-CompilPlanBase -NoSectionRows $noSectionRows -TableRows $v1Table.Rows
    [void]$messages.Add("Base Cycle / Plans : $($planBase.Items.Count) cycle(s), $($planBase.LineCount) ligne(s) de plan (lignes sans Section).")

    if ($CleanFic) {
        [void]$messages.Add('Clean-Fic active : 1) doublons 1,2,3,4,5,7,9,10,12 / col.20 differente  2) vide col.20  3) somme col.14 positives et negatives a part.')
        $cleanV1 = Invoke-CompilCleanFic -Table $v1Table -SourceLabel 'V1' -ProgressCallback $ProgressCallback
        $v1Table = $cleanV1.Table
        foreach ($message in $cleanV1.Messages) { [void]$messages.Add("Clean-Fic V1 : $message") }
        foreach ($warning in $cleanV1.Warnings) { [void]$warnings.Add("Clean-Fic V1 : $warning") }
        [void]$messages.Add("Clean-Fic V1 : $($cleanV1.RemovedCount) ligne(s) supprimée(s).")
    }

    foreach ($warning in $v1Table.Warnings) { [void]$warnings.Add($warning) }
    [void]$messages.Add("V1 en mémoire : $($v1Table.Rows.Count) ligne(s).")

    $sopLookup = $null
    if ($sopPaths.Count -gt 0) {
        $mergeSop = Merge-CompilSopFiles -Paths $sopPaths -Config $config -HasHeader $HasHeader -ProgressCallback $ProgressCallback
        foreach ($message in $mergeSop.Messages) { [void]$messages.Add($message) }
        foreach ($warning in $mergeSop.Warnings) { [void]$warnings.Add($warning) }

        Invoke-CleanupProgress -Callback $ProgressCallback -Message 'Index SOP / extraction des liens...'
        $sopLookup = New-CompilSopLookup -SopTable $mergeSop -Config $config
        [void]$messages.Add("SOP : $($sopLookup.Extracted) lien(s) extraits, $($sopLookup.Lookup.Count) index unique(s).")
        if ($sopLookup.EmptyKeys -gt 0) {
            [void]$messages.Add("SOP : $($sopLookup.EmptyKeys) ligne(s) sans index (colonne $($config.SopIndexColumn)) ignorée(s).")
        }
        if ($sopLookup.Unparsed -gt 0) {
            [void]$warnings.Add("SOP : $($sopLookup.Unparsed) ligne(s) sans formule LIEN_HYPERTEXTE/HYPERLINK en colonne $($config.SopValueColumn).")
        }
        if ($sopLookup.Duplicates -gt 0) {
            [void]$warnings.Add("SOP : $($sopLookup.Duplicates) index en double (premiere valeur conservee).")
        }
    }
    else {
        [void]$messages.Add('Aucun fichier SOP : jointure Excel ignoree, colonne 21 non alimentee par ces fichiers.')
        $sopLookup = New-CompilSopLookup -SopTable ([PSCustomObject]@{
            Header   = $null
            Rows     = @()
            Messages = @()
            Warnings = @()
        }) -Config $config
    }

    $soptLookup = $null
    if ($SoptComplement) {
        Invoke-CleanupProgress -Callback $ProgressCallback -Message 'Chargement base SOPT.zip pour complement colonne 21...'
        $soptLookup = New-CompilSoptFallbackLookup -Config $config
        if ($soptLookup.Loaded) {
            [void]$messages.Add("SOPT.zip : $($soptLookup.EntryCount) SOP indexee(s) ($($soptLookup.ZipPath)).")
        }
        elseif (-not [string]::IsNullOrWhiteSpace($soptLookup.Warning)) {
            [void]$warnings.Add($soptLookup.Warning)
        }
    }
    else {
        [void]$messages.Add('Complement SOPT.zip desactive : colonne 21 uniquement via les fichiers SOP.')
    }

    Invoke-CleanupProgress -Callback $ProgressCallback -Message 'Colonnes 20-21 videes, depot col1_col2 et SOP...'
    $outputRows = New-Object System.Collections.Generic.List[object]
    $matched = 0
    $soptFilled = 0
    $col20Filled = 0
    $noKey = 0
    $plansFilled = 0
    $plansRefs = New-Object System.Collections.Generic.List[string]
    $plansRefsSeen = New-Object 'System.Collections.Generic.HashSet[string]'

    foreach ($row in $v1Table.Rows) {
        $outFields = New-Object string[] $script:CompilOutputColumnCount
        for ($i = 0; $i -lt $script:CompilOutputColumnCount; $i++) {
            $outFields[$i] = ''
        }
        $copyCount = $script:CompilCopiedColumnCount
        if ($copyCount -gt $row.Fields.Count) {
            $copyCount = $row.Fields.Count
        }
        for ($i = 0; $i -lt $copyCount; $i++) {
            if ($null -ne $row.Fields[$i]) {
                $outFields[$i] = [string]$row.Fields[$i]
            }
        }

        $outFields[$script:CompilCol20ColumnIndex] = ''
        $col20Value = Get-CompilColumn20Value -Fields $row.Fields
        if (-not [string]::IsNullOrWhiteSpace($col20Value)) {
            $outFields[$script:CompilCol20ColumnIndex] = $col20Value
            $col20Filled++
        }

        $outFields[$script:CompilOutputValueColumnIndex] = ''

        $key = Get-CompilIndexKey -Value $outFields[$script:CompilV1IndexColumnIndex]

        if ([string]::IsNullOrWhiteSpace($key)) {
            $noKey++
        }
        elseif ($sopLookup.Lookup.ContainsKey($key)) {
            $sopPath = $sopLookup.Lookup[$key]
            if (-not [string]::IsNullOrWhiteSpace($sopPath)) {
                $outFields[$script:CompilOutputValueColumnIndex] = $sopPath
                $matched++
            }
        }

        if ($SoptComplement -and [string]::IsNullOrWhiteSpace($outFields[$script:CompilOutputValueColumnIndex]) -and -not [string]::IsNullOrWhiteSpace($key)) {
            $fallback = Resolve-CompilSoptFallbackFormula -Lookup $soptLookup -Key $key
            if (-not [string]::IsNullOrWhiteSpace($fallback)) {
                $outFields[$script:CompilOutputValueColumnIndex] = $fallback
                $soptFilled++
            }
        }

        # Derniere etape : colonne R (Plans) = Plans trouves pour le Cycle de la ligne
        $outFields[$script:CompilPlanDescColumnIndex] = ''
        $cycleText = $outFields[$script:CompilV1IndexColumnIndex].Trim()
        if (-not [string]::IsNullOrWhiteSpace($cycleText) -and $planBase.Map.ContainsKey($cycleText)) {
            $outFields[$script:CompilPlanDescColumnIndex] = [string]$planBase.Map[$cycleText]
            $plansFilled++
            foreach ($entry in ([string]$planBase.Map[$cycleText]).Split('|')) {
                $planRef = $entry.Split(';')[0].Trim()
                if (-not [string]::IsNullOrWhiteSpace($planRef) -and $plansRefsSeen.Add($planRef)) {
                    [void]$plansRefs.Add($planRef)
                }
            }
        }

        [void]$outputRows.Add([PSCustomObject]@{
            Fields = $outFields
        })
    }

    [void]$messages.Add("Colonne 20 (col1_col2) : $col20Filled / $($v1Table.Rows.Count).")
    [void]$messages.Add("Colonne R (Plans) renseignee : $plansFilled / $($v1Table.Rows.Count).")
    [void]$messages.Add("Lignes V1 appariees SOP : $matched / $($v1Table.Rows.Count).")
    if ($SoptComplement) {
        [void]$messages.Add("Colonne 21 completee via SOPT.zip : $soptFilled / $($v1Table.Rows.Count).")
        Invoke-CleanupProgress -Callback $ProgressCallback -Message ("Colonne 20 : {0}/{1} | SOP : {2}/{1} | SOPT.zip : {3}/{1}" -f $col20Filled, $v1Table.Rows.Count, $matched, $soptFilled)
    }
    else {
        Invoke-CleanupProgress -Callback $ProgressCallback -Message ("Colonne 20 : {0}/{1} | SOP colonne 21 : {2}/{1}" -f $col20Filled, $v1Table.Rows.Count, $matched)
    }
    if ($noKey -gt 0) {
        [void]$messages.Add("Lignes V1 sans index colonne 5 : $noKey.")
    }

    $rowCount = $outputRows.Count

    if ($PreviewOnly) {
        [void]$messages.Add('Aperçu uniquement : aucun fichier écrit.')
        Invoke-CleanupProgress -Callback $ProgressCallback -Message 'Apercu uniquement : aucun fichier ecrit.'
        return [PSCustomObject]@{
            Success    = $true
            V1Path     = $resolvedV1Display
            SopPath    = $resolvedSopDisplay
            OutputPath = $resolvedOutput
            RowCount   = $rowCount
            Matched    = $matched
            SoptFilled = $soptFilled
            Warnings   = $warnings.ToArray()
            Messages   = $messages.ToArray()
            PreviewOnly = $true
            CleanFic   = [bool]$CleanFic
            PlanBase   = $planBase
        }
    }

    $outputHeader = New-Object string[] $script:CompilOutputColumnCount
    for ($i = 0; $i -lt $script:CompilOutputColumnCount; $i++) {
        $outputHeader[$i] = ''
    }
    if ($null -ne $v1Table.Header -and $v1Table.Header.Count -gt 0) {
        $headerCopy = $script:CompilCol20ColumnIndex + 1
        if ($headerCopy -gt $v1Table.Header.Count) {
            $headerCopy = $v1Table.Header.Count
        }
        for ($i = 0; $i -lt $headerCopy; $i++) {
            $outputHeader[$i] = $v1Table.Header[$i]
        }
    }
    else {
        for ($i = 0; $i -lt ($script:CompilCol20ColumnIndex + 1); $i++) {
            $outputHeader[$i] = "Col$($i + 1)"
        }
    }
    $outputHeader[$script:CompilCol20ColumnIndex] = $script:CompilCol20HeaderName
    $outputHeader[$script:CompilOutputValueColumnIndex] = $script:CompilSopHeaderName
    $outputHeader[$script:CompilPlanColumnIndex] = $script:CompilPlanHeaderName
    $outputHeader[$script:CompilPlanDescColumnIndex] = $script:CompilPlansHeaderName

    Export-XlsxSheetFromRows -Path $resolvedOutput -Header $outputHeader `
        -Rows $outputRows -ColumnCount $script:CompilOutputColumnCount `
        -ProgressCallback $ProgressCallback
    [void]$messages.Add("Fichier écrit : $resolvedOutput ($rowCount ligne(s)).")

    # Liste des refs de plan deposees dans la colonne Plans (une par ligne), a cote du fichier de sortie
    $plansListPath = Join-Path ([System.IO.Path]::GetDirectoryName($resolvedOutput)) $script:CompilPlansListFileName
    $plansListText = ''
    if ($plansRefs.Count -gt 0) {
        $plansListText = ($plansRefs.ToArray() -join [Environment]::NewLine) + [Environment]::NewLine
    }
    [System.IO.File]::WriteAllText($plansListPath, $plansListText, (New-Object System.Text.UTF8Encoding($false)))
    [void]$messages.Add("Liste des plans : $($plansRefs.Count) ref(s) -> $plansListPath")
    Invoke-CleanupProgress -Callback $ProgressCallback -Message ("Fichier ecrit : {0} ({1} ligne(s))" -f $resolvedOutput, $rowCount)

    return [PSCustomObject]@{
        Success     = $true
        V1Path      = $resolvedV1Display
        SopPath     = $resolvedSopDisplay
        OutputPath  = $resolvedOutput
        RowCount    = $rowCount
        Matched     = $matched
        SoptFilled  = $soptFilled
        Warnings    = $warnings.ToArray()
        Messages    = $messages.ToArray()
        PreviewOnly = $false
        CleanFic    = [bool]$CleanFic
        PlanBase    = $planBase
        PlansListPath = $plansListPath
        PlansRefs   = $plansRefs.ToArray()
    }
}
