Add-Type -AssemblyName PresentationCore

# Recuperer le chemin du dossier ou se trouve le script
$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$projectsRoot = Split-Path -Parent $scriptDir
$configPath = Join-Path $projectsRoot '_CONFIG\histo_pp.ps1'

# Journal dans Nono_bleu\_DATA\EXPORTS
$dataDir = Join-Path $projectsRoot '_DATA'
$exportsDir = Join-Path $dataDir 'EXPORTS'
if (-not (Test-Path -LiteralPath $exportsDir -PathType Container)) {
    New-Item -ItemType Directory -Path $exportsDir -Force | Out-Null
}
$historiquePath = Join-Path $exportsDir 'HistoPP.csv'
$legacyPaths = @(
    (Join-Path $dataDir 'HistoPP.csv')
    (Join-Path $scriptDir 'HistoPP.csv')
)
foreach ($legacyPath in $legacyPaths) {
    if ((Test-Path -LiteralPath $legacyPath -PathType Leaf) -and -not (Test-Path -LiteralPath $historiquePath -PathType Leaf)) {
        Move-Item -LiteralPath $legacyPath -Destination $historiquePath -Force
    }
}
$header = 'Horodatage;Contenu'

function Get-HistoPpNormalizedClipboard {
    param([AllowNull()][string]$Value)
    if ($null -eq $Value) {
        return ''
    }
    return $Value.Replace('"', "'")
}

function ConvertTo-HistoPpClipboardField {
    param([AllowNull()][string]$Value)
    $safe = Get-HistoPpNormalizedClipboard -Value $Value
    return '"' + $safe + '"'
}

function ConvertFrom-HistoPpClipboardField {
    param([AllowNull()][string]$Value)
    if ([string]::IsNullOrEmpty($Value)) {
        return ''
    }
    if ($Value.Length -ge 2 -and $Value[0] -eq [char]'"' -and $Value[$Value.Length - 1] -eq [char]'"') {
        return $Value.Substring(1, $Value.Length - 2)
    }
    return $Value
}

function Test-HistoPpQuotedFieldOpen {
    param([string]$Field)
    if ([string]::IsNullOrEmpty($Field) -or $Field[0] -ne [char]'"') {
        return $false
    }
    if ($Field.Length -ge 2 -and $Field[$Field.Length - 1] -eq [char]'"') {
        return $false
    }
    return $true
}

$retentionDays = 1
if (Test-Path -LiteralPath $configPath -PathType Leaf) {
    . $configPath | Out-Null
    if ($Config -and $null -ne $Config.RetentionDays) {
        $retentionDays = [double]$Config.RetentionDays
    }
}
if ($retentionDays -lt 0) {
    $retentionDays = 1
}

$cutoff = (Get-Date).AddDays(-$retentionDays)
$kept = New-Object System.Collections.Generic.List[string]
$totalRecords = 0

if (Test-Path -LiteralPath $historiquePath -PathType Leaf) {
    $lines = @(Get-Content -LiteralPath $historiquePath -Encoding UTF8)
    $current = $null
    $currentDate = $null
    $inQuotedField = $false
    foreach ($line in $lines) {
        if ($inQuotedField) {
            if ($null -ne $current) {
                $current = $current + [Environment]::NewLine + $line
            }
            if ($line.EndsWith('"')) {
                $inQuotedField = $false
            }
            continue
        }
        if ($line -eq $header) {
            continue
        }
        if ($line -match '^(\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2});(.*)$') {
            if ($null -ne $current) {
                $totalRecords++
                if ($null -ne $currentDate -and $currentDate -ge $cutoff) {
                    [void]$kept.Add($current)
                }
            }
            $parsed = [datetime]::MinValue
            if ([datetime]::TryParseExact(
                    $Matches[1],
                    'yyyy-MM-dd HH:mm:ss',
                    [cultureinfo]::InvariantCulture,
                    [System.Globalization.DateTimeStyles]::None,
                    [ref]$parsed)) {
                $currentDate = $parsed
            }
            else {
                $currentDate = $null
            }
            $current = $line
            $inQuotedField = Test-HistoPpQuotedFieldOpen -Field $Matches[2]
        }
        elseif ($null -ne $current) {
            $current = $current + [Environment]::NewLine + $line
        }
    }
    if ($null -ne $current) {
        $totalRecords++
        if ($null -ne $currentDate -and $currentDate -ge $cutoff) {
            [void]$kept.Add($current)
        }
    }
}

$removed = $totalRecords - $kept.Count
$out = New-Object System.Collections.Generic.List[string]
[void]$out.Add($header)
foreach ($row in $kept) {
    [void]$out.Add($row)
}
$out | Set-Content -LiteralPath $historiquePath -Encoding UTF8

$dernierTexte = ''
if ($kept.Count -gt 0) {
    $sep = $kept[$kept.Count - 1].IndexOf(';')
    if ($sep -ge 0) {
        $dernierTexte = ConvertFrom-HistoPpClipboardField -Value $kept[$kept.Count - 1].Substring($sep + 1)
    }
}

Write-Host ("Purge : {0} enregistrement(s) de plus de {1} jour(s). Conserves : {2}." -f $removed, $retentionDays, $kept.Count)
Write-Host "Surveillance du presse-papiers... (Ctrl+C pour arrêter)"
while ($true) {
    try {
        $texte = Get-HistoPpNormalizedClipboard -Value ([Windows.Clipboard]::GetText())
        if ($texte -and $texte -ne $dernierTexte) {
            $Horodatage = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
            $ligne = $Horodatage + ';' + (ConvertTo-HistoPpClipboardField -Value $texte)
            $ligne | Out-File -FilePath $historiquePath -Append -Encoding UTF8
            Write-Host "Nouveau contenu détecté et enregistré."
            $dernierTexte = $texte
        }
    } catch {
        # Ignore les erreurs (ex: presse-papiers vide ou non texte)
    }
    Start-Sleep -Milliseconds 500
}
