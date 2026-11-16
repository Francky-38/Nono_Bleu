#Requires -Version 5.1
<#
.SYNOPSIS
    Bascule les configurations Nono_bleu\_CONFIG entre profils Maison et Iveco.

.DESCRIPTION
    Les fichiers "prefix - Maison.ps1" / "prefix - Iveco.ps1" sont des variantes.
    Le fichier actif utilise par les programmes est "prefix.ps1".
    Cette application copie la variante choisie vers le fichier actif.
#>
[CmdletBinding()]
param(
    [ValidateSet('Maison', 'Iveco')]
    [string]$Profile
)

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

try {
    $Host.UI.RawUI.BackgroundColor = 'White'
    $Host.UI.RawUI.ForegroundColor = 'Black'
    Clear-Host
}
catch {
}

$configRoot = $PSScriptRoot
$script:ProfileSuffixes = @('Maison', 'Iveco')

function Get-ConfigFileHash {
    param([string]$Path)
    if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) {
        return $null
    }
    return (Get-FileHash -LiteralPath $Path -Algorithm SHA256).Hash
}

function Get-ConfigProfilePairs {
    param([string]$Root)

    $pairs = @()
    $files = @(Get-ChildItem -LiteralPath $Root -Filter '*.ps1' -File -ErrorAction SilentlyContinue)

    $prefixMap = @{}
    foreach ($file in $files) {
        foreach ($suffix in $script:ProfileSuffixes) {
            $token = " - $suffix.ps1"
            $name = [string]$file.Name
            if ($name.Length -ge $token.Length -and $name.Substring($name.Length - $token.Length).Equals($token, [System.StringComparison]::OrdinalIgnoreCase)) {
                $prefix = $name.Substring(0, $name.Length - $token.Length)
                if (-not [string]::IsNullOrWhiteSpace($prefix)) {
                    $prefixMap[$prefix] = $true
                }
            }
        }
    }

    foreach ($prefix in ($prefixMap.Keys | Sort-Object)) {
        $activePath = Join-Path $Root ($prefix + '.ps1')
        $maisonPath = Join-Path $Root ($prefix + ' - Maison.ps1')
        $ivecoPath = Join-Path $Root ($prefix + ' - Iveco.ps1')
        $activeHash = Get-ConfigFileHash -Path $activePath
        $maisonHash = Get-ConfigFileHash -Path $maisonPath
        $ivecoHash = Get-ConfigFileHash -Path $ivecoPath

        $detected = 'Inconnu'
        if ($null -ne $activeHash) {
            if ($null -ne $maisonHash -and $activeHash -eq $maisonHash) {
                $detected = 'Maison'
            }
            elseif ($null -ne $ivecoHash -and $activeHash -eq $ivecoHash) {
                $detected = 'Iveco'
            }
            elseif (($null -ne $maisonHash) -or ($null -ne $ivecoHash)) {
                $detected = 'Personnalise'
            }
        }
        else {
            $detected = 'Absent'
        }

        $pairs += [pscustomobject]@{
            Prefix      = $prefix
            ActivePath  = $activePath
            MaisonPath  = $maisonPath
            IvecoPath   = $ivecoPath
            HasMaison   = (Test-Path -LiteralPath $maisonPath -PathType Leaf)
            HasIveco    = (Test-Path -LiteralPath $ivecoPath -PathType Leaf)
            Detected    = $detected
        }
    }

    return $pairs
}

function Get-OverallProfile {
    param([object[]]$Pairs)

    $detected = @($Pairs | ForEach-Object { $_.Detected } | Where-Object { $_ -in @('Maison', 'Iveco') } | Select-Object -Unique)
    if ($detected.Count -eq 1) {
        return [string]$detected[0]
    }
    if ($detected.Count -gt 1) {
        return 'Mixte'
    }
    return 'Inconnu'
}

function Set-ConfigProfile {
    param(
        [Parameter(Mandatory = $true)]
        [ValidateSet('Maison', 'Iveco')]
        [string]$Profile,
        [object[]]$Pairs
    )

    $messages = New-Object System.Collections.Generic.List[string]
    $applied = 0
    $skipped = 0

    foreach ($pair in $Pairs) {
        $source = if ($Profile -eq 'Maison') { $pair.MaisonPath } else { $pair.IvecoPath }
        if (-not (Test-Path -LiteralPath $source -PathType Leaf)) {
            [void]$messages.Add("Ignore $($pair.Prefix) : variante '$Profile' absente.")
            $skipped++
            continue
        }

        Copy-Item -LiteralPath $source -Destination $pair.ActivePath -Force
        [void]$messages.Add("OK  $($pair.Prefix).ps1 <- $($pair.Prefix) - $Profile.ps1")
        $applied++
    }

    return [pscustomobject]@{
        Applied  = $applied
        Skipped  = $skipped
        Messages = @($messages)
    }
}

# Mode CLI direct
if ($PSBoundParameters.ContainsKey('Profile') -and -not [string]::IsNullOrWhiteSpace($Profile)) {
    $pairs = @(Get-ConfigProfilePairs -Root $configRoot)
    if ($pairs.Count -eq 0) {
        throw "Aucune variante ' - Maison.ps1' / ' - Iveco.ps1' trouvee dans $configRoot"
    }
    $result = Set-ConfigProfile -Profile $Profile -Pairs $pairs
    $result.Messages | ForEach-Object { Write-Host $_ }
    Write-Host "Profil applique : $Profile ($($result.Applied) fichier(s))"
    exit 0
}

# ---------- GUI ----------
function Refresh-UiState {
    $script:Pairs = @(Get-ConfigProfilePairs -Root $configRoot)
    $listBox.Items.Clear()
    foreach ($pair in $script:Pairs) {
        $flags = @()
        if ($pair.HasMaison) { $flags += 'Maison' }
        if ($pair.HasIveco) { $flags += 'Iveco' }
        $line = '{0,-20} actif={1,-12} variantes=[{2}]' -f $pair.Prefix, $pair.Detected, ($flags -join ', ')
        [void]$listBox.Items.Add($line)
    }

    $overall = Get-OverallProfile -Pairs $script:Pairs
    $statusLabel.Text = "Profil actif detecte : $overall"
    if ($overall -eq 'Maison') {
        $radioMaison.Checked = $true
        $statusLabel.ForeColor = [System.Drawing.Color]::DarkGreen
    }
    elseif ($overall -eq 'Iveco') {
        $radioIveco.Checked = $true
        $statusLabel.ForeColor = [System.Drawing.Color]::DarkBlue
    }
    else {
        $statusLabel.ForeColor = [System.Drawing.Color]::DarkOrange
    }
}

$form = New-Object System.Windows.Forms.Form
$form.Text = 'Configuration Nono_bleu - profil station'
$form.StartPosition = 'CenterScreen'
$form.FormBorderStyle = 'FixedDialog'
$form.MaximizeBox = $false
$form.ClientSize = New-Object System.Drawing.Size(640, 420)

$title = New-Object System.Windows.Forms.Label
$title.Text = 'Choisir le parametrage de la station'
$title.Font = New-Object System.Drawing.Font('Segoe UI', 12, [System.Drawing.FontStyle]::Bold)
$title.AutoSize = $true
$title.Location = New-Object System.Drawing.Point(20, 16)
[void]$form.Controls.Add($title)

$info = New-Object System.Windows.Forms.Label
$info.Text = "Les variantes ""prefix - Maison.ps1"" / ""prefix - Iveco.ps1"" sont copiees vers ""prefix.ps1"" (fichier utilise par les programmes)."
$info.AutoSize = $false
$info.Width = 600
$info.Height = 40
$info.Location = New-Object System.Drawing.Point(20, 48)
[void]$form.Controls.Add($info)

$statusLabel = New-Object System.Windows.Forms.Label
$statusLabel.AutoSize = $true
$statusLabel.Location = New-Object System.Drawing.Point(20, 96)
$statusLabel.Font = New-Object System.Drawing.Font('Segoe UI', 10, [System.Drawing.FontStyle]::Bold)
[void]$form.Controls.Add($statusLabel)

$radioMaison = New-Object System.Windows.Forms.RadioButton
$radioMaison.Text = 'Maison'
$radioMaison.Location = New-Object System.Drawing.Point(24, 130)
$radioMaison.AutoSize = $true
$radioMaison.Font = New-Object System.Drawing.Font('Segoe UI', 11)
[void]$form.Controls.Add($radioMaison)

$radioIveco = New-Object System.Windows.Forms.RadioButton
$radioIveco.Text = 'Iveco'
$radioIveco.Location = New-Object System.Drawing.Point(160, 130)
$radioIveco.AutoSize = $true
$radioIveco.Font = New-Object System.Drawing.Font('Segoe UI', 11)
[void]$form.Controls.Add($radioIveco)

$listLabel = New-Object System.Windows.Forms.Label
$listLabel.Text = 'Fichiers concernes :'
$listLabel.Location = New-Object System.Drawing.Point(20, 170)
$listLabel.AutoSize = $true
[void]$form.Controls.Add($listLabel)

$listBox = New-Object System.Windows.Forms.ListBox
$listBox.Location = New-Object System.Drawing.Point(20, 194)
$listBox.Size = New-Object System.Drawing.Size(600, 140)
$listBox.Font = New-Object System.Drawing.Font('Consolas', 9)
[void]$form.Controls.Add($listBox)

$applyButton = New-Object System.Windows.Forms.Button
$applyButton.Text = 'Appliquer le profil'
$applyButton.Location = New-Object System.Drawing.Point(20, 350)
$applyButton.Size = New-Object System.Drawing.Size(600, 36)
$applyButton.BackColor = [System.Drawing.Color]::LightBlue
[void]$form.Controls.Add($applyButton)

$applyButton.Add_Click({
    $selected = if ($radioMaison.Checked) { 'Maison' } elseif ($radioIveco.Checked) { 'Iveco' } else { '' }
    if ([string]::IsNullOrWhiteSpace($selected)) {
        [System.Windows.Forms.MessageBox]::Show('Choisissez Maison ou Iveco.', 'Information', 'OK', 'Information') | Out-Null
        return
    }

    $confirm = [System.Windows.Forms.MessageBox]::Show(
        ("Appliquer le profil '{0}' ?`nLes fichiers actifs (prefix.ps1) seront remplaces par les variantes correspondantes." -f $selected),
        'Confirmation',
        'YesNo',
        'Question')
    if ($confirm -ne [System.Windows.Forms.DialogResult]::Yes) {
        return
    }

    try {
        $result = Set-ConfigProfile -Profile $selected -Pairs $script:Pairs
        Refresh-UiState
        $detail = ($result.Messages -join [Environment]::NewLine)
        [System.Windows.Forms.MessageBox]::Show(
            ("Profil {0} applique.`n{1} fichier(s) mis a jour, {2} ignore(s).`n`n{3}" -f $selected, $result.Applied, $result.Skipped, $detail),
            'Configuration',
            'OK',
            'Information') | Out-Null
    }
    catch {
        [System.Windows.Forms.MessageBox]::Show($_.Exception.Message, 'Erreur', 'OK', 'Error') | Out-Null
    }
})

Refresh-UiState
[void]$form.ShowDialog()
