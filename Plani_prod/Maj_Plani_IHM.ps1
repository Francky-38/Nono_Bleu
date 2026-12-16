#Requires -Version 5.1
<#
.SYNOPSIS
    Interface de Maj_Plani : fenetre avec journal. Les operations sont dans Maj_Plani.ps1 (script brut, sans interface).
.PARAMETER AutoClose
    Mode automatique (Planificateur) : fenetre invisible, journal ecrit sur la sortie standard, fermeture a la fin.
#>
param([switch]$AutoClose)

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

$ihmDir = Split-Path -Parent $MyInvocation.MyCommand.Path
. (Join-Path $ihmDir 'Maj_Plani.ps1') -NoRun
$form = New-Object System.Windows.Forms.Form
$form.Text = 'Maj_Plani'
$form.StartPosition = 'CenterScreen'
$form.FormBorderStyle = 'FixedDialog'
$form.MaximizeBox = $false
$form.ClientSize = New-Object System.Drawing.Size(760, 520)
$form.Font = New-Object System.Drawing.Font('Segoe UI', 9)
$form.BackColor = [System.Drawing.Color]::White

$iconPath = Join-Path $nonoRoot 'IHM_NONO\nono bleu.ico'
if (Test-Path -LiteralPath $iconPath -PathType Leaf) {
    $form.Icon = New-Object System.Drawing.Icon($iconPath)
}

$logLabel = New-Object System.Windows.Forms.Label
$logLabel.Text = 'Journal :'
$logLabel.AutoSize = $true
$logLabel.Location = New-Object System.Drawing.Point(16, 16)
[void]$form.Controls.Add($logLabel)

$logBox = New-Object System.Windows.Forms.RichTextBox
$logBox.ReadOnly = $true
$logBox.Location = New-Object System.Drawing.Point(16, 38)
$logBox.Size = New-Object System.Drawing.Size(728, 466)
$logBox.Font = New-Object System.Drawing.Font('Consolas', 9)
$logBox.BackColor = [System.Drawing.Color]::White
$logBox.BorderStyle = 'FixedSingle'
$script:PlaniAutoClose = [bool]$AutoClose
if ($script:PlaniAutoClose) {
    # Fenetre invisible, hors ecran ; Write-PlaniLog ecrit alors sur la sortie standard.
    $form.ShowInTaskbar = $false
    $form.StartPosition = 'Manual'
    $form.Location = New-Object System.Drawing.Point(-32000, -32000)
    $form.Opacity = 0
    $script:PlaniLogBox = $null
}
else {
    $script:PlaniLogBox = $logBox
}
[void]$form.Controls.Add($logBox)

if (-not ('Nono.PlaniWindow' -as [type])) {
    Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
namespace Nono {
    public static class PlaniWindow {
        [DllImport("user32.dll")] public static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);
        [DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr hWnd);
        public static void Reveal(IntPtr handle) {
            ShowWindow(handle, 9);
            ShowWindow(handle, 5);
            SetForegroundWindow(handle);
        }
    }
}
'@
}

# Copie vers le projet autonome Plani_prod (PlaniProdDir dans _CONFIG\plani_prod.ps1).
# Cette interface n'est pas copiee : elle ne tourne que dans Nono_bleu.
function Copy-PlaniToStandaloneProject {
    param(
        $Config,
        [Parameter(Mandatory = $true)][string]$NonoRoot
    )

    $target = ''
    if ($null -ne $Config -and $Config.ContainsKey('PlaniProdDir') -and $null -ne $Config.PlaniProdDir) {
        $target = ([string]$Config.PlaniProdDir).Trim().Trim('"')
    }
    if ([string]::IsNullOrWhiteSpace($target)) {
        Write-PlaniLog -Text 'Projet Plani_prod non indiqué (PlaniProdDir) : copie ignorée.' -ColorName 'Gold'
        return
    }
    $files = @(
        '_CONFIG\plani_prod.ps1',
        '_DATA\Auteurs.csv',
        '_DATA\modele.json',
        '_DATA\commandes-db.zip',
        '_DATA\postes.json',
        'Plani_prod\Maj_Plani.ps1'
    )
    foreach ($folder in @('', '_CONFIG', '_DATA', '_DATA\EXPORTS', 'Plani_prod')) {
        $folderPath = Join-Path $target $folder
        if (Test-Path -LiteralPath $folderPath -PathType Container) { continue }
        try {
            New-Item -ItemType Directory -Path $folderPath -Force -ErrorAction Stop | Out-Null
            Write-PlaniLog -Text ('Dossier créé : ' + $folderPath) -ColorName 'Blue'
        }
        catch {
            Write-PlaniLog -Text ('AVERTISSEMENT : dossier non créé ' + $folderPath + ' : ' + $_.Exception.Message) -ColorName 'Gold'
        }
    }
    $copied = 0
    foreach ($relative in $files) {
        $source = Join-Path $NonoRoot $relative
        $destination = Join-Path $target $relative
        if (-not (Test-Path -LiteralPath $source -PathType Leaf)) {
            Write-PlaniLog -Text ('AVERTISSEMENT : fichier à copier introuvable : ' + $source) -ColorName 'Gold'
            continue
        }
        try {
            $destinationDir = Split-Path -Parent $destination
            if (-not (Test-Path -LiteralPath $destinationDir -PathType Container)) {
                New-Item -ItemType Directory -Path $destinationDir -Force | Out-Null
            }
            Copy-Item -LiteralPath $source -Destination $destination -Force -ErrorAction Stop
            $copied++
        }
        catch {
            Write-PlaniLog -Text ('AVERTISSEMENT : copie impossible vers ' + $destination + ' : ' + $_.Exception.Message) -ColorName 'Gold'
        }
    }
    Write-PlaniLog -Text ('Projet Plani_prod : ' + $copied + '/' + $files.Count + ' fichier(s) copié(s) vers ' + $target) -ColorName 'Green'
}

$form.Add_Shown({
    if (-not $script:PlaniAutoClose) { [Nono.PlaniWindow]::Reveal($form.Handle) }
    $form.Cursor = [System.Windows.Forms.Cursors]::WaitCursor
    try {
        if ($null -ne $script:PlaniLogBox) { $script:PlaniLogBox.Clear() }
        try {
            $copyConfig = Import-PlaniConfig -LiteralPath $configPath
            Copy-PlaniToStandaloneProject -Config $copyConfig -NonoRoot $nonoRoot
        }
        catch {
            Write-PlaniLog -Text ('AVERTISSEMENT : copie vers Plani_prod impossible : ' + $_.Exception.Message) -ColorName 'Gold'
        }
        Invoke-PlaniMaj
    }
    finally {
        if (-not $form.IsDisposed) {
            $form.Cursor = [System.Windows.Forms.Cursors]::Default
            if ($script:PlaniAutoClose) { $form.Close() }
        }
    }
})
[void]$form.ShowDialog()
$form.Dispose()
