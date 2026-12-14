#Requires -Version 5.1
<#
.SYNOPSIS
    Drainer — interface de ramassage multi-sources (commandes + RefServeur).

.PARAMETER StartTab
    Onglet initial : Commandes | RefServeur | RefServeur_EG | RefServeur_NG | RefServeur_L | SOPT
#>
[CmdletBinding()]
param(
    [ValidateSet('Commandes', 'RefServeur', 'RefServeur_EG', 'RefServeur_NG', 'RefServeur_L', 'SOPT')]
    [string]$StartTab = 'Commandes'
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

$projectsRoot = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
$configRoot = Join-Path $projectsRoot '_CONFIG'
$configCommandes = Join-Path $configRoot 'commandes.ps1'
$configEg = Join-Path $configRoot 'datadoc_EG.ps1'
$configNg = Join-Path $configRoot 'datadoc_NG.ps1'
$configLocale = Join-Path $configRoot 'datadoc_L.ps1'
$configSopt = Join-Path $configRoot 'sopt.ps1'
$refCore = Join-Path $PSScriptRoot 'lib\RefServeurCore.ps1'
$soptCore = Join-Path $PSScriptRoot 'lib\SoptDrainerCore.ps1'

$suiviLib = Join-Path $projectsRoot 'Commandes_Hautes\suivi-commandes\lib\CommandeCore.ps1'
if (-not (Test-Path -LiteralPath $suiviLib)) {
    throw "Bibliothèque introuvable : $suiviLib"
}
. $suiviLib

function Get-NonoConfigFileText {
    param(
        [Parameter(Mandatory = $true)]
        [string]$LiteralPath
    )

    $bytes = [System.IO.File]::ReadAllBytes($LiteralPath)
    if ($bytes.Length -ge 3 -and $bytes[0] -eq 239 -and $bytes[1] -eq 187 -and $bytes[2] -eq 191) {
        return [System.Text.Encoding]::UTF8.GetString($bytes, 3, $bytes.Length - 3)
    }
    if ($bytes.Length -ge 2 -and $bytes[0] -eq 255 -and $bytes[1] -eq 254) {
        return [System.Text.Encoding]::Unicode.GetString($bytes, 2, $bytes.Length - 2)
    }

    $utf8Strict = New-Object System.Text.UTF8Encoding $false, $true
    try {
        return $utf8Strict.GetString($bytes)
    }
    catch {
        return [System.Text.Encoding]::GetEncoding(1252).GetString($bytes)
    }
}

function Import-NonoConfigHashtable {
    param(
        [Parameter(Mandatory = $true)]
        [string]$LiteralPath
    )

    if (-not (Test-Path -LiteralPath $LiteralPath -PathType Leaf)) {
        throw "Fichier de configuration introuvable: $LiteralPath"
    }

    $resolved = [System.IO.Path]::GetFullPath($LiteralPath)
    $configDir = [System.IO.Path]::GetDirectoryName($resolved)
    $text = Get-NonoConfigFileText -LiteralPath $resolved
    $dirLiteral = $configDir.Replace("'", "''")
    $text = $text.Replace('$PSScriptRoot', "'$dirLiteral'")

    $result = & ([scriptblock]::Create($text))
    if ($result -is [hashtable]) {
        return $result
    }

    throw "La configuration n'a pas renvoye de table : $resolved"
}

if (-not (Test-Path -LiteralPath $configCommandes)) {
    throw "Configuration commandes introuvable : $configCommandes"
}
$Config = Import-NonoConfigHashtable -LiteralPath $configCommandes
$script:CommandeDefaults = Merge-CommandeDefaults -BuiltIn (Get-CommandeBuiltInDefaults) -Overlay ([pscustomobject]$Config)

if (-not (Test-Path -LiteralPath $refCore)) {
    throw "RefServeurCore introuvable : $refCore"
}
. $refCore

if (-not (Test-Path -LiteralPath $soptCore -PathType Leaf)) {
    throw "SoptDrainerCore introuvable : $soptCore"
}
. $soptCore

function Add-LabeledControl {
    param(
        [System.Windows.Forms.Control]$Parent,
        [string]$LabelText,
        [int]$Top,
        [int]$LabelWidth = 150,
        [int]$ControlLeft = 170,
        [scriptblock]$BuildControl
    )

    $label = New-Object System.Windows.Forms.Label
    $label.Text = $LabelText
    $label.AutoSize = $false
    $label.Width = $LabelWidth
    $label.Height = 20
    $label.Location = New-Object System.Drawing.Point(16, ($Top + 4))
    [void]$Parent.Controls.Add($label)

    $control = & $BuildControl
    $control.Location = New-Object System.Drawing.Point($ControlLeft, $Top)
    [void]$Parent.Controls.Add($control)
    return $control
}

function Write-LogEntry {
    param(
        [System.Windows.Forms.RichTextBox]$LogBox,
        [string]$Text,
        [System.Drawing.Color]$Color = ([System.Drawing.Color]::Black)
    )

    try {
        $LogBox.SelectionStart = $LogBox.TextLength
        $LogBox.SelectionLength = 0
        $LogBox.SelectionColor = $Color
        $LogBox.AppendText("$Text`r`n")
        $LogBox.SelectionColor = $LogBox.ForeColor
        $LogBox.ScrollToCaret()
    }
    catch { }
}

function Write-DrainerDuration {
    param(
        [System.Windows.Forms.RichTextBox]$LogBox,
        [System.Diagnostics.Stopwatch]$Stopwatch
    )

    if ($null -eq $Stopwatch) { return }
    $Stopwatch.Stop()
    $elapsed = $Stopwatch.Elapsed
    if ($elapsed.TotalMinutes -ge 1) {
        $text = '{0} min {1:00} s' -f [int][Math]::Floor($elapsed.TotalMinutes), $elapsed.Seconds
    }
    else {
        $text = ([Math]::Round($elapsed.TotalSeconds, 1)).ToString('0.0', [cultureinfo]::GetCultureInfo('fr-FR')) + ' s'
    }
    Write-LogEntry -LogBox $LogBox -Text ('Duree du traitement : ' + $text) -Color ([System.Drawing.Color]::DarkGray)
}

function ConvertFrom-ConsoleColor {
    param([string]$Name)

    switch ($Name) {
        'Red' { return [System.Drawing.Color]::Red }
        'DarkRed' { return [System.Drawing.Color]::DarkRed }
        'Green' { return [System.Drawing.Color]::DarkGreen }
        'DarkGreen' { return [System.Drawing.Color]::DarkGreen }
        'Yellow' { return [System.Drawing.Color]::DarkGoldenrod }
        'DarkYellow' { return [System.Drawing.Color]::DarkOrange }
        'Cyan' { return [System.Drawing.Color]::DarkCyan }
        'DarkCyan' { return [System.Drawing.Color]::DarkCyan }
        'Gray' { return [System.Drawing.Color]::Gray }
        'DarkGray' { return [System.Drawing.Color]::Gray }
        'Blue' { return [System.Drawing.Color]::DarkBlue }
        'DarkBlue' { return [System.Drawing.Color]::DarkBlue }
        'Magenta' { return [System.Drawing.Color]::DarkMagenta }
        default { return [System.Drawing.Color]::Black }
    }
}

function Invoke-WithGuiHostLog {
    param(
        [System.Windows.Forms.RichTextBox]$LogBox,
        [scriptblock]$Action
    )

    $script:DrainerActiveLogBox = $LogBox
    function script:Write-Host {
        [CmdletBinding()]
        param(
            [Parameter(Position = 0, ValueFromPipeline = $true)]
            [object]$Object,
            [ConsoleColor]$ForegroundColor,
            [ConsoleColor]$BackgroundColor,
            [switch]$NoNewline
        )

        process {
            $text = if ($null -eq $Object) { '' } else { "$Object" }
            $color = if ($PSBoundParameters.ContainsKey('ForegroundColor')) {
                ConvertFrom-ConsoleColor -Name "$ForegroundColor"
            }
            else {
                [System.Drawing.Color]::Black
            }
            if ($script:DrainerActiveLogBox) {
                if ($NoNewline) {
                    $script:DrainerActiveLogBox.SelectionStart = $script:DrainerActiveLogBox.TextLength
                    $script:DrainerActiveLogBox.SelectionLength = 0
                    $script:DrainerActiveLogBox.SelectionColor = $color
                    $script:DrainerActiveLogBox.AppendText($text)
                    $script:DrainerActiveLogBox.SelectionColor = $script:DrainerActiveLogBox.ForeColor
                    $script:DrainerActiveLogBox.ScrollToCaret()
                }
                else {
                    Write-LogEntry -LogBox $script:DrainerActiveLogBox -Text $text -Color $color
                }
                try { [System.Windows.Forms.Application]::DoEvents() } catch { }
            }
        }
    }

    try {
        & $Action
    }
    finally {
        Remove-Item -Path 'function:Write-Host' -ErrorAction SilentlyContinue
        $script:DrainerActiveLogBox = $null
    }
}

function Get-SoptConfigSnapshot {
    param([string]$ConfigPath)

    $resolved = [System.IO.Path]::GetFullPath($ConfigPath)
    if (-not (Test-Path -LiteralPath $resolved)) {
        throw "Fichier de configuration introuvable: $resolved"
    }
    $Config = Import-NonoConfigHashtable -LiteralPath $resolved
    $root = ''
    if ($Config.ContainsKey('SoptRootPath') -and $null -ne $Config.SoptRootPath) {
        $root = [string]$Config.SoptRootPath
    }
    elseif ($Config.ContainsKey('ExtractionRootPath') -and $null -ne $Config.ExtractionRootPath) {
        $root = [string]$Config.ExtractionRootPath
    }

    $keepEmpty = $false
    if ($Config.ContainsKey('KeepEmptySops') -and $null -ne $Config.KeepEmptySops) {
        $keepEmpty = [bool]$Config.KeepEmptySops
    }

    $csvPath = ''
    if ($Config.ContainsKey('SoptCsvPath') -and $null -ne $Config.SoptCsvPath) {
        $csvPath = [string]$Config.SoptCsvPath
    }

    $source = 'Folder'
    if ($Config.ContainsKey('SoptSource') -and $null -ne $Config.SoptSource) {
        $sourceText = [string]$Config.SoptSource
        if ($sourceText -eq 'Csv') {
            $source = 'Csv'
        }
    }

    return [pscustomobject]@{
        ConfigPath            = $resolved
        BaseName              = [string]$Config.BaseName
        SoptRootPath          = $root
        SoptCsvPath           = $csvPath
        SoptSource            = $source
        ExtractXmlDataPath    = [string]$Config.ExtractXmlDataPath
        FormBackColor         = [string]$Config.FormBackColor
        ReferenceRegexPattern = [string]$Config.ReferenceRegexPattern
        KeepEmptySops         = $keepEmpty
    }
}

function Get-RefServeurConfigSnapshot {
    param([string]$ConfigPath)

    $resolved = [System.IO.Path]::GetFullPath($ConfigPath)
    if (-not (Test-Path -LiteralPath $resolved)) {
        throw "Fichier de configuration introuvable: $resolved"
    }
    $Config = Import-NonoConfigHashtable -LiteralPath $resolved
    return [pscustomobject]@{
        ConfigPath             = $resolved
        BaseName               = [string]$Config.BaseName
        ExtractionRootPath     = [string]$Config.ExtractionRootPath
        ExtractXmlDataPath     = [string]$Config.ExtractXmlDataPath
        FormBackColor          = [string]$Config.FormBackColor
        ReferenceRegexPattern  = [string]$Config.ReferenceRegexPattern
        SubPathStructures      = @($Config.SubPathStructures)
    }
}

# ---------- Form + tabs ----------
$form = New-Object System.Windows.Forms.Form
$form.Text = 'Drainer - Ramassage des donnees'
$form.StartPosition = 'CenterScreen'
$form.FormBorderStyle = 'FixedDialog'
$form.MaximizeBox = $false
$form.ClientSize = New-Object System.Drawing.Size(820, 620)

$iconPath = Join-Path $PSScriptRoot 'nono bleu.ico'
if (Test-Path -LiteralPath $iconPath -PathType Leaf) {
    $form.Icon = New-Object System.Drawing.Icon($iconPath)
}

$script:AppToolTip = New-Object System.Windows.Forms.ToolTip
$script:AppToolTip.AutoPopDelay = 8000
$script:AppToolTip.InitialDelay = 200

function Add-NonoLogoBox {
    param(
        [System.Windows.Forms.Control]$Parent,
        [int]$Top
    )

    # Centre horizontal sous les boutons Parcourir (x=670, largeur=90) → 700 pour logo 30px
    $logoBox = New-Object System.Windows.Forms.PictureBox
    $logoBox.Size = New-Object System.Drawing.Size(30, 30)
    $logoBox.Location = New-Object System.Drawing.Point(700, $Top)
    $logoBox.SizeMode = [System.Windows.Forms.PictureBoxSizeMode]::Zoom
    $logoBox.Cursor = [System.Windows.Forms.Cursors]::Help
    # Fond = couleur du parent (ex. Honeydew) pour que le PNG détouré se fonde sans carré gris
    $logoBox.BackColor = $Parent.BackColor

    $logoPath = Join-Path $PSScriptRoot 'nono bleu.png'
    if (-not (Test-Path -LiteralPath $logoPath -PathType Leaf)) {
        $logoPath = $iconPath
    }
    if (Test-Path -LiteralPath $logoPath -PathType Leaf) {
        $loadedLogo = [System.Drawing.Image]::FromFile($logoPath)
        $logoBox.Image = New-Object System.Drawing.Bitmap($loadedLogo)
        $loadedLogo.Dispose()
    }

    [void]$Parent.Controls.Add($logoBox)
    $logoBox.BringToFront()
    $script:AppToolTip.SetToolTip($logoBox, 'R' + [char]233 + 'alis' + [char]233 + ' par Franck Ginhoux')
    return $logoBox
}

$tabControl = New-Object System.Windows.Forms.TabControl
$tabControl.Location = New-Object System.Drawing.Point(8, 8)
$tabControl.Size = New-Object System.Drawing.Size(804, 604)
$tabControl.Font = New-Object System.Drawing.Font('Segoe UI', 9)
[void]$form.Controls.Add($tabControl)

$script:BusyControls = New-Object System.Collections.Generic.List[System.Windows.Forms.Control]

function Register-BusyControl {
    param([System.Windows.Forms.Control]$Control)
    [void]$script:BusyControls.Add($Control)
}

function Set-Busy([bool]$IsBusy) {
    $form.Cursor = if ($IsBusy) { [System.Windows.Forms.Cursors]::WaitCursor } else { [System.Windows.Forms.Cursors]::Default }
    foreach ($c in $script:BusyControls) {
        $c.Enabled = -not $IsBusy
    }
    [System.Windows.Forms.Application]::DoEvents()
}

function Set-NonoBrowseButtonLook {
    param([System.Windows.Forms.Control]$Parent)

    $buttonBlue = [System.Drawing.Color]::FromArgb(230, 242, 252)
    $buttonRose = [System.Drawing.Color]::FromArgb(255, 205, 205)
    foreach ($control in @($Parent.Controls)) {
        if ($control -is [System.Windows.Forms.Button]) {
            $control.UseVisualStyleBackColor = $false
            $control.FlatStyle = 'Standard'
            if ($control.Text -in @('Lancer le ramassage', 'Exporter les Auteurs', 'Exporter CSV')) {
                $control.BackColor = $buttonRose
            }
            else {
                $control.BackColor = $buttonBlue
            }
        }
        if ($control.HasChildren) {
            Set-NonoBrowseButtonLook -Parent $control
        }
    }
}

# ========== Tab Commandes ==========
$tabCommandes = New-Object System.Windows.Forms.TabPage
$tabCommandes.Text = 'Commandes'
$tabCommandes.UseVisualStyleBackColor = $true
[void]$tabControl.TabPages.Add($tabCommandes)

$folderBox = Add-LabeledControl -Parent $tabCommandes -LabelText 'Dossier racine :' -Top 16 -BuildControl {
    $t = New-Object System.Windows.Forms.TextBox
    $t.Width = 480
    $t.Text = [string]$script:CommandeDefaults.RootFolder
    $t
}
$browseFolderButton = New-Object System.Windows.Forms.Button
$browseFolderButton.Text = 'Parcourir...'
$browseFolderButton.Location = New-Object System.Drawing.Point(670, 16)
$browseFolderButton.Size = New-Object System.Drawing.Size(90, 27)
[void]$tabCommandes.Controls.Add($browseFolderButton)

$folderLargeBox = Add-LabeledControl -Parent $tabCommandes -LabelText 'Dossier racine large :' -Top 52 -BuildControl {
    $t = New-Object System.Windows.Forms.TextBox
    $t.Width = 480
    $t.Text = [string]$script:CommandeDefaults.RootFolderLarge
    $t
}
$browseFolderLargeButton = New-Object System.Windows.Forms.Button
$browseFolderLargeButton.Text = 'Parcourir...'
$browseFolderLargeButton.Location = New-Object System.Drawing.Point(670, 52)
$browseFolderLargeButton.Size = New-Object System.Drawing.Size(90, 27)
[void]$tabCommandes.Controls.Add($browseFolderLargeButton)

$methodeBox = Add-LabeledControl -Parent $tabCommandes -LabelText 'Dossier methodes :' -Top 88 -BuildControl {
    $t = New-Object System.Windows.Forms.TextBox
    $t.Width = 480
    $t.Text = [string]$script:CommandeDefaults.MethodeFolder
    $t
}
$browseMethodeButton = New-Object System.Windows.Forms.Button
$browseMethodeButton.Text = 'Parcourir...'
$browseMethodeButton.Location = New-Object System.Drawing.Point(670, 88)
$browseMethodeButton.Size = New-Object System.Drawing.Size(90, 27)
[void]$tabCommandes.Controls.Add($browseMethodeButton)

$pilotageBox = Add-LabeledControl -Parent $tabCommandes -LabelText 'Fichier pilotage :' -Top 124 -BuildControl {
    $t = New-Object System.Windows.Forms.TextBox
    $t.Width = 480
    $t.Text = [string]$script:CommandeDefaults.PilotagePath
    $t
}
$script:AppToolTip.SetToolTip($pilotageBox, 'SAISIE_Pilotages.xlsm, feuille Sheet1 : colonne J = n° de commande, colonne P = suiveur de marché.')
$browsePilotageButton = New-Object System.Windows.Forms.Button
$browsePilotageButton.Text = 'Parcourir...'
$browsePilotageButton.Location = New-Object System.Drawing.Point(670, 124)
$browsePilotageButton.Size = New-Object System.Drawing.Size(90, 27)
[void]$tabCommandes.Controls.Add($browsePilotageButton)

$cidBox = Add-LabeledControl -Parent $tabCommandes -LabelText 'Fichier CID :' -Top 160 -BuildControl {
    $t = New-Object System.Windows.Forms.TextBox
    $t.Width = 480
    $t.Text = [string]$script:CommandeDefaults.CidPath
    $t
}
$script:AppToolTip.SetToolTip($cidBox, 'SUIVI des CID (.xlsm), onglet Elec : colonne A = RM Elec, C = n° de commande sans SA, G = année et H = semaine de passage. Entrée EL = lundi de cette semaine si elle est vide. Une commande avec semaine de passage absente de la base est ajoutée depuis ExportClient.csv.')
$browseCidButton = New-Object System.Windows.Forms.Button
$browseCidButton.Text = 'Parcourir...'
$browseCidButton.Location = New-Object System.Drawing.Point(670, 160)
$browseCidButton.Size = New-Object System.Drawing.Size(90, 27)
[void]$tabCommandes.Controls.Add($browseCidButton)

$exportClientBox = Add-LabeledControl -Parent $tabCommandes -LabelText 'Export clients :' -Top 196 -BuildControl {
    $t = New-Object System.Windows.Forms.TextBox
    $t.Width = 480
    $t.Text = [string]$script:CommandeDefaults.ExportClientPath
    $t
}
$script:AppToolTip.SetToolTip($exportClientBox, 'CSV : colonne A = VAN, C = client, F = VP, H = numéro de commande sans SA.')
$browseExportClientButton = New-Object System.Windows.Forms.Button
$browseExportClientButton.Text = 'Parcourir...'
$browseExportClientButton.Location = New-Object System.Drawing.Point(670, 196)
$browseExportClientButton.Size = New-Object System.Drawing.Size(90, 27)
[void]$tabCommandes.Controls.Add($browseExportClientButton)

$defaultZip = if (-not [string]::IsNullOrWhiteSpace($script:CommandeDefaults.ZipPath)) {
    $script:CommandeDefaults.ZipPath
}
else {
    Get-DefaultCommandeDataZipPath
}

$zipBox = Add-LabeledControl -Parent $tabCommandes -LabelText 'Sortie (_DATA) :' -Top 232 -BuildControl {
    $t = New-Object System.Windows.Forms.TextBox
    $t.Width = 480
    $t.Text = $defaultZip
    $t
}
$browseZipButton = New-Object System.Windows.Forms.Button
$browseZipButton.Text = 'Parcourir...'
$browseZipButton.Location = New-Object System.Drawing.Point(670, 232)
$browseZipButton.Size = New-Object System.Drawing.Size(90, 27)
[void]$tabCommandes.Controls.Add($browseZipButton)

$null = Add-NonoLogoBox -Parent $tabCommandes -Top 264

$infoCommandes = New-Object System.Windows.Forms.Label
$infoCommandes.Text = 'Ramasse les paires Definition / Fiche, ajoute les commandes méthodes absentes depuis le CSV clients, puis lit le suiveur de marché, le RA BE et l''Assistant BE dans le fichier pilotage, le RM Elec (et l''Entrée EL si elle est vide) dans le fichier CID.'
$infoCommandes.AutoSize = $false
$infoCommandes.Width = 640
$infoCommandes.Height = 36
$infoCommandes.Location = New-Object System.Drawing.Point(16, 272)
[void]$tabCommandes.Controls.Add($infoCommandes)

$runCommandesButton = New-Object System.Windows.Forms.Button
$runCommandesButton.Text = 'Lancer le ramassage'
$runCommandesButton.Location = New-Object System.Drawing.Point(16, 316)
$runCommandesButton.Size = New-Object System.Drawing.Size(754, 32)
$runCommandesButton.BackColor = [System.Drawing.Color]::LightBlue
[void]$tabCommandes.Controls.Add($runCommandesButton)

$logCommandesLabel = New-Object System.Windows.Forms.Label
$logCommandesLabel.Text = 'Journal :'
$logCommandesLabel.Location = New-Object System.Drawing.Point(16, 360)
$logCommandesLabel.AutoSize = $true
[void]$tabCommandes.Controls.Add($logCommandesLabel)

$logCommandes = New-Object System.Windows.Forms.RichTextBox
$logCommandes.ReadOnly = $true
$logCommandes.Location = New-Object System.Drawing.Point(16, 382)
$logCommandes.Size = New-Object System.Drawing.Size(754, 172)
$logCommandes.Font = New-Object System.Drawing.Font('Consolas', 9)
$logCommandes.BackColor = [System.Drawing.Color]::White
[void]$tabCommandes.Controls.Add($logCommandes)

Register-BusyControl $folderBox
Register-BusyControl $folderLargeBox
Register-BusyControl $methodeBox
Register-BusyControl $pilotageBox
Register-BusyControl $cidBox
Register-BusyControl $exportClientBox
Register-BusyControl $zipBox
Register-BusyControl $browseFolderButton
Register-BusyControl $browseFolderLargeButton
Register-BusyControl $browseMethodeButton
Register-BusyControl $browsePilotageButton
Register-BusyControl $browseCidButton
Register-BusyControl $browseExportClientButton
Register-BusyControl $browseZipButton
Register-BusyControl $runCommandesButton

$browseFolderButton.Add_Click({
    $d = New-Object System.Windows.Forms.FolderBrowserDialog
    $d.Description = 'Dossier racine (SUIVI MARCHE BUS)'
    if (-not [string]::IsNullOrWhiteSpace($folderBox.Text) -and (Test-Path -LiteralPath $folderBox.Text)) {
        $d.SelectedPath = $folderBox.Text
    }
    if ($d.ShowDialog() -eq 'OK') { $folderBox.Text = $d.SelectedPath }
})

$browseFolderLargeButton.Add_Click({
    $d = New-Object System.Windows.Forms.FolderBrowserDialog
    $d.Description = 'Dossier racine large (parcours recursif)'
    if (-not [string]::IsNullOrWhiteSpace($folderLargeBox.Text) -and (Test-Path -LiteralPath $folderLargeBox.Text)) {
        $d.SelectedPath = $folderLargeBox.Text
    }
    if ($d.ShowDialog() -eq 'OK') { $folderLargeBox.Text = $d.SelectedPath }
})

$browseMethodeButton.Add_Click({
    $d = New-Object System.Windows.Forms.FolderBrowserDialog
    $d.Description = 'Dossier methodes'
    if (-not [string]::IsNullOrWhiteSpace($methodeBox.Text) -and (Test-Path -LiteralPath $methodeBox.Text)) {
        $d.SelectedPath = $methodeBox.Text
    }
    if ($d.ShowDialog() -eq 'OK') { $methodeBox.Text = $d.SelectedPath }
})

$browsePilotageButton.Add_Click({
    $d = New-Object System.Windows.Forms.OpenFileDialog
    $d.Filter = 'Classeur Excel (*.xlsm;*.xlsx)|*.xlsm;*.xlsx'
    $d.Title = 'Fichier pilotage (SAISIE_Pilotages)'
    if (-not [string]::IsNullOrWhiteSpace($pilotageBox.Text)) {
        $dir = Split-Path -Parent $pilotageBox.Text
        if (-not [string]::IsNullOrWhiteSpace($dir) -and (Test-Path -LiteralPath $dir -PathType Container)) {
            $d.InitialDirectory = $dir
        }
        $d.FileName = [System.IO.Path]::GetFileName($pilotageBox.Text)
    }
    if ($d.ShowDialog() -eq 'OK') { $pilotageBox.Text = $d.FileName }
})

$browseCidButton.Add_Click({
    $d = New-Object System.Windows.Forms.OpenFileDialog
    $d.Filter = 'Classeur Excel (*.xlsm;*.xlsx)|*.xlsm;*.xlsx'
    $d.Title = 'Fichier CID (SUIVI des CID)'
    if (-not [string]::IsNullOrWhiteSpace($cidBox.Text)) {
        $dir = Split-Path -Parent $cidBox.Text
        if (-not [string]::IsNullOrWhiteSpace($dir) -and (Test-Path -LiteralPath $dir -PathType Container)) {
            $d.InitialDirectory = $dir
        }
        $d.FileName = [System.IO.Path]::GetFileName($cidBox.Text)
    }
    if ($d.ShowDialog() -eq 'OK') { $cidBox.Text = $d.FileName }
})

$browseExportClientButton.Add_Click({
    $d = New-Object System.Windows.Forms.OpenFileDialog
    $d.Filter = 'Export clients (*.csv)|*.csv|Tous les fichiers (*.*)|*.*'
    $d.Title = 'Export clients'
    if (-not [string]::IsNullOrWhiteSpace($exportClientBox.Text)) {
        $dir = Split-Path -Parent $exportClientBox.Text
        if (-not [string]::IsNullOrWhiteSpace($dir) -and (Test-Path -LiteralPath $dir -PathType Container)) {
            $d.InitialDirectory = $dir
        }
        $d.FileName = [System.IO.Path]::GetFileName($exportClientBox.Text)
    }
    if ($d.ShowDialog() -eq 'OK') { $exportClientBox.Text = $d.FileName }
})

$browseZipButton.Add_Click({
    $d = New-Object System.Windows.Forms.SaveFileDialog
    $d.Filter = 'Archive ZIP (*.zip)|*.zip'
    $d.Title = 'Destination commandes-db.zip'
    $d.FileName = 'commandes-db.zip'
    $d.InitialDirectory = Join-Path $projectsRoot '_DATA'
    if ($d.ShowDialog() -eq 'OK') { $zipBox.Text = $d.FileName }
})

$runCommandesButton.Add_Click({
    $root = $folderBox.Text.Trim()
    $rootLarge = $folderLargeBox.Text.Trim()
    $methode = $methodeBox.Text.Trim()
    $pilotage = $pilotageBox.Text.Trim()
    $cid = $cidBox.Text.Trim()
    $exportClient = $exportClientBox.Text.Trim()
    $zipPath = $zipBox.Text.Trim()

    if ([string]::IsNullOrWhiteSpace($root) -or -not (Test-Path -LiteralPath $root -PathType Container)) {
        [System.Windows.Forms.MessageBox]::Show("Dossier racine invalide.`n$root", 'Erreur', 'OK', 'Error') | Out-Null
        return
    }
    if ([string]::IsNullOrWhiteSpace($zipPath)) {
        [System.Windows.Forms.MessageBox]::Show('Indiquez le chemin de sortie (_DATA\commandes-db.zip).', 'Information', 'OK', 'Information') | Out-Null
        return
    }

    if ((Test-Path -LiteralPath $zipPath) -and
        [System.Windows.Forms.MessageBox]::Show("Remplacer la base existante ?`n$zipPath", 'Confirmation', 'YesNo', 'Question') -ne [System.Windows.Forms.DialogResult]::Yes) {
        return
    }

    $stopwatch = $null
    try {
        Set-Busy $true
        $stopwatch = [System.Diagnostics.Stopwatch]::StartNew()
        $logCommandes.Clear()
        Write-LogEntry -LogBox $logCommandes -Text 'Ramassage commandes en cours...' -Color ([System.Drawing.Color]::DarkBlue)

        $database = Invoke-WithGuiHostLog -LogBox $logCommandes -Action {
            Invoke-CommandeDatabaseRegeneration -RootFolder $root -RootFolderLarge $rootLarge `
                -ZipPath $zipPath -MethodeFolder $methode -PilotagePath $pilotage -CidPath $cid -ExportClientPath $exportClient
        }
        if ($null -eq $database) {
            throw 'Ramassage commandes : aucun resultat retourne.'
        }
        Write-DrainerDuration -LogBox $logCommandes -Stopwatch $stopwatch

        [System.Windows.Forms.MessageBox]::Show(
            "Ramassage termine.`nCommandes : $($database.CommandeCount)`nFichier : $zipPath",
            'Drainer',
            'OK',
            'Information') | Out-Null
    }
    catch {
        $line = $_.InvocationInfo.ScriptLineNumber
        $detail = $_.Exception.Message
        if ($line -gt 0) { $detail = "$detail (ligne $line)" }
        Write-LogEntry -LogBox $logCommandes -Text $detail -Color ([System.Drawing.Color]::Red)
        Write-DrainerDuration -LogBox $logCommandes -Stopwatch $stopwatch
        [System.Windows.Forms.MessageBox]::Show($detail, 'Erreur', 'OK', 'Error') | Out-Null
    }
    finally {
        Set-Busy $false
    }
})

Write-LogEntry -LogBox $logCommandes -Text "Destination par defaut : $defaultZip" -Color ([System.Drawing.Color]::DarkGray)
Write-LogEntry -LogBox $logCommandes -Text 'Configurez les dossiers sources puis lancez le ramassage.' -Color ([System.Drawing.Color]::DarkGray)

# ========== Tabs RefServeur ==========
function Add-RefServeurTab {
    param(
        [string]$TabText,
        [string]$ConfigPath,
        [string]$TabKey
    )

    $snap = Get-RefServeurConfigSnapshot -ConfigPath $ConfigPath

    $page = New-Object System.Windows.Forms.TabPage
    $page.Text = $TabText
    $page.UseVisualStyleBackColor = $true
    try {
        $page.BackColor = [System.Drawing.Color]::FromName($snap.FormBackColor)
        if ($page.BackColor.A -eq 0) { $page.UseVisualStyleBackColor = $true }
    }
    catch {
        $page.UseVisualStyleBackColor = $true
    }
    [void]$tabControl.TabPages.Add($page)

    $cfgLabel = New-Object System.Windows.Forms.Label
    $cfgLabel.Text = "Config : $($snap.ConfigPath)"
    $cfgLabel.AutoSize = $false
    $cfgLabel.Width = 740
    $cfgLabel.Height = 20
    $cfgLabel.Location = New-Object System.Drawing.Point(16, 12)
    $cfgLabel.ForeColor = [System.Drawing.Color]::DimGray
    [void]$page.Controls.Add($cfgLabel)

    $rootBox = Add-LabeledControl -Parent $page -LabelText 'Dossier racine :' -Top 40 -BuildControl {
        $t = New-Object System.Windows.Forms.TextBox
        $t.Width = 480
        $t.Text = $snap.ExtractionRootPath
        $t
    }
    $browseRoot = New-Object System.Windows.Forms.Button
    $browseRoot.Text = 'Parcourir...'
    $browseRoot.Location = New-Object System.Drawing.Point(670, 40)
    $browseRoot.Size = New-Object System.Drawing.Size(90, 27)
    [void]$page.Controls.Add($browseRoot)

    $outBox = Add-LabeledControl -Parent $page -LabelText 'Sortie (_DATA) :' -Top 76 -BuildControl {
        $t = New-Object System.Windows.Forms.TextBox
        $t.Width = 480
        $t.Text = $snap.ExtractXmlDataPath
        $t
    }
    $browseOut = New-Object System.Windows.Forms.Button
    $browseOut.Text = 'Parcourir...'
    $browseOut.Location = New-Object System.Drawing.Point(670, 76)
    $browseOut.Size = New-Object System.Drawing.Size(90, 27)
    [void]$page.Controls.Add($browseOut)

    $null = Add-NonoLogoBox -Parent $page -Top 108

    $subLabel = New-Object System.Windows.Forms.Label
    $subLabel.Text = 'Sous-chemins :'
    $subLabel.AutoSize = $true
    $subLabel.Location = New-Object System.Drawing.Point(16, 112)
    [void]$page.Controls.Add($subLabel)

    $subBox = New-Object System.Windows.Forms.TextBox
    $subBox.Multiline = $true
    $subBox.ScrollBars = 'Vertical'
    $subBox.AcceptsReturn = $true
    $subBox.Location = New-Object System.Drawing.Point(170, 112)
    $subBox.Size = New-Object System.Drawing.Size(480, 72)
    $subBox.Text = ($snap.SubPathStructures | Where-Object { -not [string]::IsNullOrWhiteSpace($_) }) -join "`r`n"
    [void]$page.Controls.Add($subBox)

    $subTip = New-Object System.Windows.Forms.ToolTip
    $subTip.SetToolTip($subLabel, '1 par ligne ; vide = dossier affaire')
    $subTip.SetToolTip($subBox, '1 par ligne ; vide = dossier affaire')

    $info = New-Object System.Windows.Forms.Label
    $info.Text = "Ramasse les references PPTX ($($snap.BaseName)) : dossiers Affaire SA/SB, extraction vers archive ZIP (base recherche SOP)."
    $info.AutoSize = $false
    $info.Width = 740
    $info.Height = 36
    $info.Location = New-Object System.Drawing.Point(16, 196)
    [void]$page.Controls.Add($info)

    $runBtn = New-Object System.Windows.Forms.Button
    $runBtn.Text = 'Lancer le ramassage'
    $runBtn.Location = New-Object System.Drawing.Point(16, 236)
    $runBtn.Size = New-Object System.Drawing.Size(564, 32)
    $runBtn.BackColor = [System.Drawing.Color]::LightBlue
    [void]$page.Controls.Add($runBtn)

    $authorsBtn = New-Object System.Windows.Forms.Button
    $authorsBtn.Text = 'Exporter les Auteurs'
    $authorsBtn.Location = New-Object System.Drawing.Point(590, 236)
    $authorsBtn.Size = New-Object System.Drawing.Size(180, 32)
    $authorsBtn.BackColor = [System.Drawing.Color]::LightBlue
    [void]$page.Controls.Add($authorsBtn)

    $logLabel = New-Object System.Windows.Forms.Label
    $logLabel.Text = 'Journal :'
    $logLabel.Location = New-Object System.Drawing.Point(16, 280)
    $logLabel.AutoSize = $true
    [void]$page.Controls.Add($logLabel)

    $logBox = New-Object System.Windows.Forms.RichTextBox
    $logBox.ReadOnly = $true
    $logBox.Location = New-Object System.Drawing.Point(16, 302)
    $logBox.Size = New-Object System.Drawing.Size(754, 252)
    $logBox.Font = New-Object System.Drawing.Font('Consolas', 9)
    $logBox.BackColor = [System.Drawing.Color]::White
    [void]$page.Controls.Add($logBox)

    Register-BusyControl $rootBox
    Register-BusyControl $outBox
    Register-BusyControl $subBox
    Register-BusyControl $browseRoot
    Register-BusyControl $browseOut
    Register-BusyControl $runBtn
    Register-BusyControl $authorsBtn

    Write-LogEntry -LogBox $logBox -Text "Base : $($snap.BaseName) — $($snap.ExtractXmlDataPath).zip" -Color ([System.Drawing.Color]::DarkGray)
    Write-LogEntry -LogBox $logBox -Text 'Verifiez la racine / sous-chemins puis lancez le ramassage.' -Color ([System.Drawing.Color]::DarkGray)

    $browseRoot.Add_Click({
        $d = New-Object System.Windows.Forms.FolderBrowserDialog
        $d.Description = "Racine extraction RefServeur ($TabText)"
        if (-not [string]::IsNullOrWhiteSpace($rootBox.Text) -and (Test-Path -LiteralPath $rootBox.Text)) {
            $d.SelectedPath = $rootBox.Text
        }
        if ($d.ShowDialog() -eq 'OK') { $rootBox.Text = $d.SelectedPath }
    }.GetNewClosure())

    $browseOut.Add_Click({
        $d = New-Object System.Windows.Forms.SaveFileDialog
        $d.Filter = 'Base ZIP (*.zip)|*.zip'
        $d.Title = 'Destination archive RefServeur (_DATA)'
        $d.FileName = [System.IO.Path]::GetFileName("$($outBox.Text).zip")
        $dataDir = Join-Path $projectsRoot '_DATA'
        $dir = [System.IO.Path]::GetDirectoryName($outBox.Text)
        if ($dir -and (Test-Path -LiteralPath $dir)) {
            $d.InitialDirectory = $dir
        }
        elseif (Test-Path -LiteralPath $dataDir) {
            $d.InitialDirectory = $dataDir
        }
        if ($d.ShowDialog() -eq 'OK') {
            $outBox.Text = [System.IO.Path]::ChangeExtension($d.FileName, $null).TrimEnd('.')
        }
    }.GetNewClosure())

    $cfgForRun = $snap.ConfigPath
    $regexForRun = $snap.ReferenceRegexPattern
    $runBtn.Add_Click({
        $root = $rootBox.Text.Trim()
        $output = $outBox.Text.Trim()
        $subs = @(
            $subBox.Text -split '\r?\n' |
                ForEach-Object { $_.Trim() } |
                Where-Object { $_ -ne '' }
        )

        if ([string]::IsNullOrWhiteSpace($root) -or -not (Test-Path -LiteralPath $root -PathType Container)) {
            [System.Windows.Forms.MessageBox]::Show(('Dossier racine invalide.' + [Environment]::NewLine + $root), 'Erreur', 'OK', 'Error') | Out-Null
            return
        }
        if ([string]::IsNullOrWhiteSpace($output)) {
            [System.Windows.Forms.MessageBox]::Show('Indiquez le chemin de sortie (base sans extension .zip).', 'Information', 'OK', 'Information') | Out-Null
            return
        }

        $zipPath = if ([System.IO.Path]::GetExtension($output) -ieq '.zip') { $output } else { ($output + '.zip') }
        if ((Test-Path -LiteralPath $zipPath) -and
            [System.Windows.Forms.MessageBox]::Show(('Remplacer la base existante ?' + [Environment]::NewLine + $zipPath), 'Confirmation', 'YesNo', 'Question') -ne [System.Windows.Forms.DialogResult]::Yes) {
            return
        }

        $stopwatch = $null
        try {
            Set-Busy $true
            $stopwatch = [System.Diagnostics.Stopwatch]::StartNew()
            $logBox.Clear()
            Write-LogEntry -LogBox $logBox -Text ("Ramassage RefServeur ($TabText) en cours...") -Color ([System.Drawing.Color]::DarkBlue)

            $null = Import-NonoConfigHashtable -LiteralPath $cfgForRun

            $outputBase = if ([System.IO.Path]::GetExtension($output) -ieq '.zip') {
                [System.IO.Path]::ChangeExtension($output, $null).TrimEnd('.')
            }
            else {
                $output
            }

            $outDir = [System.IO.Path]::GetDirectoryName($outputBase)
            if ($outDir -and -not (Test-Path -LiteralPath $outDir)) {
                New-Item -ItemType Directory -Path $outDir -Force | Out-Null
            }

            $pattern = if ([string]::IsNullOrWhiteSpace($regexForRun)) { '[THRS]?\d{5,10}' } else { $regexForRun }

            Invoke-WithGuiHostLog -LogBox $logBox -Action {
                Export-PptxReferencesFromTree -RootPath $root -OutputFile $outputBase -SubPathStructures $subs -ReferenceRegexPattern $pattern
            }
            Write-DrainerDuration -LogBox $logBox -Stopwatch $stopwatch

            [System.Windows.Forms.MessageBox]::Show(
                ('Ramassage termine.' + [Environment]::NewLine + 'Fichier : ' + $zipPath),
                'Drainer',
                'OK',
                'Information') | Out-Null
        }
        catch {
            Write-LogEntry -LogBox $logBox -Text $_.Exception.Message -Color ([System.Drawing.Color]::Red)
            Write-DrainerDuration -LogBox $logBox -Stopwatch $stopwatch
            [System.Windows.Forms.MessageBox]::Show($_.Exception.Message, 'Erreur', 'OK', 'Error') | Out-Null
        }
        finally {
            Set-Busy $false
        }
    }.GetNewClosure())

    $authorsBtn.Add_Click({
        $output = $outBox.Text.Trim()
        if ([string]::IsNullOrWhiteSpace($output)) {
            [System.Windows.Forms.MessageBox]::Show('Indiquez le chemin de sortie (base ZIP dans _DATA).', 'Information', 'OK', 'Information') | Out-Null
            return
        }

        $zipPath = Resolve-RefServeurZipPath -OutputPath $output
        if (-not (Test-Path -LiteralPath $zipPath -PathType Leaf)) {
            [System.Windows.Forms.MessageBox]::Show(('Base ZIP introuvable.' + [Environment]::NewLine + $zipPath), 'Erreur', 'OK', 'Error') | Out-Null
            return
        }

        $csvDir = Get-RefServeurExportsDirectory -ZipPath $zipPath
        $csvBase = [System.IO.Path]::GetFileNameWithoutExtension($zipPath)
        $csvPath = Join-Path $csvDir ($csvBase + '_Auteurs.csv')
        if ((Test-Path -LiteralPath $csvPath) -and
            [System.Windows.Forms.MessageBox]::Show(('Remplacer le CSV existant ?' + [Environment]::NewLine + $csvPath), 'Confirmation', 'YesNo', 'Question') -ne [System.Windows.Forms.DialogResult]::Yes) {
            return
        }

        $stopwatch = $null
        try {
            Set-Busy $true
            $stopwatch = [System.Diagnostics.Stopwatch]::StartNew()
            Write-LogEntry -LogBox $logBox -Text 'Export des auteurs en cours...' -Color ([System.Drawing.Color]::DarkBlue)
            Invoke-WithGuiHostLog -LogBox $logBox -Action {
                Export-RefServeurAuthorsCsv -ZipPath $zipPath -CsvPath $csvPath
            }
            Write-DrainerDuration -LogBox $logBox -Stopwatch $stopwatch
            [System.Windows.Forms.MessageBox]::Show(
                ('Auteurs exportes.' + [Environment]::NewLine + $csvPath),
                'Drainer',
                'OK',
                'Information') | Out-Null
        }
        catch {
            Write-LogEntry -LogBox $logBox -Text $_.Exception.Message -Color ([System.Drawing.Color]::Red)
            Write-DrainerDuration -LogBox $logBox -Stopwatch $stopwatch
            [System.Windows.Forms.MessageBox]::Show($_.Exception.Message, 'Erreur', 'OK', 'Error') | Out-Null
        }
        finally {
            Set-Busy $false
        }
    }.GetNewClosure())

    return $page
}

function Add-SoptTab {
    param(
        [string]$ConfigPath
    )

    $snap = Get-SoptConfigSnapshot -ConfigPath $ConfigPath

    $page = New-Object System.Windows.Forms.TabPage
    $page.Text = 'SOPT'
    $page.UseVisualStyleBackColor = $true
    try {
        $page.BackColor = [System.Drawing.Color]::FromName($snap.FormBackColor)
        if ($page.BackColor.A -eq 0) { $page.UseVisualStyleBackColor = $true }
    }
    catch {
        $page.UseVisualStyleBackColor = $true
    }
    [void]$tabControl.TabPages.Add($page)

    $cfgLabel = New-Object System.Windows.Forms.Label
    $cfgLabel.Text = "Config : $($snap.ConfigPath)"
    $cfgLabel.AutoSize = $false
    $cfgLabel.Width = 740
    $cfgLabel.Height = 20
    $cfgLabel.Location = New-Object System.Drawing.Point(16, 12)
    $cfgLabel.ForeColor = [System.Drawing.Color]::DimGray
    [void]$page.Controls.Add($cfgLabel)

    $sourceLabel = New-Object System.Windows.Forms.Label
    $sourceLabel.Text = 'Source :'
    $sourceLabel.AutoSize = $false
    $sourceLabel.Width = 150
    $sourceLabel.Height = 20
    $sourceLabel.Location = New-Object System.Drawing.Point(16, 40)
    [void]$page.Controls.Add($sourceLabel)

    $folderRadio = New-Object System.Windows.Forms.RadioButton
    $folderRadio.Text = 'Dossier / URL'
    $folderRadio.AutoSize = $true
    $folderRadio.Location = New-Object System.Drawing.Point(170, 38)
    [void]$page.Controls.Add($folderRadio)

    $csvRadio = New-Object System.Windows.Forms.RadioButton
    $csvRadio.Text = 'Fichier CSV'
    $csvRadio.AutoSize = $true
    $csvRadio.Location = New-Object System.Drawing.Point(320, 38)
    [void]$page.Controls.Add($csvRadio)

    $rootBox = Add-LabeledControl -Parent $page -LabelText 'Dossier / URL :' -Top 64 -BuildControl {
        $t = New-Object System.Windows.Forms.TextBox
        $t.Width = 480
        $t.Text = $snap.SoptRootPath
        $t
    }
    $browseRoot = New-Object System.Windows.Forms.Button
    $browseRoot.Text = 'Parcourir...'
    $browseRoot.Location = New-Object System.Drawing.Point(670, 64)
    $browseRoot.Size = New-Object System.Drawing.Size(90, 27)
    [void]$page.Controls.Add($browseRoot)

    $csvBox = Add-LabeledControl -Parent $page -LabelText 'Fichier CSV :' -Top 100 -BuildControl {
        $t = New-Object System.Windows.Forms.TextBox
        $t.Width = 480
        $t.Text = $snap.SoptCsvPath
        $t
    }
    $browseCsv = New-Object System.Windows.Forms.Button
    $browseCsv.Text = 'Parcourir...'
    $browseCsv.Location = New-Object System.Drawing.Point(670, 100)
    $browseCsv.Size = New-Object System.Drawing.Size(90, 27)
    [void]$page.Controls.Add($browseCsv)

    $outBox = Add-LabeledControl -Parent $page -LabelText 'Sortie (_DATA) :' -Top 136 -BuildControl {
        $t = New-Object System.Windows.Forms.TextBox
        $t.Width = 480
        $t.Text = $snap.ExtractXmlDataPath
        $t
    }
    $browseOut = New-Object System.Windows.Forms.Button
    $browseOut.Text = 'Parcourir...'
    $browseOut.Location = New-Object System.Drawing.Point(670, 136)
    $browseOut.Size = New-Object System.Drawing.Size(90, 27)
    [void]$page.Controls.Add($browseOut)

    $null = Add-NonoLogoBox -Parent $page -Top 168

    $info = New-Object System.Windows.Forms.Label
    $info.Text = "Dossier / URL : pas de date source, dernier indice, puis date d'application = veille du ramassage. Fichier CSV : KY (majuscules, separateurs et ET, references d'au moins 4 caracteres), N° SOP + Indice sur 3 chiffres. Dates du jour et futures, et derniere date passee ; sans date : dernier indice."
    $info.AutoSize = $false
    $info.Width = 740
    $info.Height = 52
    $info.Location = New-Object System.Drawing.Point(16, 200)
    [void]$page.Controls.Add($info)

    $keepEmptyBox = New-Object System.Windows.Forms.CheckBox
    $keepEmptyBox.Text = 'Garder les SOP sans reference (lignes vides)'
    $keepEmptyBox.AutoSize = $true
    $keepEmptyBox.Checked = [bool]$snap.KeepEmptySops
    $keepEmptyBox.Location = New-Object System.Drawing.Point(170, 256)
    [void]$page.Controls.Add($keepEmptyBox)

    $runBtn = New-Object System.Windows.Forms.Button
    $runBtn.Text = 'Lancer le ramassage'
    $runBtn.Location = New-Object System.Drawing.Point(16, 280)
    $runBtn.Size = New-Object System.Drawing.Size(604, 32)
    $runBtn.BackColor = [System.Drawing.Color]::LightBlue
    [void]$page.Controls.Add($runBtn)

    $csvBtn = New-Object System.Windows.Forms.Button
    $csvBtn.Text = 'Exporter CSV'
    $csvBtn.Location = New-Object System.Drawing.Point(630, 280)
    $csvBtn.Size = New-Object System.Drawing.Size(140, 32)
    $csvBtn.BackColor = [System.Drawing.Color]::LightBlue
    [void]$page.Controls.Add($csvBtn)

    $logLabel = New-Object System.Windows.Forms.Label
    $logLabel.Text = 'Journal :'
    $logLabel.Location = New-Object System.Drawing.Point(16, 318)
    $logLabel.AutoSize = $true
    [void]$page.Controls.Add($logLabel)

    $logBox = New-Object System.Windows.Forms.RichTextBox
    $logBox.ReadOnly = $true
    $logBox.Location = New-Object System.Drawing.Point(16, 338)
    $logBox.Size = New-Object System.Drawing.Size(754, 210)
    $logBox.Font = New-Object System.Drawing.Font('Consolas', 9)
    $logBox.BackColor = [System.Drawing.Color]::White
    [void]$page.Controls.Add($logBox)

    $syncSoptSource = {
        $useCsv = [bool]$csvRadio.Checked
        $rootBox.Enabled = -not $useCsv
        $browseRoot.Enabled = -not $useCsv
        $csvBox.Enabled = $useCsv
        $browseCsv.Enabled = $useCsv
    }.GetNewClosure()
    $folderRadio.Add_CheckedChanged({ & $syncSoptSource }.GetNewClosure())
    $csvRadio.Add_CheckedChanged({ & $syncSoptSource }.GetNewClosure())
    if ($snap.SoptSource -eq 'Csv') {
        $csvRadio.Checked = $true
    }
    else {
        $folderRadio.Checked = $true
    }
    & $syncSoptSource

    Register-BusyControl $folderRadio
    Register-BusyControl $csvRadio
    Register-BusyControl $rootBox
    Register-BusyControl $csvBox
    Register-BusyControl $outBox
    Register-BusyControl $browseRoot
    Register-BusyControl $browseCsv
    Register-BusyControl $browseOut
    Register-BusyControl $keepEmptyBox
    Register-BusyControl $runBtn
    Register-BusyControl $csvBtn

    Write-LogEntry -LogBox $logBox -Text "Base : $($snap.BaseName) — $($snap.ExtractXmlDataPath).zip" -Color ([System.Drawing.Color]::DarkGray)
    if ($csvRadio.Checked) {
        Write-LogEntry -LogBox $logBox -Text 'Source : fichier CSV. Le dossier / URL reste disponible.' -Color ([System.Drawing.Color]::DarkGray)
    }
    else {
        Write-LogEntry -LogBox $logBox -Text 'Source : dossier / URL. Le fichier CSV reste disponible.' -Color ([System.Drawing.Color]::DarkGray)
    }

    $browseRoot.Add_Click({
        $d = New-Object System.Windows.Forms.FolderBrowserDialog
        $d.Description = 'Dossier SOPT (partage UNC ou copie locale)'
        if (-not [string]::IsNullOrWhiteSpace($rootBox.Text) -and -not (Test-SoptHttpRoot -Root $rootBox.Text) -and (Test-Path -LiteralPath $rootBox.Text)) {
            $d.SelectedPath = $rootBox.Text
        }
        if ($d.ShowDialog() -eq 'OK') { $rootBox.Text = $d.SelectedPath }
    }.GetNewClosure())

    $browseCsv.Add_Click({
        $d = New-Object System.Windows.Forms.OpenFileDialog
        $d.Filter = 'CSV (*.csv)|*.csv|Tous les fichiers (*.*)|*.*'
        $d.Title = 'Fichier CSV SOPT'
        if (-not [string]::IsNullOrWhiteSpace($csvBox.Text)) {
            $csvDir = [System.IO.Path]::GetDirectoryName($csvBox.Text)
            if ($csvDir -and (Test-Path -LiteralPath $csvDir)) {
                $d.InitialDirectory = $csvDir
            }
            $csvName = [System.IO.Path]::GetFileName($csvBox.Text)
            if (-not [string]::IsNullOrWhiteSpace($csvName)) {
                $d.FileName = $csvName
            }
        }
        if ($d.ShowDialog() -eq 'OK') { $csvBox.Text = $d.FileName }
    }.GetNewClosure())

    $browseOut.Add_Click({
        $d = New-Object System.Windows.Forms.SaveFileDialog
        $d.Filter = 'Base ZIP (*.zip)|*.zip'
        $d.Title = 'Destination archive SOPT (_DATA)'
        $d.FileName = [System.IO.Path]::GetFileName("$($outBox.Text).zip")
        $dataDir = Join-Path $projectsRoot '_DATA'
        $dir = [System.IO.Path]::GetDirectoryName($outBox.Text)
        if ($dir -and (Test-Path -LiteralPath $dir)) {
            $d.InitialDirectory = $dir
        }
        elseif (Test-Path -LiteralPath $dataDir) {
            $d.InitialDirectory = $dataDir
        }
        if ($d.ShowDialog() -eq 'OK') {
            $outBox.Text = [System.IO.Path]::ChangeExtension($d.FileName, $null).TrimEnd('.')
        }
    }.GetNewClosure())

    $cfgForRun = $snap.ConfigPath
    $regexForRun = $snap.ReferenceRegexPattern
    $runBtn.Add_Click({
        $useCsv = [bool]$csvRadio.Checked
        $root = $rootBox.Text.Trim()
        $csvSource = $csvBox.Text.Trim()
        $output = $outBox.Text.Trim()

        if ($useCsv) {
            if ([string]::IsNullOrWhiteSpace($csvSource)) {
                [System.Windows.Forms.MessageBox]::Show('Indiquez le fichier CSV SOPT.', 'Information', 'OK', 'Information') | Out-Null
                return
            }
            if (-not (Test-Path -LiteralPath $csvSource -PathType Leaf)) {
                [System.Windows.Forms.MessageBox]::Show(('Fichier CSV introuvable.' + [Environment]::NewLine + $csvSource), 'Erreur', 'OK', 'Error') | Out-Null
                return
            }
        }
        else {
            if ([string]::IsNullOrWhiteSpace($root)) {
                [System.Windows.Forms.MessageBox]::Show('Indiquez le dossier ou l''URL SOPT.', 'Information', 'OK', 'Information') | Out-Null
                return
            }
            if (-not (Test-SoptHttpRoot -Root $root) -and -not (Test-Path -LiteralPath $root -PathType Container)) {
                [System.Windows.Forms.MessageBox]::Show(('Emplacement SOPT invalide.' + [Environment]::NewLine + $root), 'Erreur', 'OK', 'Error') | Out-Null
                return
            }
        }
        if ([string]::IsNullOrWhiteSpace($output)) {
            [System.Windows.Forms.MessageBox]::Show('Indiquez le chemin de sortie (base sans extension .zip).', 'Information', 'OK', 'Information') | Out-Null
            return
        }

        $zipPath = if ([System.IO.Path]::GetExtension($output) -ieq '.zip') { $output } else { ($output + '.zip') }
        if ((Test-Path -LiteralPath $zipPath) -and
            [System.Windows.Forms.MessageBox]::Show(('Remplacer la base existante ?' + [Environment]::NewLine + $zipPath), 'Confirmation', 'YesNo', 'Question') -ne [System.Windows.Forms.DialogResult]::Yes) {
            return
        }

        $stopwatch = $null
        try {
            Set-Busy $true
            $stopwatch = [System.Diagnostics.Stopwatch]::StartNew()
            $logBox.Clear()
            Write-LogEntry -LogBox $logBox -Text 'Ramassage SOPT en cours...' -Color ([System.Drawing.Color]::DarkBlue)

            $null = Import-NonoConfigHashtable -LiteralPath $cfgForRun

            $outputBase = if ([System.IO.Path]::GetExtension($output) -ieq '.zip') {
                [System.IO.Path]::ChangeExtension($output, $null).TrimEnd('.')
            }
            else {
                $output
            }

            $outDir = [System.IO.Path]::GetDirectoryName($outputBase)
            if ($outDir -and -not (Test-Path -LiteralPath $outDir)) {
                New-Item -ItemType Directory -Path $outDir -Force | Out-Null
            }

            $pattern = if ([string]::IsNullOrWhiteSpace($regexForRun)) { '[THRS]?\d{5,10}' } else { $regexForRun }

            $keepEmpty = [bool]$keepEmptyBox.Checked
            Invoke-WithGuiHostLog -LogBox $logBox -Action {
                if ($useCsv) {
                    Export-SoptReferencesFromCsv -CsvPath $csvSource -OutputFile $outputBase -ReferenceRegexPattern $pattern -KeepEmptySops:$keepEmpty
                }
                else {
                    Export-SoptFirstPageReferences -RootPath $root -OutputFile $outputBase -ReferenceRegexPattern $pattern -KeepEmptySops:$keepEmpty
                }
            }
            Write-DrainerDuration -LogBox $logBox -Stopwatch $stopwatch

            [System.Windows.Forms.MessageBox]::Show(
                ('Ramassage SOPT termine.' + [Environment]::NewLine + 'Fichier : ' + $zipPath),
                'Drainer',
                'OK',
                'Information') | Out-Null
        }
        catch {
            Write-LogEntry -LogBox $logBox -Text $_.Exception.Message -Color ([System.Drawing.Color]::Red)
            Write-DrainerDuration -LogBox $logBox -Stopwatch $stopwatch
            [System.Windows.Forms.MessageBox]::Show($_.Exception.Message, 'Erreur', 'OK', 'Error') | Out-Null
        }
        finally {
            Set-Busy $false
            & $syncSoptSource
        }
    }.GetNewClosure())

    $csvBtn.Add_Click({
        $output = $outBox.Text.Trim()
        if ([string]::IsNullOrWhiteSpace($output)) {
            [System.Windows.Forms.MessageBox]::Show('Indiquez le chemin de sortie (base ZIP dans _DATA).', 'Information', 'OK', 'Information') | Out-Null
            return
        }

        $zipPath = Resolve-SoptZipPath -OutputPath $output
        if (-not (Test-Path -LiteralPath $zipPath -PathType Leaf)) {
            [System.Windows.Forms.MessageBox]::Show(('Base ZIP introuvable.' + [Environment]::NewLine + $zipPath), 'Erreur', 'OK', 'Error') | Out-Null
            return
        }

        $csvDir = Get-SoptExportsDirectory -ZipPath $zipPath
        $csvBase = [System.IO.Path]::GetFileNameWithoutExtension($zipPath)
        $csvPath = Join-Path $csvDir ($csvBase + '.csv')
        if ((Test-Path -LiteralPath $csvPath) -and
            [System.Windows.Forms.MessageBox]::Show(('Remplacer le CSV existant ?' + [Environment]::NewLine + $csvPath), 'Confirmation', 'YesNo', 'Question') -ne [System.Windows.Forms.DialogResult]::Yes) {
            return
        }

        $stopwatch = $null
        try {
            Set-Busy $true
            $stopwatch = [System.Diagnostics.Stopwatch]::StartNew()
            Write-LogEntry -LogBox $logBox -Text 'Export CSV SOPT en cours...' -Color ([System.Drawing.Color]::DarkBlue)
            $keepEmpty = [bool]$keepEmptyBox.Checked
            Invoke-WithGuiHostLog -LogBox $logBox -Action {
                Export-SoptDatabaseCsv -ZipPath $zipPath -CsvPath $csvPath -KeepEmptySops:$keepEmpty
            }
            Write-DrainerDuration -LogBox $logBox -Stopwatch $stopwatch
            [System.Windows.Forms.MessageBox]::Show(
                ('CSV exporte.' + [Environment]::NewLine + $csvPath),
                'Drainer',
                'OK',
                'Information') | Out-Null
        }
        catch {
            Write-LogEntry -LogBox $logBox -Text $_.Exception.Message -Color ([System.Drawing.Color]::Red)
            Write-DrainerDuration -LogBox $logBox -Stopwatch $stopwatch
            [System.Windows.Forms.MessageBox]::Show($_.Exception.Message, 'Erreur', 'OK', 'Error') | Out-Null
        }
        finally {
            Set-Busy $false
            & $syncSoptSource
        }
    }.GetNewClosure())

    return $page
}

$null = Add-RefServeurTab -TabText 'RefServeur EG' -ConfigPath $configEg -TabKey 'RefServeur_EG'
$null = Add-RefServeurTab -TabText 'RefServeur NG' -ConfigPath $configNg -TabKey 'RefServeur_NG'
$null = Add-RefServeurTab -TabText 'RefServeur Locale' -ConfigPath $configLocale -TabKey 'RefServeur_L'
$null = Add-SoptTab -ConfigPath $configSopt

switch ($StartTab) {
    { $_ -in @('RefServeur', 'RefServeur_EG') } { $tabControl.SelectedIndex = 1 }
    'RefServeur_NG' { $tabControl.SelectedIndex = 2 }
    'RefServeur_L' { $tabControl.SelectedIndex = 3 }
    'SOPT' { $tabControl.SelectedIndex = 4 }
    default { $tabControl.SelectedIndex = 0 }
}

Set-NonoBrowseButtonLook -Parent $form
[void]$form.ShowDialog()
