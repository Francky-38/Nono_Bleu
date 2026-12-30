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
$form.ClientSize = New-Object System.Drawing.Size(800, 580)
$form.Font = New-Object System.Drawing.Font('Segoe UI', 9)
$form.BackColor = [System.Drawing.Color]::White

$iconPath = Join-Path $nonoRoot 'IHM_NONO\nono bleu.ico'
if (Test-Path -LiteralPath $iconPath -PathType Leaf) {
    $form.Icon = New-Object System.Drawing.Icon($iconPath)
}

# Periode (date d'Entree EL) des commandes de Pilot dont les SOP sont relevees : J - Depuis a J + Jusqua (_CONFIG\plani_prod.ps1).
$sopPeriodeInitiale = [pscustomobject]@{ Depuis = 7; Jusqua = 14 }
try {
    $sopPeriodeInitiale = Get-PlaniSopPeriode -Config (Import-PlaniConfig -LiteralPath $configPath)
}
catch { }

$sopLabel = New-Object System.Windows.Forms.Label
$sopLabel.Text = 'SOP - Entrée EL : depuis J -'
$sopLabel.AutoSize = $true
$sopLabel.Location = New-Object System.Drawing.Point(16, 22)
[void]$form.Controls.Add($sopLabel)

$script:SopDepuisBox = New-Object System.Windows.Forms.NumericUpDown
$script:SopDepuisBox.Minimum = 0
$script:SopDepuisBox.Maximum = 3650
$script:SopDepuisBox.Value = [int]$sopPeriodeInitiale.Depuis
$script:SopDepuisBox.Size = New-Object System.Drawing.Size(60, 24)
$script:SopDepuisBox.Location = New-Object System.Drawing.Point(184, 18)
[void]$form.Controls.Add($script:SopDepuisBox)

$sopJusquaLabel = New-Object System.Windows.Forms.Label
$sopJusquaLabel.Text = 'jusqu''à J +'
$sopJusquaLabel.AutoSize = $true
$sopJusquaLabel.Location = New-Object System.Drawing.Point(258, 22)
[void]$form.Controls.Add($sopJusquaLabel)

$script:SopJusquaBox = New-Object System.Windows.Forms.NumericUpDown
$script:SopJusquaBox.Minimum = 0
$script:SopJusquaBox.Maximum = 3650
$script:SopJusquaBox.Value = [int]$sopPeriodeInitiale.Jusqua
$script:SopJusquaBox.Size = New-Object System.Drawing.Size(60, 24)
$script:SopJusquaBox.Location = New-Object System.Drawing.Point(332, 18)
[void]$form.Controls.Add($script:SopJusquaBox)

# Case "3D" : vue 3D du bus dans l'onglet Pilot et les onglets de ligne de Plani_prod (Vue3D dans _CONFIG\plani_prod.ps1, profil actif).
$vue3dInitiale = $false
try {
    $vue3dInitiale = Get-PlaniVue3D -Config (Import-PlaniConfig -LiteralPath $configPath)
}
catch { }

$script:Vue3dBox = New-Object System.Windows.Forms.CheckBox
$script:Vue3dBox.Text = '3D'
$script:Vue3dBox.AutoSize = $true
$script:Vue3dBox.Checked = [bool]$vue3dInitiale
$script:Vue3dBox.Location = New-Object System.Drawing.Point(412, 20)
[void]$form.Controls.Add($script:Vue3dBox)
$vue3dTip = New-Object System.Windows.Forms.ToolTip
$vue3dTip.SetToolTip($script:Vue3dBox, 'Afficher une vue 3D du bus dans le détail de la commande (onglets Pilot, EL0, NG0 et EG0)')

$script:BuildButton = New-Object System.Windows.Forms.Button
$script:BuildButton.Text = 'Construire Plani_prod'
$script:BuildButton.Size = New-Object System.Drawing.Size(180, 28)
$script:BuildButton.Location = New-Object System.Drawing.Point(564, 16)
# Meme fond que le bouton "Lancer le ramassage" du Drainer (_ROBOTS\drainer\Show-DrainerGui.ps1).
$script:BuildButton.UseVisualStyleBackColor = $false
$script:BuildButton.FlatStyle = 'Standard'
$script:BuildButton.BackColor = [System.Drawing.Color]::FromArgb(255, 205, 205)
[void]$form.Controls.Add($script:BuildButton)

# Icone Plani_prod a droite du bouton : ferme Maj_Plani et ouvre Plani_prod.html.
$planiIconPath = Join-Path $nonoRoot 'IHM_NONO\IconPlani.png'
$script:PlaniOpen = New-Object System.Windows.Forms.Button
$script:PlaniOpen.Location = New-Object System.Drawing.Point(750, 16)
$script:PlaniOpen.Size = New-Object System.Drawing.Size(30, 28)
$script:PlaniOpen.FlatStyle = 'Flat'
$script:PlaniOpen.UseVisualStyleBackColor = $false
$script:PlaniOpen.BackColor = [System.Drawing.Color]::White
$script:PlaniOpen.FlatAppearance.BorderSize = 0
$script:PlaniOpen.FlatAppearance.MouseOverBackColor = [System.Drawing.Color]::FromArgb(235, 235, 235)
$script:PlaniOpen.FlatAppearance.MouseDownBackColor = [System.Drawing.Color]::FromArgb(220, 220, 220)
$script:PlaniOpen.Cursor = [System.Windows.Forms.Cursors]::Hand
$script:PlaniOpen.Text = ''
if (Test-Path -LiteralPath $planiIconPath -PathType Leaf) {
    $loadedIcon = [System.Drawing.Image]::FromFile($planiIconPath)
    $flatIcon = New-Object System.Drawing.Bitmap($loadedIcon.Width, $loadedIcon.Height, [System.Drawing.Imaging.PixelFormat]::Format32bppArgb)
    $iconGraphics = [System.Drawing.Graphics]::FromImage($flatIcon)
    $iconGraphics.Clear([System.Drawing.Color]::White)
    $iconGraphics.DrawImage($loadedIcon, 0, 0, $flatIcon.Width, $flatIcon.Height)
    $iconGraphics.Dispose()
    $loadedIcon.Dispose()
    $script:PlaniOpen.BackgroundImage = $flatIcon
    $script:PlaniOpen.BackgroundImageLayout = 'Zoom'
}
$planiTip = New-Object System.Windows.Forms.ToolTip
$planiTip.SetToolTip($script:PlaniOpen, 'Fermer et ouvrir Plani_prod.html')
[void]$form.Controls.Add($script:PlaniOpen)

$logLabel = New-Object System.Windows.Forms.Label
$logLabel.Text = 'Journal :'
$logLabel.AutoSize = $true
$logLabel.Location = New-Object System.Drawing.Point(16, 58)
[void]$form.Controls.Add($logLabel)

$logBox = New-Object System.Windows.Forms.RichTextBox
$logBox.ReadOnly = $true
$logBox.Location = New-Object System.Drawing.Point(16, 80)
$logBox.Size = New-Object System.Drawing.Size(768, 484)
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

function Invoke-PlaniConstruction {
    # Enregistre la periode SOP dans _CONFIG, copie vers le projet autonome Plani_prod, puis construit Plani_prod.html.
    $form.Cursor = [System.Windows.Forms.Cursors]::WaitCursor
    $script:BuildButton.Enabled = $false
    $script:SopDepuisBox.Enabled = $false
    $script:SopJusquaBox.Enabled = $false
    $script:Vue3dBox.Enabled = $false
    try {
        if ($null -ne $script:PlaniLogBox) { $script:PlaniLogBox.Clear() }
        if (-not $script:PlaniAutoClose) {
            try {
                $valeurs = [ordered]@{ SopDepuisJ = [int]$script:SopDepuisBox.Value; SopJusquaJ = [int]$script:SopJusquaBox.Value; Vue3D = [bool]$script:Vue3dBox.Checked }
                $ecrits = Save-PlaniConfigValues -ConfigPath $configPath -Values $valeurs
                Write-PlaniLog -Text ('SOP : période J - ' + $valeurs.SopDepuisJ + ' à J + ' + $valeurs.SopJusquaJ + ' ; vue 3D : ' + $(if ($valeurs.Vue3D) { 'oui' } else { 'non' }) + ' ; enregistré dans _CONFIG (profil actif : ' + (@($ecrits) -join ', ') + ').') -ColorName 'Green'
            }
            catch {
                Write-PlaniLog -Text ('AVERTISSEMENT : période SOP non enregistrée : ' + $_.Exception.Message) -ColorName 'Gold'
            }
        }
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
            $script:BuildButton.Enabled = $true
            $script:SopDepuisBox.Enabled = $true
            $script:SopJusquaBox.Enabled = $true
            $script:Vue3dBox.Enabled = $true
            if ($script:PlaniAutoClose) { $form.Close() }
        }
    }
}

$script:BuildButton.Add_Click({ Invoke-PlaniConstruction })
$script:PlaniOpen.Add_Click({
    try {
        $htmlPath = Resolve-PlaniOutputFile -Config (Import-PlaniConfig -LiteralPath $configPath) -NonoRoot $nonoRoot
        if (-not (Test-Path -LiteralPath $htmlPath -PathType Leaf)) {
            [System.Windows.Forms.MessageBox]::Show(
                ("Plani_prod.html introuvable :`n" + $htmlPath + "`n`nConstruisez-le d'abord."),
                'Maj_Plani',
                'OK',
                'Information') | Out-Null
            return
        }
        $form.Close()
        Start-Process -FilePath $htmlPath | Out-Null
    }
    catch {
        [System.Windows.Forms.MessageBox]::Show($_.Exception.Message, 'Maj_Plani', 'OK', 'Error') | Out-Null
    }
})
$form.Add_Shown({
    if (-not $script:PlaniAutoClose) {
        [Nono.PlaniWindow]::Reveal($form.Handle)
        Write-PlaniLog -Text 'Réglez la période SOP et la case 3D puis cliquez sur « Construire Plani_prod ».' -ColorName 'Blue'
    }
    else {
        # Mode automatique (Planificateur) : construction immediate avec les valeurs de _CONFIG.
        Invoke-PlaniConstruction
    }
})
[void]$form.ShowDialog()
$form.Dispose()
