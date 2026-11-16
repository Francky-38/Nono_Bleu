#Requires -Version 5.1

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

. "$PSScriptRoot\lib\CsvDedupCore.ps1"

function Add-LabeledControl {
    param(
        [System.Windows.Forms.Control]$Parent,
        [string]$LabelText,
        [int]$Top,
        [scriptblock]$BuildControl
    )

    $label = New-Object System.Windows.Forms.Label
    $label.Text = $LabelText
    $label.AutoSize = $true
    $label.Location = New-Object System.Drawing.Point(16, ($Top + 4))
    [void]$Parent.Controls.Add($label)

    $control = & $BuildControl
    $control.Location = New-Object System.Drawing.Point(170, $Top)
    [void]$Parent.Controls.Add($control)

    return $control
}

function Set-NonoGuiChromeLook {
    param([System.Windows.Forms.Form]$Form)

    $buttonBlue = [System.Drawing.Color]::FromArgb(230, 242, 252)
    $Form.BackColor = [System.Drawing.Color]::White

    foreach ($control in @($Form.Controls)) {
        if ($control -is [System.Windows.Forms.Button]) {
            $control.UseVisualStyleBackColor = $false
            $control.BackColor = $buttonBlue
            $control.FlatStyle = 'Standard'
        }
        elseif ($control -is [System.Windows.Forms.PictureBox]) {
            $control.BackColor = [System.Drawing.Color]::White
        }
    }
}

function Write-LogEntry {
    param(
        [System.Windows.Forms.RichTextBox]$LogBox,
        [string]$Text,
        [System.Drawing.Color]$Color
    )

    $stamp = Get-Date -Format 'HH:mm:ss'
    $LogBox.SelectionStart = $LogBox.TextLength
    $LogBox.SelectionLength = 0
    $LogBox.SelectionColor = $Color
    $LogBox.AppendText("[$stamp] $Text`r`n")
    $LogBox.SelectionColor = $LogBox.ForeColor
    $LogBox.ScrollToCaret()
    [System.Windows.Forms.Application]::DoEvents()
}

function Show-CleanupResult {
    param(
        [System.Windows.Forms.RichTextBox]$LogBox,
        [object]$Result
    )

    foreach ($warning in $Result.Warnings) {
        Write-LogEntry -LogBox $LogBox -Text $warning -Color ([System.Drawing.Color]::DarkOrange)
    }

    if ($Result.RemovedLineCount -gt 0) {
        Write-LogEntry -LogBox $LogBox -Text "Lignes supprimees : $($Result.LinesRemoved -join ', ')" -Color ([System.Drawing.Color]::DarkBlue)
    }

    Write-LogEntry -LogBox $LogBox -Text "Lignes entree : $($Result.InputLineCount) | Lignes sortie : $($Result.OutputLineCount)" -Color ([System.Drawing.Color]::Black)
}

$form = New-Object System.Windows.Forms.Form
$form.Text = 'Nettoyage Excel - Doublons colonne 20'
$form.StartPosition = 'CenterScreen'
$form.FormBorderStyle = 'FixedDialog'
$form.MaximizeBox = $false
$form.ClientSize = New-Object System.Drawing.Size(760, 520)

$iconPath = Join-Path $PSScriptRoot 'nono bleu.ico'
if (Test-Path -LiteralPath $iconPath -PathType Leaf) {
    $form.Icon = New-Object System.Drawing.Icon($iconPath)
}

$inputBox = Add-LabeledControl -Parent $form -LabelText 'Fichier Excel :' -Top 20 -BuildControl {
    $textBox = New-Object System.Windows.Forms.TextBox
    $textBox.Width = 470
    $textBox
}

$browseInputButton = New-Object System.Windows.Forms.Button
$browseInputButton.Text = 'Parcourir...'
$browseInputButton.Location = New-Object System.Drawing.Point(650, 20)
$browseInputButton.Size = New-Object System.Drawing.Size(90, 27)
[void]$form.Controls.Add($browseInputButton)

$outputBox = Add-LabeledControl -Parent $form -LabelText 'Fichier de sortie :' -Top 58 -BuildControl {
    $textBox = New-Object System.Windows.Forms.TextBox
    $textBox.Width = 470
    $textBox
}

$browseOutputButton = New-Object System.Windows.Forms.Button
$browseOutputButton.Text = 'Parcourir...'
$browseOutputButton.Location = New-Object System.Drawing.Point(650, 58)
$browseOutputButton.Size = New-Object System.Drawing.Size(90, 27)
[void]$form.Controls.Add($browseOutputButton)

$replaceSourceCheckbox = New-Object System.Windows.Forms.CheckBox
$replaceSourceCheckbox.Text = 'Remplacer le fichier source (sauvegarde .bak)'
$replaceSourceCheckbox.AutoSize = $true
$replaceSourceCheckbox.Checked = $true
$replaceSourceCheckbox.Location = New-Object System.Drawing.Point(170, 96)
[void]$form.Controls.Add($replaceSourceCheckbox)

$headerCheckbox = New-Object System.Windows.Forms.CheckBox
$headerCheckbox.Text = 'Le fichier contient une ligne d''en-tête'
$headerCheckbox.AutoSize = $true
$headerCheckbox.Checked = $true
$headerCheckbox.Location = New-Object System.Drawing.Point(170, 122)
[void]$form.Controls.Add($headerCheckbox)

$infoLabel = New-Object System.Windows.Forms.Label
$infoLabel.Text = 'Fichiers .xlsx (1re feuille). Pipeline rapide OpenXML : Excel->CSV, nettoyage doublons (col.20 vide), CSV->Excel. Sans Excel COM.'
$infoLabel.AutoSize = $false
$infoLabel.Width = 720
$infoLabel.Height = 40
$infoLabel.Location = New-Object System.Drawing.Point(16, 156)
[void]$form.Controls.Add($infoLabel)

$previewButton = New-Object System.Windows.Forms.Button
$previewButton.Text = 'Aperçu'
$previewButton.Location = New-Object System.Drawing.Point(170, 206)
$previewButton.Size = New-Object System.Drawing.Size(120, 32)
[void]$form.Controls.Add($previewButton)

$runButton = New-Object System.Windows.Forms.Button
$runButton.Text = 'Lancer le traitement'
$runButton.Location = New-Object System.Drawing.Point(300, 206)
$runButton.Size = New-Object System.Drawing.Size(160, 32)
[void]$form.Controls.Add($runButton)

$logoBox = New-Object System.Windows.Forms.PictureBox
$logoBox.Size = New-Object System.Drawing.Size(30, 30)
$logoBox.Location = New-Object System.Drawing.Point(680, 90)
$logoBox.SizeMode = [System.Windows.Forms.PictureBoxSizeMode]::Zoom
$logoBox.Cursor = [System.Windows.Forms.Cursors]::Help
$logoBox.BackColor = $form.BackColor
$logoPath = Join-Path $PSScriptRoot 'nono bleu.png'
if (-not (Test-Path -LiteralPath $logoPath -PathType Leaf)) {
    $logoPath = $iconPath
}
if (Test-Path -LiteralPath $logoPath -PathType Leaf) {
    $loadedLogo = [System.Drawing.Image]::FromFile($logoPath)
    $logoBox.Image = New-Object System.Drawing.Bitmap($loadedLogo)
    $loadedLogo.Dispose()
}
[void]$form.Controls.Add($logoBox)
$logoBox.BringToFront()

$script:AppToolTip = New-Object System.Windows.Forms.ToolTip
$script:AppToolTip.AutoPopDelay = 8000
$script:AppToolTip.InitialDelay = 200
$script:AppToolTip.SetToolTip($logoBox, 'Réalisé par Franck Ginhoux')

$logLabel = New-Object System.Windows.Forms.Label
$logLabel.Text = 'Journal :'
$logLabel.AutoSize = $true
$logLabel.Location = New-Object System.Drawing.Point(16, 252)
[void]$form.Controls.Add($logLabel)

$logBox = New-Object System.Windows.Forms.RichTextBox
$logBox.ReadOnly = $true
$logBox.Location = New-Object System.Drawing.Point(16, 274)
$logBox.Size = New-Object System.Drawing.Size(724, 220)
$logBox.BackColor = [System.Drawing.Color]::White
$logBox.Font = New-Object System.Drawing.Font('Consolas', 9)
[void]$form.Controls.Add($logBox)

function Update-OutputMode {
    if ($replaceSourceCheckbox.Checked) {
        $outputBox.Enabled = $false
        $browseOutputButton.Enabled = $false
        $outputBox.Text = ''
    }
    else {
        $outputBox.Enabled = $true
        $browseOutputButton.Enabled = $true
    }
}

function Get-SelectedOutputPath {
    if ($replaceSourceCheckbox.Checked) {
        return $null
    }

    $path = $outputBox.Text.Trim()
    if ([string]::IsNullOrWhiteSpace($path)) {
        throw 'Veuillez sélectionner un fichier de sortie ou activer le remplacement du fichier source.'
    }

    return $path
}

function Invoke-GuiCleanup {
    param([bool]$PreviewOnly)

    $inputPath = $inputBox.Text.Trim()
    if ([string]::IsNullOrWhiteSpace($inputPath)) {
        [System.Windows.Forms.MessageBox]::Show('Veuillez sélectionner un fichier Excel (.xlsx).', 'Information', 'OK', 'Information') | Out-Null
        return
    }

    if (-not (Test-Path -LiteralPath $inputPath -PathType Leaf)) {
        [System.Windows.Forms.MessageBox]::Show("Fichier introuvable :`n$inputPath", 'Erreur', 'OK', 'Error') | Out-Null
        return
    }

    $previewButton.Enabled = $false
    $runButton.Enabled = $false
    $form.UseWaitCursor = $true
    $form.Cursor = [System.Windows.Forms.Cursors]::WaitCursor
    $logBox.Clear()
    $actionLabel = if ($PreviewOnly) { 'Apercu' } else { 'Traitement' }
    Write-LogEntry -LogBox $logBox -Text "$actionLabel en cours..." -Color ([System.Drawing.Color]::Gray)

    $progress = {
        param($Message)
        Write-LogEntry -LogBox $logBox -Text $Message -Color ([System.Drawing.Color]::DarkGreen)
    }

    try {
        $outputPath = Get-SelectedOutputPath
        $result = Invoke-CsvDuplicateCleanup -InputPath $inputPath -OutputPath $outputPath `
            -HasHeader:$headerCheckbox.Checked -PreviewOnly:$PreviewOnly -ProgressCallback $progress

        Show-CleanupResult -LogBox $logBox -Result $result
        Write-LogEntry -LogBox $logBox -Text 'Termine.' -Color ([System.Drawing.Color]::DarkGreen)

        if (-not $PreviewOnly -and $result.Success) {
            $title = if ($result.RemovedLineCount -gt 0) { 'Traitement terminé' } else { 'Aucune modification' }
            $text = if ($result.RemovedLineCount -gt 0) {
                "$($result.RemovedLineCount) ligne(s) supprimée(s).`nFichier : $($result.OutputPath)"
            }
            else {
                'Aucune ligne à supprimer.'
            }

            [System.Windows.Forms.MessageBox]::Show($text, $title, 'OK', 'Information') | Out-Null
        }
    }
    catch {
        Write-LogEntry -LogBox $logBox -Text $_.Exception.Message -Color ([System.Drawing.Color]::Red)
        [System.Windows.Forms.MessageBox]::Show($_.Exception.Message, 'Erreur', 'OK', 'Error') | Out-Null
    }
    finally {
        $form.UseWaitCursor = $false
        $form.Cursor = [System.Windows.Forms.Cursors]::Default
        $previewButton.Enabled = $true
        $runButton.Enabled = $true
    }
}

$browseInputButton.Add_Click({
    $dialog = New-Object System.Windows.Forms.OpenFileDialog
    $dialog.Filter = 'Fichiers Excel (*.xlsx)|*.xlsx|Tous les fichiers (*.*)|*.*'
    $dialog.Title = 'Sélectionner le fichier Excel source'

    if ($dialog.ShowDialog() -eq 'OK') {
        $inputBox.Text = $dialog.FileName

        if (-not $replaceSourceCheckbox.Checked -and [string]::IsNullOrWhiteSpace($outputBox.Text)) {
            $directory = Split-Path -Parent $dialog.FileName
            $name = [System.IO.Path]::GetFileNameWithoutExtension($dialog.FileName)
            $outputBox.Text = Join-Path $directory "$name`_clean.xlsx"
        }
    }
})

$browseOutputButton.Add_Click({
    $dialog = New-Object System.Windows.Forms.SaveFileDialog
    $dialog.Filter = 'Fichiers Excel (*.xlsx)|*.xlsx|Tous les fichiers (*.*)|*.*'
    $dialog.Title = 'Choisir le fichier Excel de sortie'
    $dialog.OverwritePrompt = $true
    $dialog.DefaultExt = 'xlsx'
    $dialog.AddExtension = $true

    if (-not [string]::IsNullOrWhiteSpace($inputBox.Text)) {
        $dialog.InitialDirectory = Split-Path -Parent $inputBox.Text
        $dialog.FileName = [System.IO.Path]::GetFileName($outputBox.Text)
    }

    if ($dialog.ShowDialog() -eq 'OK') {
        $outputBox.Text = $dialog.FileName
        $replaceSourceCheckbox.Checked = $false
    }
})

$replaceSourceCheckbox.Add_CheckedChanged({ Update-OutputMode })
$previewButton.Add_Click({ Invoke-GuiCleanup -PreviewOnly $true })
$runButton.Add_Click({ Invoke-GuiCleanup -PreviewOnly $false })

Update-OutputMode
Write-LogEntry -LogBox $logBox -Text 'Sélectionnez un fichier Excel (.xlsx), puis utilisez Aperçu ou Lancer le traitement.' -Color ([System.Drawing.Color]::Gray)

Set-NonoGuiChromeLook -Form $form
[void]$form.ShowDialog()
