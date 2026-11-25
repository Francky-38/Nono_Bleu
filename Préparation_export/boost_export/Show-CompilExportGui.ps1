#Requires -Version 5.1

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

. "$PSScriptRoot\lib\CompilExportCore.ps1"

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

function Show-CompilResult {
    param(
        [System.Windows.Forms.RichTextBox]$LogBox,
        [object]$Result
    )

    $warnings = @($Result.Warnings)
    $maxWarnings = 20
    $shown = [Math]::Min($warnings.Count, $maxWarnings)
    for ($i = 0; $i -lt $shown; $i++) {
        Write-LogEntry -LogBox $LogBox -Text $warnings[$i] -Color ([System.Drawing.Color]::DarkOrange)
    }
    if ($warnings.Count -gt $maxWarnings) {
        Write-LogEntry -LogBox $LogBox -Text ("... et {0} autre(s) avertissement(s)." -f ($warnings.Count - $maxWarnings)) -Color ([System.Drawing.Color]::DarkOrange)
    }

    $soptFilled = 0
    if ($null -ne $Result.PSObject.Properties['SoptFilled']) {
        $soptFilled = [int]$Result.SoptFilled
    }
    Write-LogEntry -LogBox $LogBox -Text "Total lignes de sortie : $($Result.RowCount) | SOP deposees : $($Result.Matched) | SOPT.zip : $soptFilled" -Color ([System.Drawing.Color]::DarkBlue)
}

function Get-GuiPathList {
    param(
        [string]$Primary,
        [string]$Secondary,
        [string]$Label,
        [switch]$Optional
    )

    $paths = New-Object System.Collections.Generic.List[string]
    if (-not [string]::IsNullOrWhiteSpace($Primary)) {
        [void]$paths.Add($Primary.Trim())
    }
    if (-not [string]::IsNullOrWhiteSpace($Secondary)) {
        [void]$paths.Add($Secondary.Trim())
    }

    if ($paths.Count -lt 1) {
        if ($Optional) {
            return @()
        }
        throw "Veuillez sélectionner au moins un fichier $Label."
    }

    foreach ($path in $paths) {
        if (-not (Test-Path -LiteralPath $path -PathType Leaf)) {
            throw "Fichier $Label introuvable :`n$path"
        }
    }

    return @($paths.ToArray())
}

$form = New-Object System.Windows.Forms.Form
$form.Text = 'boost_export — V1 + SOPT.zip'
$form.StartPosition = 'CenterScreen'
$form.FormBorderStyle = 'FixedDialog'
$form.MaximizeBox = $false
$form.ClientSize = New-Object System.Drawing.Size(760, 620)

$iconPath = Join-Path $PSScriptRoot 'nono bleu.ico'
if (Test-Path -LiteralPath $iconPath -PathType Leaf) {
    $form.Icon = New-Object System.Drawing.Icon($iconPath)
}

$v1Box = Add-LabeledControl -Parent $form -LabelText 'Fichier V1 :' -Top 20 -BuildControl {
    $textBox = New-Object System.Windows.Forms.TextBox
    $textBox.Width = 470
    $textBox
}

$browseV1Button = New-Object System.Windows.Forms.Button
$browseV1Button.Text = 'Parcourir...'
$browseV1Button.Location = New-Object System.Drawing.Point(650, 20)
$browseV1Button.Size = New-Object System.Drawing.Size(90, 27)
[void]$form.Controls.Add($browseV1Button)

$v1bBox = Add-LabeledControl -Parent $form -LabelText 'Fichier V1 (2) :' -Top 58 -BuildControl {
    $textBox = New-Object System.Windows.Forms.TextBox
    $textBox.Width = 470
    $textBox
}

$browseV1bButton = New-Object System.Windows.Forms.Button
$browseV1bButton.Text = 'Parcourir...'
$browseV1bButton.Location = New-Object System.Drawing.Point(650, 58)
$browseV1bButton.Size = New-Object System.Drawing.Size(90, 27)
[void]$form.Controls.Add($browseV1bButton)

$outputBox = Add-LabeledControl -Parent $form -LabelText 'Fichier de sortie :' -Top 96 -BuildControl {
    $textBox = New-Object System.Windows.Forms.TextBox
    $textBox.Width = 470
    $textBox
}

$browseOutputButton = New-Object System.Windows.Forms.Button
$browseOutputButton.Text = 'Parcourir...'
$browseOutputButton.Location = New-Object System.Drawing.Point(650, 96)
$browseOutputButton.Size = New-Object System.Drawing.Size(90, 27)
[void]$form.Controls.Add($browseOutputButton)

$stepsGroup = New-Object System.Windows.Forms.GroupBox
$stepsGroup.Text = 'Étapes'
$stepsGroup.Location = New-Object System.Drawing.Point(170, 134)
$stepsGroup.Size = New-Object System.Drawing.Size(470, 48)
$stepsGroup.BackColor = [System.Drawing.Color]::White
[void]$form.Controls.Add($stepsGroup)

$cleanFicCheckbox = New-Object System.Windows.Forms.CheckBox
$cleanFicCheckbox.Text = 'Clean-Fic'
$cleanFicCheckbox.AutoSize = $true
$cleanFicCheckbox.Checked = $true
$cleanFicCheckbox.Location = New-Object System.Drawing.Point(12, 18)
[void]$stepsGroup.Controls.Add($cleanFicCheckbox)

$soptComplementCheckbox = New-Object System.Windows.Forms.CheckBox
$soptComplementCheckbox.Text = 'Compléter col. 21 via SOPT.zip'
$soptComplementCheckbox.AutoSize = $true
$soptComplementCheckbox.Checked = $true
$soptComplementCheckbox.Location = New-Object System.Drawing.Point(130, 18)
[void]$stepsGroup.Controls.Add($soptComplementCheckbox)

$infoLabel = New-Object System.Windows.Forms.Label
$infoLabel.Text = 'Fusion V1 (+ V1 (2)). Clean-Fic : doublons 1,2,3,4,5,7,9,10,12 (col.20 differente, puis sommes col.14 separees : positives et negatives). Colonne 20 = col.1 + "_" + col.2. Colonne 21 = SOPT.zip (cycle col. 5) : derniere version avec date <= aujourd''hui, sinon date future, sinon dernier indice.'
$infoLabel.AutoSize = $false
$infoLabel.Width = 720
$infoLabel.Height = 52
$infoLabel.Location = New-Object System.Drawing.Point(16, 190)
[void]$form.Controls.Add($infoLabel)

$runButton = New-Object System.Windows.Forms.Button
$runButton.Text = 'Lancer le traitement'
$runButton.Location = New-Object System.Drawing.Point(16, 248)
$runButton.Size = New-Object System.Drawing.Size(724, 32)
[void]$form.Controls.Add($runButton)

$logoBox = New-Object System.Windows.Forms.PictureBox
$logoBox.Size = New-Object System.Drawing.Size(30, 30)
$logoBox.Location = New-Object System.Drawing.Point(680, 143)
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
$script:AppToolTip.SetToolTip($stepsGroup, 'Étapes optionnelles du traitement.')
$script:AppToolTip.SetToolTip($cleanFicCheckbox, '1) Doublons 1,2,3,4,5,7,9,10,12 avec col.20 differente : une ligne. 2) Vide col.20. 3) Doublons restants : somme des Qt positives a part, somme des Qt negatives a part.')
$script:AppToolTip.SetToolTip($soptComplementCheckbox, 'Si coché : colonne 21 depuis SOPT.zip. Priorité : dernière version dont la date d''application est <= aujourd''hui. Sinon la date future la plus proche, sinon le dernier indice, sinon la SOP sans date ni indice.')
$script:AppToolTip.SetToolTip($v1bBox, 'Optionnel. Si renseigné, les deux fichiers V1 sont concaténés (en-tête du premier uniquement).')

$logLabel = New-Object System.Windows.Forms.Label
$logLabel.Text = 'Journal :'
$logLabel.AutoSize = $true
$logLabel.Location = New-Object System.Drawing.Point(16, 292)
[void]$form.Controls.Add($logLabel)

$logBox = New-Object System.Windows.Forms.RichTextBox
$logBox.ReadOnly = $true
$logBox.Location = New-Object System.Drawing.Point(16, 314)
$logBox.Size = New-Object System.Drawing.Size(724, 286)
$logBox.BackColor = [System.Drawing.Color]::White
$logBox.Font = New-Object System.Drawing.Font('Consolas', 9)
[void]$form.Controls.Add($logBox)

function Invoke-GuiCompil {
    param([bool]$PreviewOnly)

    $outputPath = $outputBox.Text.Trim()

    try {
        $v1Paths = Get-GuiPathList -Primary $v1Box.Text -Secondary $v1bBox.Text -Label 'V1'
    }
    catch {
        [System.Windows.Forms.MessageBox]::Show($_.Exception.Message, 'Information', 'OK', 'Information') | Out-Null
        return
    }

    if (-not $PreviewOnly -and [string]::IsNullOrWhiteSpace($outputPath)) {
        [System.Windows.Forms.MessageBox]::Show('Veuillez sélectionner un fichier de sortie (.xlsx).', 'Information', 'OK', 'Information') | Out-Null
        return
    }

    if ($PreviewOnly -and [string]::IsNullOrWhiteSpace($outputPath)) {
        $outputPath = Join-Path ([System.IO.Path]::GetTempPath()) 'nomenclature_boost_preview.xlsx'
    }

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
        $result = Invoke-CompilExport -V1Path $v1Paths -SopPath @() -OutputPath $outputPath `
            -HasHeader:$true -PreviewOnly:$PreviewOnly -CleanFic:$cleanFicCheckbox.Checked `
            -SoptComplement:$soptComplementCheckbox.Checked -ProgressCallback $progress

        Show-CompilResult -LogBox $logBox -Result $result
        Write-LogEntry -LogBox $logBox -Text 'Termine.' -Color ([System.Drawing.Color]::DarkGreen)

        if (-not $PreviewOnly -and $result.Success) {
            [System.Windows.Forms.MessageBox]::Show(
                "Traitement terminé.`n$($result.RowCount) ligne(s) écrites dans :`n$($result.OutputPath)",
                'Traitement terminé',
                'OK',
                'Information') | Out-Null
        }
    }
    catch {
        Write-LogEntry -LogBox $logBox -Text $_.Exception.Message -Color ([System.Drawing.Color]::Red)
        [System.Windows.Forms.MessageBox]::Show($_.Exception.Message, 'Erreur', 'OK', 'Error') | Out-Null
    }
    finally {
        $form.UseWaitCursor = $false
        $form.Cursor = [System.Windows.Forms.Cursors]::Default
        $runButton.Enabled = $true
    }
}

function Show-ExcelOpenDialog {
    param([string]$Title)
    $dialog = New-Object System.Windows.Forms.OpenFileDialog
    $dialog.Filter = 'Fichiers Excel (*.xlsx)|*.xlsx|Tous les fichiers (*.*)|*.*'
    $dialog.Title = $Title
    if ($dialog.ShowDialog() -eq 'OK') {
        return $dialog.FileName
    }
    return $null
}

$browseV1Button.Add_Click({
    $path = Show-ExcelOpenDialog -Title 'Sélectionner la nomenclature V1 (.xlsx)'
    if ($null -ne $path) {
        $v1Box.Text = $path
        if ([string]::IsNullOrWhiteSpace($outputBox.Text)) {
            $directory = Split-Path -Parent $path
            $name = [System.IO.Path]::GetFileNameWithoutExtension($path)
            $outputBox.Text = Join-Path $directory "$name`_boost.xlsx"
        }
    }
})

$browseV1bButton.Add_Click({
    $path = Show-ExcelOpenDialog -Title 'Sélectionner le 2e fichier V1 (.xlsx, optionnel)'
    if ($null -ne $path) { $v1bBox.Text = $path }
})

$browseOutputButton.Add_Click({
    $dialog = New-Object System.Windows.Forms.SaveFileDialog
    $dialog.Filter = 'Fichiers Excel (*.xlsx)|*.xlsx|Tous les fichiers (*.*)|*.*'
    $dialog.Title = 'Choisir le fichier Excel de sortie'
    $dialog.OverwritePrompt = $true
    $dialog.DefaultExt = 'xlsx'
    $dialog.AddExtension = $true
    if (-not [string]::IsNullOrWhiteSpace($v1Box.Text)) {
        $dialog.InitialDirectory = Split-Path -Parent $v1Box.Text
    }
    if ($dialog.ShowDialog() -eq 'OK') {
        $outputBox.Text = $dialog.FileName
    }
})

$runButton.Add_Click({ Invoke-GuiCompil -PreviewOnly $false })

Write-LogEntry -LogBox $logBox -Text 'Sélectionnez V1 (1 ou 2 fichiers) et la sortie (.xlsx). Colonne 21 via _DATA\SOPT.zip.' -Color ([System.Drawing.Color]::Gray)

Set-NonoGuiChromeLook -Form $form
$runButton.UseVisualStyleBackColor = $false
$runButton.BackColor = [System.Drawing.Color]::FromArgb(255, 205, 205)
$runButton.FlatStyle = 'Standard'
[void]$form.ShowDialog()
