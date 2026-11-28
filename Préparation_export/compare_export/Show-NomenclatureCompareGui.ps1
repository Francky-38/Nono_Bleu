#Requires -Version 5.1

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

. "$PSScriptRoot\lib\NomenclatureCompareCore.ps1"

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
    $control.Location = New-Object System.Drawing.Point(250, $Top)
    [void]$Parent.Controls.Add($control)

    return $control
}

function Set-NonoGuiChromeLook {
    param([System.Windows.Forms.Form]$Form)

    $buttonBlue = [System.Drawing.Color]::FromArgb(230, 242, 252)
    $Form.BackColor = [System.Drawing.Color]::White

    $pending = New-Object System.Collections.Generic.Queue[System.Windows.Forms.Control]
    foreach ($control in @($Form.Controls)) {
        $pending.Enqueue($control)
    }
    while ($pending.Count -gt 0) {
        $control = $pending.Dequeue()
        if ($control -is [System.Windows.Forms.Button]) {
            $control.UseVisualStyleBackColor = $false
            $control.BackColor = $buttonBlue
            $control.FlatStyle = 'Standard'
        }
        elseif ($control -is [System.Windows.Forms.PictureBox]) {
            $control.BackColor = [System.Drawing.Color]::White
        }
        foreach ($child in @($control.Controls)) {
            $pending.Enqueue($child)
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

function Show-CompareResult {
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

    Write-LogEntry -LogBox $LogBox -Text "Total lignes de sortie : $($Result.RowCount)" -Color ([System.Drawing.Color]::DarkBlue)
}

function Get-GuiSinglePath {
    param(
        [string]$Path,
        [string]$Label
    )

    if ([string]::IsNullOrWhiteSpace($Path)) {
        throw "Veuillez sélectionner un fichier $Label."
    }

    $trimmed = $Path.Trim()
    if (-not (Test-Path -LiteralPath $trimmed -PathType Leaf)) {
        throw "Fichier $Label introuvable :`n$trimmed"
    }

    return $trimmed
}

$form = New-Object System.Windows.Forms.Form
$form.Text = 'Comparaison nomenclature V1 / V2 (Excel)'
$form.StartPosition = 'CenterScreen'
$form.FormBorderStyle = 'FixedDialog'
$form.MaximizeBox = $false
$form.ClientSize = New-Object System.Drawing.Size(820, 760)

$iconPath = Join-Path $PSScriptRoot 'nono bleu.ico'
if (Test-Path -LiteralPath $iconPath -PathType Leaf) {
    $form.Icon = New-Object System.Drawing.Icon($iconPath)
}

$v1Label = New-Object System.Windows.Forms.Label
$v1Label.Text = 'Fichier V1 :'
$v1Label.AutoSize = $true
$v1Label.Location = New-Object System.Drawing.Point(16, 24)
[void]$form.Controls.Add($v1Label)

$v1ArchiveCheckbox = New-Object System.Windows.Forms.CheckBox
$v1ArchiveCheckbox.Text = ''
$v1ArchiveCheckbox.AutoSize = $true
$v1ArchiveCheckbox.Checked = $false
$v1ArchiveCheckbox.Location = New-Object System.Drawing.Point(100, 22)
[void]$form.Controls.Add($v1ArchiveCheckbox)

$v1ArchiveLogo = New-Object System.Windows.Forms.PictureBox
$v1ArchiveLogo.Size = New-Object System.Drawing.Size(44, 26)
$v1ArchiveLogo.Location = New-Object System.Drawing.Point(122, 20)
$v1ArchiveLogo.SizeMode = [System.Windows.Forms.PictureBoxSizeMode]::Zoom
$v1ArchiveLogo.BackColor = [System.Drawing.Color]::White
$v1ArchiveLogo.Cursor = [System.Windows.Forms.Cursors]::Hand
$archiveLogoPath = Join-Path $PSScriptRoot 'archive.png'
if (Test-Path -LiteralPath $archiveLogoPath -PathType Leaf) {
    $loadedArchive = [System.Drawing.Image]::FromFile($archiveLogoPath)
    $v1ArchiveLogo.Image = New-Object System.Drawing.Bitmap($loadedArchive)
    $loadedArchive.Dispose()
}
[void]$form.Controls.Add($v1ArchiveLogo)
$v1ArchiveLogo.Add_Click({
    $v1ArchiveCheckbox.Checked = -not $v1ArchiveCheckbox.Checked
})

$v1Box = New-Object System.Windows.Forms.TextBox
$v1Box.Width = 450
$v1Box.Location = New-Object System.Drawing.Point(250, 20)
[void]$form.Controls.Add($v1Box)

$v1ArchiveCheckbox.Add_CheckedChanged({
    $v1Box.Text = ''
})

$browseV1Button = New-Object System.Windows.Forms.Button
$browseV1Button.Text = 'Parcourir...'
$browseV1Button.Location = New-Object System.Drawing.Point(710, 20)
$browseV1Button.Size = New-Object System.Drawing.Size(90, 27)
[void]$form.Controls.Add($browseV1Button)

$v2Box = Add-LabeledControl -Parent $form -LabelText 'Fichier V2 :' -Top 58 -BuildControl {
    $textBox = New-Object System.Windows.Forms.TextBox
    $textBox.Width = 450
    $textBox
}

$browseV2Button = New-Object System.Windows.Forms.Button
$browseV2Button.Text = 'Parcourir...'
$browseV2Button.Location = New-Object System.Drawing.Point(710, 58)
$browseV2Button.Size = New-Object System.Drawing.Size(90, 27)
[void]$form.Controls.Add($browseV2Button)

$evolPlanCheckbox = New-Object System.Windows.Forms.CheckBox
$evolPlanCheckbox.Text = 'Evol_Plan'
$evolPlanCheckbox.AutoSize = $true
$evolPlanCheckbox.Location = New-Object System.Drawing.Point(16, 96)
[void]$form.Controls.Add($evolPlanCheckbox)

$evolPanel = New-Object System.Windows.Forms.Panel
$evolPanel.Location = New-Object System.Drawing.Point(0, 128)
$evolPanel.Size = New-Object System.Drawing.Size(820, 156)
$evolPanel.BackColor = [System.Drawing.Color]::White
$evolPanel.Visible = $false
[void]$form.Controls.Add($evolPanel)

$oldMarketBox = Add-LabeledControl -Parent $evolPanel -LabelText 'Dossier de l''ancien Marché :' -Top 4 -BuildControl {
    $textBox = New-Object System.Windows.Forms.TextBox
    $textBox.Width = 450
    $textBox
}
$browseOldMarketButton = New-Object System.Windows.Forms.Button
$browseOldMarketButton.Text = 'Parcourir...'
$browseOldMarketButton.Location = New-Object System.Drawing.Point(710, 4)
$browseOldMarketButton.Size = New-Object System.Drawing.Size(90, 27)
[void]$evolPanel.Controls.Add($browseOldMarketButton)

$newMarketBox = Add-LabeledControl -Parent $evolPanel -LabelText 'Dossier du nouveau Marché :' -Top 42 -BuildControl {
    $textBox = New-Object System.Windows.Forms.TextBox
    $textBox.Width = 450
    $textBox
}
$browseNewMarketButton = New-Object System.Windows.Forms.Button
$browseNewMarketButton.Text = 'Parcourir...'
$browseNewMarketButton.Location = New-Object System.Drawing.Point(710, 42)
$browseNewMarketButton.Size = New-Object System.Drawing.Size(90, 27)
[void]$evolPanel.Controls.Add($browseNewMarketButton)

$constitBox = Add-LabeledControl -Parent $evolPanel -LabelText 'Nom du fichier de constit :' -Top 80 -BuildControl {
    $textBox = New-Object System.Windows.Forms.TextBox
    $textBox.Width = 550
    $textBox
}

$defaultEvolModel = ''
try {
    $compareConfig = Get-CompareConfig
    if ($null -ne $compareConfig.EvolPlanModelPath) {
        $defaultEvolModel = [string]$compareConfig.EvolPlanModelPath
    }
}
catch {
    $defaultEvolModel = ''
}
$evolModelBox = Add-LabeledControl -Parent $evolPanel -LabelText 'Fichier modèle EvolPlan :' -Top 118 -BuildControl {
    $textBox = New-Object System.Windows.Forms.TextBox
    $textBox.Width = 450
    $textBox.Text = $defaultEvolModel
    $textBox
}
$browseEvolModelButton = New-Object System.Windows.Forms.Button
$browseEvolModelButton.Text = 'Parcourir...'
$browseEvolModelButton.Location = New-Object System.Drawing.Point(710, 118)
$browseEvolModelButton.Size = New-Object System.Drawing.Size(90, 27)
[void]$evolPanel.Controls.Add($browseEvolModelButton)

$outputLabel = New-Object System.Windows.Forms.Label
$outputLabel.Text = 'Fichier de sortie :'
$outputLabel.AutoSize = $true
$outputLabel.Location = New-Object System.Drawing.Point(16, 138)
[void]$form.Controls.Add($outputLabel)
$outputBox = New-Object System.Windows.Forms.TextBox
$outputBox.Width = 450
$outputBox.Location = New-Object System.Drawing.Point(250, 134)
[void]$form.Controls.Add($outputBox)
$browseOutputButton = New-Object System.Windows.Forms.Button
$browseOutputButton.Text = 'Parcourir...'
$browseOutputButton.Location = New-Object System.Drawing.Point(710, 134)
$browseOutputButton.Size = New-Object System.Drawing.Size(90, 27)
[void]$form.Controls.Add($browseOutputButton)

$infoLabel = New-Object System.Windows.Forms.Label
$infoLabel.Text = "Un fichier V1 et un fichier V2 (.xlsx, 1re feuille). Case archive à droite de V1 : le V1 est un fichier .csv. Evol_Plan dépose les chemins dans le modèle et le résultat dans l'onglet exportFICCON_R."
$infoLabel.AutoSize = $false
$infoLabel.Width = 730
$infoLabel.Height = 48
$infoLabel.Location = New-Object System.Drawing.Point(16, 248)
[void]$form.Controls.Add($infoLabel)

$runButton = New-Object System.Windows.Forms.Button
$runButton.Text = 'Lancer le traitement'
$runButton.Location = New-Object System.Drawing.Point(16, 304)
$runButton.Size = New-Object System.Drawing.Size(788, 32)
[void]$form.Controls.Add($runButton)

$logoBox = New-Object System.Windows.Forms.PictureBox
$logoBox.Size = New-Object System.Drawing.Size(30, 30)
$logoBox.Location = New-Object System.Drawing.Point(760, 248)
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
$script:AppToolTip.SetToolTip($v1ArchiveCheckbox, 'Cocher : V1 est un fichier .csv (archive). Decoche (defaut) : V1 est un fichier .xlsx.')
$script:AppToolTip.SetToolTip($v1ArchiveLogo, 'Archive V1 : cocher la case a gauche pour selectionner un fichier .csv.')
$script:AppToolTip.SetToolTip($evolPlanCheckbox, "Dépose l'ancien marché en B1, le nouveau en B2, le nom du constit en B3, et le résultat dans l'onglet exportFICCON_R.")
$script:AppToolTip.SetToolTip($constitBox, "Nom du fichier seulement. Il est écrit en B3 de l'onglet EvolPlans.")
$script:AppToolTip.SetToolTip($evolModelBox, "Classeur modèle .xlsm. Le fichier de sortie en est une copie complétée.")

$logLabel = New-Object System.Windows.Forms.Label
$logLabel.Text = 'Journal :'
$logLabel.AutoSize = $true
$logLabel.Location = New-Object System.Drawing.Point(16, 348)
[void]$form.Controls.Add($logLabel)

$logBox = New-Object System.Windows.Forms.RichTextBox
$logBox.ReadOnly = $true
$logBox.Location = New-Object System.Drawing.Point(16, 370)
$logBox.Size = New-Object System.Drawing.Size(788, 370)
$logBox.BackColor = [System.Drawing.Color]::White
$logBox.Font = New-Object System.Drawing.Font('Consolas', 9)
[void]$form.Controls.Add($logBox)

function Invoke-GuiCompare {
    param([bool]$PreviewOnly)

    Update-OutputFileExtension
    $outputPath = $outputBox.Text.Trim()

    try {
        $v1LabelName = if ($v1ArchiveCheckbox.Checked) { 'V1 (archive .csv)' } else { 'V1' }
        $v1Paths = @(Get-GuiSinglePath -Path $v1Box.Text -Label $v1LabelName)
        $v2Paths = @(Get-GuiSinglePath -Path $v2Box.Text -Label 'V2')
        if ($v1ArchiveCheckbox.Checked) {
            if ([System.IO.Path]::GetExtension($v1Paths[0]) -ine '.csv') {
                throw 'Mode archive : sélectionnez un fichier .csv pour V1.'
            }
        }
        elseif ([System.IO.Path]::GetExtension($v1Paths[0]) -ieq '.csv') {
            throw 'V1 est un .csv : cochez la case archive a droite de Fichier V1.'
        }
    }
    catch {
        [System.Windows.Forms.MessageBox]::Show($_.Exception.Message, 'Information', 'OK', 'Information') | Out-Null
        return
    }

    if (-not $PreviewOnly -and [string]::IsNullOrWhiteSpace($outputPath)) {
        $outputKind = if ($evolPlanCheckbox.Checked) { '.xlsm' } else { '.xlsx' }
        [System.Windows.Forms.MessageBox]::Show("Veuillez sélectionner un fichier de sortie ($outputKind).", 'Information', 'OK', 'Information') | Out-Null
        return
    }

    if ($PreviewOnly -and [string]::IsNullOrWhiteSpace($outputPath)) {
        $outputPath = Join-Path ([System.IO.Path]::GetTempPath()) 'nomenclature_preview.xlsx'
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
        $evolModelPath = ''
        $oldMarketPath = ''
        $newMarketPath = ''
        $constitName = ''
        if ($evolPlanCheckbox.Checked) {
            $evolModelPath = $evolModelBox.Text.Trim()
            $oldMarketPath = $oldMarketBox.Text.Trim()
            $newMarketPath = $newMarketBox.Text.Trim()
            $constitName = $constitBox.Text.Trim()
        }
        $result = Invoke-NomenclatureCompare -V1Path $v1Paths -V2Path $v2Paths -OutputPath $outputPath `
            -HasHeader:$true -PreviewOnly:$PreviewOnly `
            -V1Archive:$v1ArchiveCheckbox.Checked `
            -OldMarketPath $oldMarketPath -NewMarketPath $newMarketPath `
            -ConstitPath $constitName -EvolPlanModelPath $evolModelPath -ProgressCallback $progress

        Show-CompareResult -LogBox $logBox -Result $result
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
    param(
        [string]$Title,
        [string]$Filter = 'Fichiers Excel (*.xlsx)|*.xlsx|Tous les fichiers (*.*)|*.*'
    )
    $dialog = New-Object System.Windows.Forms.OpenFileDialog
    $dialog.Filter = $Filter
    $dialog.Title = $Title
    if ($dialog.ShowDialog() -eq 'OK') {
        return $dialog.FileName
    }
    return $null
}

$browseV1Button.Add_Click({
    if ($v1ArchiveCheckbox.Checked) {
        $path = Show-ExcelOpenDialog -Title 'Sélectionner l''archive V1 (.csv)' -Filter 'Fichiers CSV (*.csv)|*.csv|Tous les fichiers (*.*)|*.*'
    }
    else {
        $path = Show-ExcelOpenDialog -Title 'Sélectionner la nomenclature V1 (.xlsx)'
    }
    if ($null -ne $path) { $v1Box.Text = $path }
})

$browseV2Button.Add_Click({
    $path = Show-ExcelOpenDialog -Title 'Sélectionner la nomenclature V2 (.xlsx)'
    if ($null -ne $path) {
        $v2Box.Text = $path
        if ([string]::IsNullOrWhiteSpace($outputBox.Text)) {
            $directory = Split-Path -Parent $path
            $name = [System.IO.Path]::GetFileNameWithoutExtension($path)
            $outputExtension = if ($evolPlanCheckbox.Checked) { 'xlsm' } else { 'xlsx' }
            $outputBox.Text = Join-Path $directory "$name`_compare.$outputExtension"
        }
    }
})

function Show-FolderDialog {
    param([string]$Description)
    $dialog = New-Object System.Windows.Forms.FolderBrowserDialog
    $dialog.Description = $Description
    $dialog.ShowNewFolderButton = $false
    if ($dialog.ShowDialog() -eq 'OK') {
        return $dialog.SelectedPath
    }
    return $null
}

$browseOldMarketButton.Add_Click({
    $path = Show-FolderDialog -Description 'Dossier de l''ancien marché'
    if ($null -ne $path) { $oldMarketBox.Text = $path }
})

$browseNewMarketButton.Add_Click({
    $path = Show-FolderDialog -Description 'Dossier du nouveau marché'
    if ($null -ne $path) { $newMarketBox.Text = $path }
})

$browseEvolModelButton.Add_Click({
    $path = Show-ExcelOpenDialog -Title 'Sélectionner le modèle EvolPlan (.xlsm)' -Filter 'Classeurs Excel (*.xlsm)|*.xlsm|Tous les fichiers (*.*)|*.*'
    if ($null -ne $path) { $evolModelBox.Text = $path }
})

function Update-CompareLayout {
    $top = 134
    if ($evolPlanCheckbox.Checked) {
        $evolPanel.Visible = $true
        $evolPanel.Top = 128
        $top = $evolPanel.Bottom + 12
    }
    else {
        $evolPanel.Visible = $false
    }
    $outputLabel.Top = $top + 4
    $outputBox.Top = $top
    $browseOutputButton.Top = $top
    $top += 42
    $infoLabel.Top = $top
    $logoBox.Top = $top
    $top += 56
    $runButton.Top = $top
    $top += 44
    $logLabel.Top = $top
    $top += 22
    $logBox.Top = $top
    $logBox.Height = [Math]::Max(120, $form.ClientSize.Height - $top - 16)
}

function Update-OutputFileExtension {
    $text = $outputBox.Text.Trim()
    if ([string]::IsNullOrWhiteSpace($text)) {
        return
    }
    $extension = if ($evolPlanCheckbox.Checked) { '.xlsm' } else { '.xlsx' }
    if ([System.IO.Path]::GetExtension($text) -ine $extension) {
        $outputBox.Text = [System.IO.Path]::ChangeExtension($text, $extension)
    }
}

$evolPlanCheckbox.Add_CheckedChanged({
    Update-OutputFileExtension
    Update-CompareLayout
})

$browseOutputButton.Add_Click({
    $dialog = New-Object System.Windows.Forms.SaveFileDialog
    if ($evolPlanCheckbox.Checked) {
        $dialog.Filter = 'Classeurs Excel (*.xlsm)|*.xlsm|Tous les fichiers (*.*)|*.*'
        $dialog.DefaultExt = 'xlsm'
    }
    else {
        $dialog.Filter = 'Fichiers Excel (*.xlsx)|*.xlsx|Tous les fichiers (*.*)|*.*'
        $dialog.DefaultExt = 'xlsx'
    }
    $dialog.Title = 'Choisir le fichier Excel de sortie'
    $dialog.OverwritePrompt = $true
    $dialog.AddExtension = $true
    if (-not [string]::IsNullOrWhiteSpace($v2Box.Text)) {
        $dialog.InitialDirectory = Split-Path -Parent $v2Box.Text
    }
    if ($dialog.ShowDialog() -eq 'OK') {
        $outputBox.Text = $dialog.FileName
    }
})

$runButton.Add_Click({ Invoke-GuiCompare -PreviewOnly $false })

Write-LogEntry -LogBox $logBox -Text 'Selectionnez un fichier V1 (.xlsx, ou .csv si case archive), un fichier V2 et la sortie (.xlsx).' -Color ([System.Drawing.Color]::Gray)

Set-NonoGuiChromeLook -Form $form
$runButton.UseVisualStyleBackColor = $false
$runButton.BackColor = [System.Drawing.Color]::FromArgb(255, 205, 205)
$runButton.FlatStyle = 'Standard'
Update-CompareLayout
[void]$form.ShowDialog()
