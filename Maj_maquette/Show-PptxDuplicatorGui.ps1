#Requires -Version 5.1

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

. "$PSScriptRoot\lib\PptxCore.ps1"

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

function Get-LogColorForMessage {
    param([string]$Text)

    if ($Text -like 'ERREUR*') {
        return [System.Drawing.Color]::Red
    }

    if ($Text -like 'Ignoré*') {
        return [System.Drawing.Color]::DarkOrange
    }

    if ($Text -like 'OK*') {
        return [System.Drawing.Color]::DarkGreen
    }

    if ($Text -like '*En cours*') {
        return [System.Drawing.Color]::DarkBlue
    }

    return [System.Drawing.Color]::Black
}

function Write-LogEntry {
    param(
        [System.Windows.Forms.RichTextBox]$LogBox,
        [string]$Text,
        [System.Drawing.Color]$Color
    )

    $LogBox.SelectionStart = $LogBox.TextLength
    $LogBox.SelectionLength = 0
    $LogBox.SelectionColor = $Color
    $LogBox.AppendText("$Text`r`n")
    $LogBox.SelectionColor = $LogBox.ForeColor
    $LogBox.ScrollToCaret()
    [System.Windows.Forms.Application]::DoEvents()
}

$form = New-Object System.Windows.Forms.Form
$form.Text = 'maj_maquette'
$form.StartPosition = 'CenterScreen'
$form.FormBorderStyle = 'FixedDialog'
$form.MaximizeBox = $false
$form.ClientSize = New-Object System.Drawing.Size(780, 560)

$folderBox = Add-LabeledControl -Parent $form -LabelText 'Dossier racine :' -Top 20 -BuildControl {
    $textBox = New-Object System.Windows.Forms.TextBox
    $textBox.Width = 380
    $textBox
}

$browseFolderButton = New-Object System.Windows.Forms.Button
$browseFolderButton.Text = 'Parcourir...'
$browseFolderButton.Location = New-Object System.Drawing.Point(670, 20)
$browseFolderButton.Size = New-Object System.Drawing.Size(90, 27)
$browseFolderButton.UseVisualStyleBackColor = $false
$browseFolderButton.BackColor = [System.Drawing.Color]::FromArgb(230, 242, 252)
$browseFolderButton.FlatStyle = 'Standard'
[void]$form.Controls.Add($browseFolderButton)

$folderBox.Text = 'Z:\02_FEG\Programmation\IVECO\Maj Maquette\Exemple\_LILLE MH 12M 3P GAZ DMS 12639869 202600306SA'

$infoLabel = New-Object System.Windows.Forms.Label
$infoLabel.Text = @'
Le dossier doit contenir MAQUETTE.pptx (modèle).
Chaque fichier .pptx des sous-dossiers est remasterisé sur place :
toutes ses pages sont conservées, avec le masque et les dispositions de la maquette.
'@
$infoLabel.AutoSize = $false
$infoLabel.Width = 740
$infoLabel.Height = 56
$infoLabel.Location = New-Object System.Drawing.Point(16, 58)
[void]$form.Controls.Add($infoLabel)

$scopeLabel = New-Object System.Windows.Forms.Label
$scopeLabel.Text = 'La version actuelle ne prend en compte que les Urbanway. Ne pas utiliser pour les GX.'
$scopeLabel.Font = New-Object System.Drawing.Font('Segoe UI', 9, [System.Drawing.FontStyle]::Bold)
$scopeLabel.ForeColor = [System.Drawing.Color]::FromArgb(140, 40, 0)
$scopeLabel.BackColor = [System.Drawing.Color]::FromArgb(255, 243, 205)
$scopeLabel.TextAlign = 'MiddleLeft'
$scopeLabel.AutoSize = $false
$scopeLabel.Width = 740
$scopeLabel.Height = 28
$scopeLabel.Padding = New-Object System.Windows.Forms.Padding(8, 0, 8, 0)
$scopeLabel.Location = New-Object System.Drawing.Point(16, 122)
[void]$form.Controls.Add($scopeLabel)

$runButton = New-Object System.Windows.Forms.Button
$runButton.Text = 'Lancer le traitement'
$runButton.Location = New-Object System.Drawing.Point(16, 162)
$runButton.Size = New-Object System.Drawing.Size(744, 32)
$runButton.UseVisualStyleBackColor = $false
$runButton.BackColor = [System.Drawing.Color]::FromArgb(255, 205, 205)
$runButton.FlatStyle = 'Standard'
[void]$form.Controls.Add($runButton)

$logLabel = New-Object System.Windows.Forms.Label
$logLabel.Text = 'Journal :'
$logLabel.AutoSize = $true
$logLabel.Location = New-Object System.Drawing.Point(16, 208)
[void]$form.Controls.Add($logLabel)

$logBox = New-Object System.Windows.Forms.RichTextBox
$logBox.ReadOnly = $true
$logBox.Location = New-Object System.Drawing.Point(16, 230)
$logBox.Size = New-Object System.Drawing.Size(744, 304)
$logBox.BackColor = [System.Drawing.Color]::White
$logBox.Font = New-Object System.Drawing.Font('Consolas', 9)
[void]$form.Controls.Add($logBox)

function Invoke-GuiBatchRemaster {
    $rootFolder = $folderBox.Text.Trim()

    if ([string]::IsNullOrWhiteSpace($rootFolder)) {
        [System.Windows.Forms.MessageBox]::Show('Veuillez sélectionner un dossier racine.', 'Information', 'OK', 'Information') | Out-Null
        return
    }

    if (-not (Test-Path -LiteralPath $rootFolder -PathType Container)) {
        [System.Windows.Forms.MessageBox]::Show("Dossier introuvable :`n$rootFolder", 'Erreur', 'OK', 'Error') | Out-Null
        return
    }

    $previousCursor = $form.Cursor
    $previousButtonText = $runButton.Text

    try {
        $logBox.Clear()
        $form.Cursor = [System.Windows.Forms.Cursors]::WaitCursor
        $runButton.Enabled = $false
        $browseFolderButton.Enabled = $false
        $folderBox.Enabled = $false
        $runButton.Text = 'Traitement en cours...'
        [System.Windows.Forms.Application]::DoEvents()

        $messageHandler = {
            param([string]$Message)
            Write-LogEntry -LogBox $logBox -Text $Message -Color (Get-LogColorForMessage -Text $Message)
        }.GetNewClosure()

        $result = Invoke-PptxFolderBatchRemaster -RootFolder $rootFolder -MessageHandler $messageHandler

        $summary = "Traitement terminé.`nRéussis : $($result.ProcessedCount)`nIgnorés : $($result.SkippedCount)`nErreurs : $($result.FailedCount)"
        $icon = if ($result.FailedCount -gt 0) { 'Warning' } else { 'Information' }
        [System.Windows.Forms.MessageBox]::Show($summary, 'Traitement terminé', 'OK', $icon) | Out-Null
    }
    catch {
        Write-LogEntry -LogBox $logBox -Text $_.Exception.Message -Color ([System.Drawing.Color]::Red)
        [System.Windows.Forms.MessageBox]::Show($_.Exception.Message, 'Erreur', 'OK', 'Error') | Out-Null
    }
    finally {
        $form.Cursor = $previousCursor
        $runButton.Enabled = $true
        $browseFolderButton.Enabled = $true
        $folderBox.Enabled = $true
        $runButton.Text = $previousButtonText
        [System.Windows.Forms.Application]::DoEvents()
    }
}

$browseFolderButton.Add_Click({
    $dialog = New-Object System.Windows.Forms.FolderBrowserDialog
    $dialog.Description = 'Sélectionner le dossier racine contenant MAQUETTE.pptx'
    $dialog.ShowNewFolderButton = $false

    if (-not [string]::IsNullOrWhiteSpace($folderBox.Text) -and (Test-Path -LiteralPath $folderBox.Text -PathType Container)) {
        $dialog.SelectedPath = $folderBox.Text
    }

    if ($dialog.ShowDialog() -eq 'OK') {
        $folderBox.Text = $dialog.SelectedPath
    }
})

$runButton.Add_Click({ Invoke-GuiBatchRemaster })

Write-LogEntry -LogBox $logBox -Text 'Sélectionnez le dossier racine contenant MAQUETTE.pptx, puis lancez le traitement.' -Color ([System.Drawing.Color]::Gray)

[void]$form.ShowDialog()
