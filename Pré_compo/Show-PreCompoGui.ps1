#Requires -Version 5.1

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

try {
    if (-not ('Nono.Native.ConsoleWindow' -as [type])) {
        Add-Type -Namespace Nono.Native -Name ConsoleWindow -MemberDefinition @"
[System.Runtime.InteropServices.DllImport("kernel32.dll")]
public static extern System.IntPtr GetConsoleWindow();
[System.Runtime.InteropServices.DllImport("user32.dll")]
public static extern bool ShowWindow(System.IntPtr hWnd, int nCmdShow);
"@
    }
    $consoleHwnd = [Nono.Native.ConsoleWindow]::GetConsoleWindow()
    if ($consoleHwnd -ne [System.IntPtr]::Zero) {
        [void][Nono.Native.ConsoleWindow]::ShowWindow($consoleHwnd, 0)
    }
}
catch {
}

$nonoRoot = Split-Path -Parent $PSScriptRoot
$pptxCore = Join-Path $nonoRoot 'Maj_maquette\lib\PptxCore.ps1'
$refCore = Join-Path $nonoRoot '_ROBOTS\drainer\lib\RefServeurCore.ps1'
$preCore = Join-Path $PSScriptRoot 'lib\PreCompoCore.ps1'
if (-not (Test-Path -LiteralPath $pptxCore -PathType Leaf)) { throw "PptxCore introuvable : $pptxCore" }
if (-not (Test-Path -LiteralPath $refCore -PathType Leaf)) { throw "RefServeurCore introuvable : $refCore" }
if (-not (Test-Path -LiteralPath $preCore -PathType Leaf)) { throw "PreCompoCore introuvable : $preCore" }
. $pptxCore
. $refCore
. $preCore

function Add-LabeledControl {
    param(
        [System.Windows.Forms.Control]$Parent,
        [string]$LabelText,
        [int]$Top,
        [int]$LabelWidth = 120,
        [int]$ControlLeft = 136,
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

    $LogBox.SelectionStart = $LogBox.TextLength
    $LogBox.SelectionLength = 0
    $LogBox.SelectionColor = $Color
    $LogBox.AppendText("$Text`r`n")
    $LogBox.SelectionColor = $LogBox.ForeColor
    $LogBox.ScrollToCaret()
    [System.Windows.Forms.Application]::DoEvents()
}

function Get-LogColorForMessage {
    param([string]$Text)
    if ($Text -like 'ERREUR*') { return [System.Drawing.Color]::Red }
    if ($Text -like 'Ignore*') { return [System.Drawing.Color]::DarkOrange }
    if ($Text -like 'OK*') { return [System.Drawing.Color]::DarkGreen }
    if ($Text -like '*en cours*' -or $Text -like 'Compilation*') { return [System.Drawing.Color]::DarkBlue }
    return [System.Drawing.Color]::Black
}

function Set-NonoBrowseButtonLook {
    param([System.Windows.Forms.Control]$Parent)

    $buttonBlue = [System.Drawing.Color]::FromArgb(230, 242, 252)
    foreach ($control in @($Parent.Controls)) {
        if ($control -is [System.Windows.Forms.Button] -and $control.Text -ne 'Construire les PPTX') {
            $control.UseVisualStyleBackColor = $false
            $control.BackColor = $buttonBlue
            $control.FlatStyle = 'Standard'
        }
        if ($control.HasChildren) {
            Set-NonoBrowseButtonLook -Parent $control
        }
    }
}

$dataDir = Join-Path $nonoRoot '_DATA'
$defaultZip = Join-Path $dataDir 'RefServeur_EG.zip'
if (-not (Test-Path -LiteralPath $defaultZip -PathType Leaf)) {
    $defaultZip = Join-Path $dataDir 'RefServeur_NG.zip'
}
if (-not (Test-Path -LiteralPath $defaultZip -PathType Leaf)) {
    $defaultZip = Join-Path $dataDir 'RefServeur_L.zip'
}
$defaultExports = Join-Path $dataDir 'EXPORTS'

$form = New-Object System.Windows.Forms.Form
$form.Text = ('Pr' + [char]233 + '_compo')
$form.StartPosition = 'CenterScreen'
$form.FormBorderStyle = 'FixedDialog'
$form.MaximizeBox = $false
$form.ClientSize = New-Object System.Drawing.Size(780, 520)
$form.BackColor = [System.Drawing.Color]::White

$title = New-Object System.Windows.Forms.Label
$title.Text = ('Pr' + [char]233 + '_compo')
$title.Font = New-Object System.Drawing.Font('Segoe UI Semibold', 14, [System.Drawing.FontStyle]::Bold)
$title.AutoSize = $true
$title.Location = New-Object System.Drawing.Point(16, 12)
$title.ForeColor = [System.Drawing.Color]::FromArgb(20, 60, 90)
[void]$form.Controls.Add($title)

$hint = New-Object System.Windows.Forms.Label
$hint.Text = 'Filtre base = dossier du poste. Export : pieces HS seulement (colonne S/HS). Les pages des fichiers de meme nom sont combinees pour couvrir le plus de pieces HS, sans doublon inutile.'
$hint.AutoSize = $false
$hint.Size = New-Object System.Drawing.Size(750, 36)
$hint.Location = New-Object System.Drawing.Point(16, 42)
$hint.ForeColor = [System.Drawing.Color]::DimGray
[void]$form.Controls.Add($hint)

$zipBox = Add-LabeledControl -Parent $form -LabelText 'Base RefServeur :' -Top 86 -BuildControl {
    $t = New-Object System.Windows.Forms.TextBox
    $t.Width = 500
    if (Test-Path -LiteralPath $defaultZip -PathType Leaf) { $t.Text = $defaultZip }
    $t
}
$browseZip = New-Object System.Windows.Forms.Button
$browseZip.Text = 'Parcourir...'
$browseZip.Location = New-Object System.Drawing.Point(646, 86)
$browseZip.Size = New-Object System.Drawing.Size(110, 27)
[void]$form.Controls.Add($browseZip)

$csvBox = Add-LabeledControl -Parent $form -LabelText 'Export :' -Top 122 -BuildControl {
    $t = New-Object System.Windows.Forms.TextBox
    $t.Width = 500
    $t
}
$browseCsv = New-Object System.Windows.Forms.Button
$browseCsv.Text = 'Parcourir...'
$browseCsv.Location = New-Object System.Drawing.Point(646, 122)
$browseCsv.Size = New-Object System.Drawing.Size(110, 27)
[void]$form.Controls.Add($browseCsv)

$script:PreCompoPostes = @(Import-PreCompoPostes)
$posteCombo = Add-LabeledControl -Parent $form -LabelText 'Poste sortie :' -Top 158 -BuildControl {
    $c = New-Object System.Windows.Forms.ComboBox
    $c.DropDownStyle = 'DropDownList'
    $c.Width = 500
    $c
}
foreach ($poste in $script:PreCompoPostes) {
    [void]$posteCombo.Items.Add([string]$poste.Label)
}
if ($posteCombo.Items.Count -gt 0) {
    $posteCombo.SelectedIndex = 0
}

$folderBox = Add-LabeledControl -Parent $form -LabelText 'Dossier parent :' -Top 194 -BuildControl {
    $t = New-Object System.Windows.Forms.TextBox
    $t.Width = 500
    $t
}
$browseFolder = New-Object System.Windows.Forms.Button
$browseFolder.Text = 'Parcourir...'
$browseFolder.Location = New-Object System.Drawing.Point(646, 194)
$browseFolder.Size = New-Object System.Drawing.Size(110, 27)
[void]$form.Controls.Add($browseFolder)

$runButton = New-Object System.Windows.Forms.Button
$runButton.Text = 'Construire les PPTX'
$runButton.Location = New-Object System.Drawing.Point(16, 238)
$runButton.Size = New-Object System.Drawing.Size(748, 32)
$runButton.UseVisualStyleBackColor = $false
$runButton.BackColor = [System.Drawing.Color]::FromArgb(255, 205, 205)
$runButton.FlatStyle = 'Standard'
[void]$form.Controls.Add($runButton)

$logLabel = New-Object System.Windows.Forms.Label
$logLabel.Text = 'Journal :'
$logLabel.AutoSize = $true
$logLabel.Location = New-Object System.Drawing.Point(16, 284)
[void]$form.Controls.Add($logLabel)

$logBox = New-Object System.Windows.Forms.RichTextBox
$logBox.ReadOnly = $true
$logBox.Location = New-Object System.Drawing.Point(16, 306)
$logBox.Size = New-Object System.Drawing.Size(748, 194)
$logBox.Font = New-Object System.Drawing.Font('Consolas', 9)
$logBox.BackColor = [System.Drawing.Color]::White
[void]$form.Controls.Add($logBox)

function Set-PreCompoBusy {
    param([bool]$IsBusy)
    $zipBox.Enabled = -not $IsBusy
    $csvBox.Enabled = -not $IsBusy
    $posteCombo.Enabled = -not $IsBusy
    $folderBox.Enabled = -not $IsBusy
    $browseZip.Enabled = -not $IsBusy
    $browseCsv.Enabled = -not $IsBusy
    $browseFolder.Enabled = -not $IsBusy
    $runButton.Enabled = -not $IsBusy
}

$browseZip.Add_Click({
    $d = New-Object System.Windows.Forms.OpenFileDialog
    $d.Title = 'Base RefServeur'
    $d.Filter = 'Base ZIP (*.zip)|*.zip'
    $d.CheckFileExists = $true
    if (-not [string]::IsNullOrWhiteSpace($zipBox.Text) -and (Test-Path -LiteralPath $zipBox.Text -PathType Leaf)) {
        $d.InitialDirectory = [System.IO.Path]::GetDirectoryName($zipBox.Text)
        $d.FileName = [System.IO.Path]::GetFileName($zipBox.Text)
    }
    elseif (Test-Path -LiteralPath $dataDir) {
        $d.InitialDirectory = $dataDir
    }
    if ($d.ShowDialog() -eq 'OK') { $zipBox.Text = $d.FileName }
})

$browseCsv.Add_Click({
    $d = New-Object System.Windows.Forms.OpenFileDialog
    $d.Title = 'Fichier export Excel'
    $d.Filter = 'Fichier Excel (*.xlsx;*.xlsm)|*.xlsx;*.xlsm|Tous les fichiers (*.*)|*.*'
    $d.CheckFileExists = $true
    if (-not [string]::IsNullOrWhiteSpace($csvBox.Text) -and (Test-Path -LiteralPath $csvBox.Text -PathType Leaf)) {
        $d.InitialDirectory = [System.IO.Path]::GetDirectoryName($csvBox.Text)
        $d.FileName = [System.IO.Path]::GetFileName($csvBox.Text)
    }
    elseif (Test-Path -LiteralPath $defaultExports) {
        $d.InitialDirectory = $defaultExports
    }
    if ($d.ShowDialog() -eq 'OK') { $csvBox.Text = $d.FileName }
})

$browseFolder.Add_Click({
    $d = New-Object System.Windows.Forms.FolderBrowserDialog
    $d.Description = 'Dossier parent : les PPTX seront ecrits dans un sous-dossier du poste'
    $d.ShowNewFolderButton = $true
    if (-not [string]::IsNullOrWhiteSpace($folderBox.Text) -and (Test-Path -LiteralPath $folderBox.Text -PathType Container)) {
        $d.SelectedPath = $folderBox.Text
    }
    if ($d.ShowDialog() -eq 'OK') { $folderBox.Text = $d.SelectedPath }
})

$runButton.Add_Click({
    $zipPath = $zipBox.Text.Trim()
    $csvPath = $csvBox.Text.Trim()
    $outputFolder = $folderBox.Text.Trim()
    $posteName = ''
    if ($posteCombo.SelectedIndex -ge 0) {
        $posteName = [string]$posteCombo.SelectedItem
    }

    if ([string]::IsNullOrWhiteSpace($zipPath) -or -not (Test-Path -LiteralPath $zipPath -PathType Leaf)) {
        [System.Windows.Forms.MessageBox]::Show('Choisissez la base RefServeur (.zip).', 'Information', 'OK', 'Information') | Out-Null
        return
    }
    if ([string]::IsNullOrWhiteSpace($csvPath) -or -not (Test-Path -LiteralPath $csvPath -PathType Leaf)) {
        [System.Windows.Forms.MessageBox]::Show('Choisissez le fichier export (.xlsx).', 'Information', 'OK', 'Information') | Out-Null
        return
    }
    if ([string]::IsNullOrWhiteSpace($posteName)) {
        [System.Windows.Forms.MessageBox]::Show('Choisissez le poste de sortie.', 'Information', 'OK', 'Information') | Out-Null
        return
    }
    if ([string]::IsNullOrWhiteSpace($outputFolder)) {
        [System.Windows.Forms.MessageBox]::Show('Choisissez le dossier de sortie.', 'Information', 'OK', 'Information') | Out-Null
        return
    }

    try {
        Set-PreCompoBusy -IsBusy $true
        $form.Cursor = [System.Windows.Forms.Cursors]::WaitCursor
        $logBox.Clear()
        Write-LogEntry -LogBox $logBox -Text 'Construction en cours...' -Color ([System.Drawing.Color]::DarkBlue)

        $messageHandler = {
            param([string]$Message)
            Write-LogEntry -LogBox $logBox -Text $Message -Color (Get-LogColorForMessage -Text $Message)
        }.GetNewClosure()

        $result = Invoke-PreCompoFolderBuild -ZipPath $zipPath -ExportPath $csvPath -OutputFolder $outputFolder -PosteName $posteName -MessageHandler $messageHandler
        $summary = "Construction terminee.`nCrees : $($result.BuiltCount)`nIgnores : $($result.SkippedCount)`nErreurs : $($result.FailedCount)"
        $icon = if ($result.FailedCount -gt 0) { 'Warning' } else { 'Information' }
        [System.Windows.Forms.MessageBox]::Show($summary, ('Pr' + [char]233 + '_compo'), 'OK', $icon) | Out-Null
    }
    catch {
        Write-LogEntry -LogBox $logBox -Text $_.Exception.Message -Color ([System.Drawing.Color]::Red)
        [System.Windows.Forms.MessageBox]::Show($_.Exception.Message, 'Erreur', 'OK', 'Error') | Out-Null
    }
    finally {
        $form.Cursor = [System.Windows.Forms.Cursors]::Default
        Set-PreCompoBusy -IsBusy $false
    }
})

Write-LogEntry -LogBox $logBox -Text 'Indiquez la base, l''export, le poste de sortie et le dossier.' -Color ([System.Drawing.Color]::Gray)

Set-NonoBrowseButtonLook -Parent $form
[void]$form.ShowDialog()
