#Requires -Version 5.1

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

[System.Windows.Forms.Application]::EnableVisualStyles()

$script:CommandeGuiReady = $false
$script:CommandeGuiCancelled = $false

$form = New-Object System.Windows.Forms.Form
$form.Text = 'suivi-commandes'
$form.StartPosition = 'CenterScreen'
$form.FormBorderStyle = 'Sizable'
$form.MaximizeBox = $true
$form.MinimumSize = New-Object System.Drawing.Size(800, 525)
$form.ClientSize = New-Object System.Drawing.Size(784, 660)
$form.UseWaitCursor = $true
$form.Cursor = [System.Windows.Forms.Cursors]::WaitCursor

$earlyIconPath = Join-Path (Split-Path -Parent $PSScriptRoot) 'nono bleu.ico'
if (-not (Test-Path -LiteralPath $earlyIconPath -PathType Leaf)) {
    $earlyIconPath = Join-Path $PSScriptRoot 'nono bleu.ico'
}
if (Test-Path -LiteralPath $earlyIconPath -PathType Leaf) {
    $form.Icon = New-Object System.Drawing.Icon($earlyIconPath)
}

$loadingPanel = New-Object System.Windows.Forms.Panel
$loadingPanel.Dock = 'Fill'
$loadingPanel.BackColor = [System.Drawing.Color]::White
$loadingPanel.Cursor = [System.Windows.Forms.Cursors]::WaitCursor

$loadingLabel = New-Object System.Windows.Forms.Label
$loadingLabel.Dock = 'Fill'
$loadingLabel.TextAlign = [System.Drawing.ContentAlignment]::MiddleCenter
$loadingLabel.Font = New-Object System.Drawing.Font('Segoe UI', 12)
$loadingLabel.ForeColor = [System.Drawing.Color]::FromArgb(70, 70, 80)
$loadingLabel.Text = 'Chargement en cours...'
$loadingLabel.Cursor = [System.Windows.Forms.Cursors]::WaitCursor
[void]$loadingPanel.Controls.Add($loadingLabel)
[void]$form.Controls.Add($loadingPanel)

$form.Add_FormClosing({
    if (-not $script:CommandeGuiReady) {
        $script:CommandeGuiCancelled = $true
    }
})

function Test-CommandeGuiStillOpen {
    return (-not $form.IsDisposed -and -not $script:CommandeGuiCancelled)
}

function Update-CommandeGuiLoading {
    param([string]$Text)

    if (-not (Test-CommandeGuiStillOpen)) {
        return
    }

    if (-not [string]::IsNullOrWhiteSpace($Text)) {
        $loadingLabel.Text = $Text
    }

    $form.UseWaitCursor = $true
    $form.Cursor = [System.Windows.Forms.Cursors]::WaitCursor
    $loadingPanel.BringToFront()
    $loadingPanel.Refresh()
    $form.Update()
    [System.Windows.Forms.Application]::DoEvents()
}

$form.Show()
$form.Activate()
$form.Refresh()
[System.Windows.Forms.Application]::DoEvents()

if (-not (Test-CommandeGuiStillOpen)) {
    return
}

try {
    Update-CommandeGuiLoading 'Initialisation...'
    . "$PSScriptRoot\lib\CommandeCore.ps1"
}
catch {
    if (Test-CommandeGuiStillOpen) {
        [System.Windows.Forms.MessageBox]::Show($_.Exception.Message, 'suivi-commandes', 'OK', 'Error') | Out-Null
        $form.Close()
    }
    return
}

if (-not (Test-CommandeGuiStillOpen)) {
    return
}

Update-CommandeGuiLoading ('Pr' + [char]233 + "paration de l'interface...")

if (-not ([System.Management.Automation.PSTypeName]'CommandeGuiScrollHelper').Type) {
    Add-Type @"
using System;
using System.Runtime.InteropServices;

public static class CommandeGuiScrollHelper
{
    private const int WM_HSCROLL = 0x0114;
    private const int WM_VSCROLL = 0x0115;
    private const int SB_LEFT = 6;
    private const int SB_TOP = 6;

    [DllImport("user32.dll", CharSet = CharSet.Auto)]
    private static extern IntPtr SendMessage(IntPtr hWnd, int msg, IntPtr wParam, IntPtr lParam);

    private const int EM_SETMARGINS = 0x00D3;
    private const int EC_LEFTMARGIN = 0x0001;

    public static void ResetScrollPosition(IntPtr handle)
    {
        if (handle == IntPtr.Zero) {
            return;
        }

        SendMessage(handle, WM_VSCROLL, (IntPtr)SB_TOP, IntPtr.Zero);
        SendMessage(handle, WM_HSCROLL, (IntPtr)SB_LEFT, IntPtr.Zero);
    }

    public static void SetLeftMargin(IntPtr handle, int pixels)
    {
        if (handle == IntPtr.Zero || pixels < 0) {
            return;
        }

        int margins = pixels | (pixels << 16);
        SendMessage(handle, EM_SETMARGINS, (IntPtr)EC_LEFTMARGIN, (IntPtr)margins);
    }

    private const int WM_SETREDRAW = 0x000B;

    public static void SetRedraw(IntPtr handle, bool allow)
    {
        if (handle == IntPtr.Zero) {
            return;
        }

        SendMessage(handle, WM_SETREDRAW, allow ? (IntPtr)1 : IntPtr.Zero, IntPtr.Zero);
    }
}
"@
}

function Reset-CommandeResultView {
    param(
        [Parameter(Mandatory = $true)]
        [System.Windows.Forms.TextBoxBase]$ResultBox
    )

    if ($ResultBox.IsDisposed) {
        return
    }

    $ResultBox.SelectionStart = 0
    $ResultBox.SelectionLength = 0
    [CommandeGuiScrollHelper]::ResetScrollPosition($ResultBox.Handle)
}

function Get-CommandeReportLineStyle {
    param([string]$Line)

    $trimmed = if ($null -eq $Line) { '' } else { $Line.Trim() }

    if ($trimmed -like '===*') {
        return [PSCustomObject]@{ Color = [System.Drawing.Color]::FromArgb(40, 50, 120); Bold = $true }
    }

    if ($trimmed -like '---*') {
        if ($trimmed -like '*Commentaires*') {
            return [PSCustomObject]@{ Color = [System.Drawing.Color]::FromArgb(20, 80, 150); Bold = $true }
        }
        if ($trimmed -like '*CT*') {
            return [PSCustomObject]@{ Color = [System.Drawing.Color]::FromArgb(0, 110, 70); Bold = $true }
        }
        if ($trimmed -like '*OPT*') {
            return [PSCustomObject]@{ Color = [System.Drawing.Color]::FromArgb(120, 40, 120); Bold = $true }
        }
        if ($trimmed -like '*FLF*' -or $trimmed -like '*Composants*') {
            return [PSCustomObject]@{ Color = [System.Drawing.Color]::FromArgb(0, 110, 130); Bold = $true }
        }
        if ($trimmed -like '*VAN*') {
            return [PSCustomObject]@{ Color = [System.Drawing.Color]::FromArgb(50, 90, 140); Bold = $true }
        }

        return [PSCustomObject]@{ Color = [System.Drawing.Color]::FromArgb(20, 80, 150); Bold = $true }
    }

    if ($trimmed -like 'Facteur*' -or $trimmed -like 'Commande de référence*' -or $trimmed -like 'Critère*') {
        return [PSCustomObject]@{ Color = [System.Drawing.Color]::FromArgb(140, 70, 10); Bold = $true }
    }

    if ($trimmed -like 'FLF :*' -or $trimmed -like 'FT :*') {
        return [PSCustomObject]@{ Color = [System.Drawing.Color]::FromArgb(0, 110, 130); Bold = $true }
    }

    if ($trimmed -like 'Path BE*' -or $trimmed -like 'Path méthodes*') {
        return [PSCustomObject]@{ Color = [System.Drawing.Color]::FromArgb(0, 90, 160); Bold = $false }
    }

    if ($trimmed -like 'Numéro de commande*' -or $trimmed -like 'Affaire*' -or $trimmed -like 'Client*' -or $trimmed -like 'VP *' -or $trimmed -like 'VP:*' -or $trimmed -like 'Modèle*') {
        return [PSCustomObject]@{ Color = [System.Drawing.Color]::FromArgb(20, 80, 150); Bold = $true }
    }

    if ($trimmed -like 'Écarts affichés*') {
        return [PSCustomObject]@{ Color = [System.Drawing.Color]::FromArgb(90, 90, 110); Bold = $false }
    }

    if ($trimmed -like 'Propres à*') {
        return [PSCustomObject]@{ Color = [System.Drawing.Color]::FromArgb(90, 90, 110); Bold = $false }
    }

    if ($trimmed -like '(aucun*' -or $trimmed -like '(aucune*') {
        return [PSCustomObject]@{ Color = [System.Drawing.Color]::Gray; Bold = $false }
    }

    return [PSCustomObject]@{ Color = [System.Drawing.Color]::FromArgb(30, 30, 30); Bold = $false }
}

function Set-CommandeCompareResultText {
    param(
        [Parameter(Mandatory = $true)]
        [System.Windows.Forms.RichTextBox]$ResultBox,
        [Parameter(Mandatory = $true)]
        [string]$Text
    )

    if ($null -eq $script:ReportRegularFont) {
        $script:ReportRegularFont = New-Object System.Drawing.Font('Segoe UI', 9, [System.Drawing.FontStyle]::Regular)
        $script:ReportBoldFont = New-Object System.Drawing.Font('Segoe UI', 9, [System.Drawing.FontStyle]::Bold)
        $script:ReportLinkFont = New-Object System.Drawing.Font('Segoe UI', 9, [System.Drawing.FontStyle]::Underline)
        $script:ReportMonoFont = New-Object System.Drawing.Font('Consolas', 9, [System.Drawing.FontStyle]::Regular)
        $script:ReportMonoBoldFont = New-Object System.Drawing.Font('Consolas', 9, [System.Drawing.FontStyle]::Bold)
    }

    $handleCreated = $ResultBox.IsHandleCreated
    if ($handleCreated) {
        [CommandeGuiScrollHelper]::SetRedraw($ResultBox.Handle, $false)
    }

    try {
        $ResultBox.Clear()
        $links = New-Object System.Collections.Generic.List[object]
        $lines = @($Text -split '\r?\n')
        $lastIndex = $lines.Count - 1
        for ($index = 0; $index -le $lastIndex; $index++) {
            $line = [string]$lines[$index]
            $suffix = if ($index -lt $lastIndex) { "`n" } else { '' }

            if ($line.StartsWith("LINK`t")) {
                $parts = @($line -split "`t", 3)
                $display = if ($parts.Count -gt 1) { $parts[1] } else { 'Path' }
                $target = if ($parts.Count -gt 2) { $parts[2] } else { '' }
                $style = Get-CommandeReportLineStyle -Line $display
                $ResultBox.SelectionStart = $ResultBox.TextLength
                $ResultBox.SelectionLength = 0
                $ResultBox.SelectionColor = $style.Color
                $ResultBox.SelectionFont = $script:ReportLinkFont
                $linkStart = $ResultBox.Text.Length
                $ResultBox.AppendText($display)
                [void]$links.Add([PSCustomObject]@{
                    Start  = $linkStart
                    Length = ($ResultBox.Text.Length - $linkStart)
                    Path   = $target
                    Label  = $display
                })
                $ResultBox.AppendText($suffix)
                continue
            }

            if ($line.StartsWith("TABLE`t") -or $line.StartsWith("TABLEH`t")) {
                $isHeader = $line.StartsWith("TABLEH`t")
                $tableText = ($line -split "`t", 2)[1]
                $ResultBox.SelectionStart = $ResultBox.TextLength
                $ResultBox.SelectionLength = 0
                $ResultBox.SelectionColor = if ($isHeader) { [System.Drawing.Color]::FromArgb(40, 50, 120) } else { [System.Drawing.Color]::FromArgb(30, 30, 30) }
                $ResultBox.SelectionFont = if ($isHeader) { $script:ReportMonoBoldFont } else { $script:ReportMonoFont }
                $ResultBox.AppendText($tableText + $suffix)
                continue
            }

            $style = Get-CommandeReportLineStyle -Line $line
            $ResultBox.SelectionStart = $ResultBox.TextLength
            $ResultBox.SelectionLength = 0
            $ResultBox.SelectionColor = $style.Color
            $ResultBox.SelectionFont = if ($style.Bold) { $script:ReportBoldFont } else { $script:ReportRegularFont }
            $ResultBox.AppendText($line + $suffix)
        }

        $ResultBox.Tag = @($links.ToArray())
    }
    finally {
        if ($handleCreated -and -not $ResultBox.IsDisposed) {
            [CommandeGuiScrollHelper]::SetRedraw($ResultBox.Handle, $true)
            $ResultBox.Invalidate()
        }
    }

    Reset-CommandeResultView -ResultBox $ResultBox
}

function Open-CommandeHyperlink {
    param([string]$LinkText)

    if ([string]::IsNullOrWhiteSpace($LinkText)) {
        return
    }

    $targetPath = $LinkText.Trim()
    try {
        if ($targetPath -like 'file:*') {
            $uri = [System.Uri]$targetPath
            if ($uri.IsFile) {
                $targetPath = $uri.LocalPath
            }
        }

        if (-not (Test-Path -LiteralPath $targetPath)) {
            return
        }

        Start-Process -FilePath 'explorer.exe' -ArgumentList @("`"$targetPath`"")
    }
    catch {
        return
    }
}

function Get-CommandeReportLinkAtIndex {
    param(
        [Parameter(Mandatory = $true)]
        [System.Windows.Forms.RichTextBox]$ResultBox,
        [int]$Index
    )

    foreach ($link in @($ResultBox.Tag)) {
        if ($null -eq $link) {
            continue
        }

        $start = [int]$link.Start
        $end = $start + [int]$link.Length
        if ($Index -ge $start -and $Index -le $end) {
            return $link
        }
    }

    if ($Index -lt 0 -or $Index -gt $ResultBox.TextLength) {
        return $null
    }

    $lineIndex = $ResultBox.GetLineFromCharIndex($Index)
    $lineText = ''
    if ($lineIndex -ge 0 -and $lineIndex -lt $ResultBox.Lines.Length) {
        $lineText = [string]$ResultBox.Lines[$lineIndex]
    }

    foreach ($link in @($ResultBox.Tag)) {
        if ($null -eq $link) {
            continue
        }

        $label = [string]$link.Label
        if (-not [string]::IsNullOrWhiteSpace($label) -and $lineText -eq $label) {
            return $link
        }
    }

    return $null
}

function Register-CommandeReportLinkHandlers {
    param(
        [Parameter(Mandatory = $true)]
        [System.Windows.Forms.RichTextBox]$ResultBox
    )

    $openLink = {
        $charIndex = $this.GetCharIndexFromPosition($_.Location)
        $link = Get-CommandeReportLinkAtIndex -ResultBox $this -Index $charIndex
        if ($null -ne $link) {
            Open-CommandeHyperlink -LinkText $link.Path
        }
    }

    $ResultBox.Add_MouseMove({
        $charIndex = $this.GetCharIndexFromPosition($_.Location)
        $link = Get-CommandeReportLinkAtIndex -ResultBox $this -Index $charIndex
        $this.Cursor = if ($null -ne $link) { [System.Windows.Forms.Cursors]::Hand } else { [System.Windows.Forms.Cursors]::IBeam }
    })

    $ResultBox.Add_MouseDown($openLink)
}

function Register-CommandeCompareResultBox {
    param(
        [Parameter(Mandatory = $true)]
        [System.Windows.Forms.TextBoxBase]$ResultBox
    )

    $ResultBox.Add_HandleCreated({
        [CommandeGuiScrollHelper]::SetLeftMargin($this.Handle, 8)
    })

    if ($ResultBox.IsHandleCreated) {
        [CommandeGuiScrollHelper]::SetLeftMargin($ResultBox.Handle, 8)
    }
}

function Write-CommandeCompareSummaryToLog {
    param(
        [System.Windows.Forms.RichTextBox]$LogBox,
        [Parameter(Mandatory = $true)]
        [object]$Comparison,
        [Parameter(Mandatory = $true)]
        [string]$LeftNumero,
        [Parameter(Mandatory = $true)]
        [string]$RightNumero
    )

    $leftComments = @(ConvertTo-CommandeDiffItemList -Value $Comparison.Commentaires.OnlyLeft)
    $rightComments = @(ConvertTo-CommandeDiffItemList -Value $Comparison.Commentaires.OnlyRight)

    Write-LogEntry -LogBox $LogBox -Text "Comparaison $LeftNumero vs $RightNumero : commentaires $($leftComments.Count) écart(s) à gauche, $($rightComments.Count) écart(s) à droite." -Color ([System.Drawing.Color]::DarkBlue)

    foreach ($item in $leftComments) {
        Write-LogEntry -LogBox $LogBox -Text "  [gauche / $LeftNumero] $item" -Color ([System.Drawing.Color]::Black)
    }

    foreach ($item in $rightComments) {
        Write-LogEntry -LogBox $LogBox -Text "  [droite / $RightNumero] $item" -Color ([System.Drawing.Color]::Black)
    }
}

function Schedule-CommandeCompareViewReset {
    param(
        [Parameter(Mandatory = $true)]
        [System.Windows.Forms.TextBoxBase[]]$ResultBoxes
    )

    $resetTimer = New-Object System.Windows.Forms.Timer
    $resetTimer.Interval = 50
    $resetTimer.Tag = @($ResultBoxes)
    $resetTimer.Add_Tick({
        $this.Stop()
        foreach ($resultBox in @($this.Tag)) {
            Reset-CommandeResultView -ResultBox $resultBox
        }

        $this.Dispose()
    })
    $resetTimer.Start()
}

function New-CommandeCompareResultBox {
    param(
        [Parameter(Mandatory = $true)]
        [string]$HeaderText,

        [switch]$Compact
    )

    $columnPanel = New-Object System.Windows.Forms.Panel
    $columnPanel.Dock = 'Fill'

    $headerLabel = New-Object System.Windows.Forms.Label
    $headerLabel.Text = $HeaderText
    $headerLabel.Dock = 'Top'
    $headerLabel.AutoSize = $false
    if ($Compact) {
        $headerLabel.Height = 22
        $headerLabel.Padding = New-Object System.Windows.Forms.Padding(4, 1, 4, 0)
    }
    else {
        $headerLabel.Height = 32
        $headerLabel.Padding = New-Object System.Windows.Forms.Padding(6, 6, 6, 4)
    }
    $headerLabel.Font = New-Object System.Drawing.Font('Segoe UI', 9, [System.Drawing.FontStyle]::Bold)
    $headerLabel.TextAlign = [System.Drawing.ContentAlignment]::MiddleLeft
    $headerLabel.AutoEllipsis = $true

    $contentPanel = New-Object System.Windows.Forms.Panel
    $contentPanel.Dock = 'Fill'
    if ($Compact) {
        $contentPanel.Padding = New-Object System.Windows.Forms.Padding(4, 2, 4, 2)
    }
    else {
        $contentPanel.Padding = New-Object System.Windows.Forms.Padding(6, 6, 6, 4)
    }
    $contentPanel.BackColor = [System.Drawing.SystemColors]::Window
    $contentPanel.BorderStyle = 'FixedSingle'

    $resultBox = New-Object System.Windows.Forms.RichTextBox
    $resultBox.ReadOnly = $true
    $resultBox.Multiline = $true
    $resultBox.WordWrap = $true
    $resultBox.ScrollBars = 'Vertical'
    $resultBox.BorderStyle = 'None'
    $resultBox.DetectUrls = $true
    $resultBox.HideSelection = $true
    $resultBox.Add_LinkClicked({
        Open-CommandeHyperlink -LinkText $_.LinkText
    })
    $resultBox.Dock = 'Fill'
    $resultBox.Font = New-Object System.Drawing.Font('Segoe UI', 9)
    $resultBox.BackColor = [System.Drawing.SystemColors]::Window
    [void]$contentPanel.Controls.Add($resultBox)
    Register-CommandeCompareResultBox -ResultBox $resultBox
    Register-CommandeReportLinkHandlers -ResultBox $resultBox

    # Fill d'abord, Top ensuite : évite que l'en-tête masque le début du texte.
    [void]$columnPanel.Controls.Add($contentPanel)
    [void]$columnPanel.Controls.Add($headerLabel)

    return [PSCustomObject]@{
        ColumnPanel = $columnPanel
        Header      = $headerLabel
        ResultBox   = $resultBox
    }
}

function Set-CommandeGuiButtonLook {
    param([System.Windows.Forms.Control]$Parent)

    foreach ($control in @($Parent.Controls)) {
        if ($control -is [System.Windows.Forms.Button]) {
            $control.UseVisualStyleBackColor = $false
            $control.BackColor = [System.Drawing.Color]::FromArgb(230, 242, 252)
            $control.FlatStyle = 'Standard'
        }
        if ($control.HasChildren) {
            Set-CommandeGuiButtonLook -Parent $control
        }
    }
}

function Set-CommandeActionButtonLook {
    param([System.Windows.Forms.Button]$Button)

    $Button.UseVisualStyleBackColor = $false
    $Button.BackColor = [System.Drawing.Color]::FromArgb(255, 205, 205)
    $Button.FlatStyle = 'Standard'
}

function Set-CommandeGuiTabLook {
    param([System.Windows.Forms.TabControl]$TabControl)

    $pageGreen = [System.Drawing.Color]::FromArgb(236, 247, 232)
    foreach ($page in @($TabControl.TabPages)) {
        $page.UseVisualStyleBackColor = $false
        $page.BackColor = $pageGreen
    }

    $script:CommandeBottomTabControl = $TabControl
    $tabWidth = 140
    $graphics = $TabControl.CreateGraphics()
    try {
        foreach ($page in @($TabControl.TabPages)) {
            $needed = [int][Math]::Ceiling($graphics.MeasureString($page.Text, $TabControl.Font).Width) + 28
            if ($needed -gt $tabWidth) {
                $tabWidth = $needed
            }
        }
    }
    finally {
        $graphics.Dispose()
    }

    $TabControl.Padding = New-Object System.Drawing.Point(14, 5)
    $TabControl.SizeMode = [System.Windows.Forms.TabSizeMode]::Fixed
    $TabControl.ItemSize = New-Object System.Drawing.Size($tabWidth, 28)
    $TabControl.DrawMode = [System.Windows.Forms.TabDrawMode]::OwnerDrawFixed
    $TabControl.Add_DrawItem({
        try {
            $e = $_
            $ctrl = $script:CommandeBottomTabControl
            if ($null -eq $e -or $null -eq $ctrl) {
                return
            }
            if ($e.Index -lt 0 -or $e.Index -ge $ctrl.TabCount) {
                return
            }

            $page = $ctrl.TabPages[$e.Index]
            $bounds = $e.Bounds
            $selected = ($ctrl.SelectedIndex -eq $e.Index)
            $fill = if ($selected) {
                [System.Drawing.Color]::FromArgb(206, 232, 200)
            }
            else {
                [System.Drawing.Color]::FromArgb(228, 242, 224)
            }
            $fillBrush = New-Object System.Drawing.SolidBrush($fill)
            $e.Graphics.FillRectangle($fillBrush, $bounds)
            $fillBrush.Dispose()

            $border = New-Object System.Drawing.Pen([System.Drawing.Color]::FromArgb(176, 208, 170))
            $e.Graphics.DrawRectangle($border, $bounds.X, $bounds.Y, $bounds.Width - 1, $bounds.Height - 1)
            $border.Dispose()

            $sf = New-Object System.Drawing.StringFormat
            $sf.Alignment = [System.Drawing.StringAlignment]::Center
            $sf.LineAlignment = [System.Drawing.StringAlignment]::Center
            $sf.Trimming = [System.Drawing.StringTrimming]::EllipsisCharacter
            $textBrush = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(40, 72, 40))
            $rectF = New-Object System.Drawing.RectangleF([float]($bounds.X + 6), [float]$bounds.Y, [float]($bounds.Width - 12), [float]$bounds.Height)
            $e.Graphics.DrawString($page.Text, $ctrl.Font, $textBrush, $rectF, $sf)
            $textBrush.Dispose()
            $sf.Dispose()
        }
        catch {
        }
    })
}

function Add-LabeledControl {
    param(
        [System.Windows.Forms.Control]$Parent,
        [string]$LabelText,
        [int]$Top,
        [int]$LabelLeft = 16,
        [int]$LabelWidth = 150,
        [int]$ControlLeft = 170,
        [scriptblock]$BuildControl
    )

    $label = New-Object System.Windows.Forms.Label
    $label.Text = $LabelText
    $label.AutoSize = $false
    $label.Width = $LabelWidth
    $label.Height = 20
    $label.Location = New-Object System.Drawing.Point($LabelLeft, ($Top + 4))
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

    if ($Text -like 'AVERTISSEMENT*') {
        return [System.Drawing.Color]::DarkOrange
    }

    if ($Text -like 'OK*') {
        return [System.Drawing.Color]::DarkGreen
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

function New-CommandeDetailTabPage {
    $tabPage = New-Object System.Windows.Forms.TabPage
    $tabPage.Text = 'Détail commande'
    $tabPage.Padding = New-Object System.Windows.Forms.Padding(8)

    $detailView = New-CommandeCompareResultBox -HeaderText 'Aucune commande sélectionnée'
    [void]$tabPage.Controls.Add($detailView.ColumnPanel)

    Set-CommandeCompareResultText -ResultBox $detailView.ResultBox -Text 'Effectuez une recherche pour afficher le détail complet d''une commande.'

    return [PSCustomObject]@{
        TabPage    = $tabPage
        Header     = $detailView.Header
        DetailBox  = $detailView.ResultBox
    }
}

function Set-CommandeDetailView {
    param(
        [Parameter(Mandatory = $true)]
        [object]$DetailTab,
        [Parameter(Mandatory = $true)]
        [string]$HeaderText,
        [Parameter(Mandatory = $true)]
        [string]$DetailText
    )

    $DetailTab.Header.Text = $HeaderText
    Set-CommandeCompareResultText -ResultBox $DetailTab.DetailBox -Text $DetailText
}

function New-CommandeComposantSearchTabPage {
    $tabPage = New-Object System.Windows.Forms.TabPage
    $tabPage.Text = 'Recherche FLF/FT'
    $tabPage.Padding = New-Object System.Windows.Forms.Padding(8, 4, 8, 4)

    $inputPanel = New-Object System.Windows.Forms.Panel
    $inputPanel.Dock = 'Top'
    $inputPanel.Height = 54

    $flfBox = Add-LabeledControl -Parent $inputPanel -LabelText 'FLF :' -Top 2 -LabelLeft 4 -LabelWidth 40 -ControlLeft 48 -BuildControl {
        $textBox = New-Object System.Windows.Forms.TextBox
        $textBox.Width = 280
        $textBox.Text = [string]$script:CommandeDefaults.Flf
        $textBox
    }

    $ftBox = Add-LabeledControl -Parent $inputPanel -LabelText 'FT :' -Top 2 -LabelLeft 340 -LabelWidth 30 -ControlLeft 374 -BuildControl {
        $textBox = New-Object System.Windows.Forms.TextBox
        $textBox.Width = 180
        $textBox.Text = [string]$script:CommandeDefaults.Ft
        $textBox
    }

    $searchComposantButton = New-Object System.Windows.Forms.Button
    $searchComposantButton.Text = 'Rechercher'
    $searchComposantButton.Location = New-Object System.Drawing.Point(634, 2)
    $searchComposantButton.Size = New-Object System.Drawing.Size(100, 27)
    [void]$inputPanel.Controls.Add($searchComposantButton)

    $searchHintLabel = New-Object System.Windows.Forms.Label
    $searchHintLabel.Text = 'Saisir une ou plusieurs FLF et/ou FT séparées par ;. Une commande est retenue seulement si elle contient toutes les valeurs saisies.'
    $searchHintLabel.AutoSize = $false
    $searchHintLabel.Width = 752
    $searchHintLabel.Height = 20
    $searchHintLabel.Location = New-Object System.Drawing.Point(4, 32)
    $searchHintLabel.ForeColor = [System.Drawing.Color]::DimGray
    [void]$inputPanel.Controls.Add($searchHintLabel)

    $resultView = New-CommandeCompareResultBox -HeaderText 'Résultats' -Compact
    [void]$tabPage.Controls.Add($resultView.ColumnPanel)
    [void]$tabPage.Controls.Add($inputPanel)

    Set-CommandeCompareResultText -ResultBox $resultView.ResultBox -Text 'Saisissez une FLF et/ou une FT puis cliquez sur Rechercher.'

    return [PSCustomObject]@{
        TabPage       = $tabPage
        FlfBox        = $flfBox
        FtBox         = $ftBox
        SearchButton  = $searchComposantButton
        HintLabel     = $searchHintLabel
        ResultHeader  = $resultView.Header
        ResultBox     = $resultView.ResultBox
    }
}

function New-CommandeSimilarityTabPage {
    $tabPage = New-Object System.Windows.Forms.TabPage
    $tabPage.Text = 'Meilleures similitudes'
    $tabPage.Padding = New-Object System.Windows.Forms.Padding(8, 4, 8, 4)

    $inputPanel = New-Object System.Windows.Forms.Panel
    $inputPanel.Dock = 'Top'
    $inputPanel.Height = 94

    $commandeBox = Add-LabeledControl -Parent $inputPanel -LabelText 'Commande :' -Top 2 -LabelLeft 4 -LabelWidth 72 -ControlLeft 76 -BuildControl {
        $textBox = New-Object System.Windows.Forms.TextBox
        $textBox.Width = 128
        $textBox.Text = [string]$script:CommandeDefaults.SimilarityCommande
        $textBox
    }

    $countBox = Add-LabeledControl -Parent $inputPanel -LabelText 'Nb :' -Top 2 -LabelLeft 208 -LabelWidth 24 -ControlLeft 232 -BuildControl {
        $numeric = New-Object System.Windows.Forms.NumericUpDown
        $numeric.Minimum = 1
        $numeric.Maximum = 50
        $numeric.Value = [Math]::Min($numeric.Maximum, [Math]::Max($numeric.Minimum, [decimal]$script:CommandeDefaults.SimilarityCount))
        $numeric.Width = 42
        $numeric
    }

    $searchButton = New-Object System.Windows.Forms.Button
    $searchButton.Text = 'Rechercher'
    $searchButton.Location = New-Object System.Drawing.Point(634, 2)
    $searchButton.Size = New-Object System.Drawing.Size(100, 27)
    [void]$inputPanel.Controls.Add($searchButton)

    $sameModeleBox = New-Object System.Windows.Forms.CheckBox
    $sameModeleBox.Text = 'Même modèle'
    $sameModeleBox.AutoSize = $true
    $sameModeleBox.Location = New-Object System.Drawing.Point(282, 6)
    $sameModeleBox.Checked = [bool]$script:CommandeDefaults.SimilaritySameModele
    [void]$inputPanel.Controls.Add($sameModeleBox)

    $smallerVanBox = New-Object System.Windows.Forms.CheckBox
    $smallerVanBox.Text = 'N° VAN plus petit'
    $smallerVanBox.AutoSize = $true
    $smallerVanBox.Location = New-Object System.Drawing.Point(385, 6)
    $smallerVanBox.Checked = [bool]$script:CommandeDefaults.SimilaritySmallerVan
    [void]$inputPanel.Controls.Add($smallerVanBox)

    $traiteMethodesBox = New-Object System.Windows.Forms.CheckBox
    $traiteMethodesBox.Text = 'Traité Méthodes'
    $traiteMethodesBox.AutoSize = $true
    $traiteMethodesBox.Location = New-Object System.Drawing.Point(504, 6)
    $traiteMethodesBox.Checked = [bool]$script:CommandeDefaults.SimilarityTraiteMethodes
    [void]$inputPanel.Controls.Add($traiteMethodesBox)

    $modeLabel = New-Object System.Windows.Forms.Label
    $modeLabel.Text = 'Facteur :'
    $modeLabel.AutoSize = $true
    $modeLabel.Location = New-Object System.Drawing.Point(4, 34)
    [void]$inputPanel.Controls.Add($modeLabel)

    $optCtRadio = New-Object System.Windows.Forms.RadioButton
    $optCtRadio.Text = 'OPT-CT'
    $optCtRadio.AutoSize = $true
    $optCtRadio.Checked = $true
    $optCtRadio.Location = New-Object System.Drawing.Point(94, 32)
    [void]$inputPanel.Controls.Add($optCtRadio)

    $flfRadio = New-Object System.Windows.Forms.RadioButton
    $flfRadio.Text = 'FLF'
    $flfRadio.AutoSize = $true
    $flfRadio.Checked = $false
    $flfRadio.Location = New-Object System.Drawing.Point(184, 32)
    [void]$inputPanel.Controls.Add($flfRadio)

    $hintLabel = New-Object System.Windows.Forms.Label
    $hintLabel.Text = 'OPT-CT : facteur et rapport = commentaires + CT + OPT. FLF : facteur et rapport = FLF en plus/moins + quantit' + [char]233 + 's. M' + [char]234 + 'me mod' + [char]232 + 'le : limiter au m' + [char]234 + 'me mod' + [char]232 + 'le. N' + [char]176 + ' VAN plus petit : uniquement si le premier VAN est inf' + [char]233 + 'rieur ' + [char]224 + ' celui de la commande saisie. Trait' + [char]233 + ' M' + [char]233 + 'thodes : uniquement les commandes avec Trait' + [char]233 + ' = OUI.'
    $hintLabel.AutoSize = $false
    $hintLabel.Width = 752
    $hintLabel.Height = 40
    $hintLabel.Location = New-Object System.Drawing.Point(4, 52)
    $hintLabel.ForeColor = [System.Drawing.Color]::DimGray
    [void]$inputPanel.Controls.Add($hintLabel)

    $resultView = New-CommandeCompareResultBox -HeaderText 'Similitudes' -Compact
    [void]$tabPage.Controls.Add($resultView.ColumnPanel)
    [void]$tabPage.Controls.Add($inputPanel)

    Set-CommandeCompareResultText -ResultBox $resultView.ResultBox -Text 'Saisissez une commande puis cliquez sur Rechercher.'

    return [PSCustomObject]@{
        TabPage       = $tabPage
        CommandeBox   = $commandeBox
        CountBox      = $countBox
        SearchButton  = $searchButton
        SameModeleBox = $sameModeleBox
        SmallerVanBox = $smallerVanBox
        TraiteMethodesBox = $traiteMethodesBox
        OptCtRadio    = $optCtRadio
        FlfRadio      = $flfRadio
        HintLabel     = $hintLabel
        ResultHeader  = $resultView.Header
        ResultBox     = $resultView.ResultBox
    }
}

function New-CommandeExportTabPage {
    $tabPage = New-Object System.Windows.Forms.TabPage
    $tabPage.Text = 'Export données'
    $tabPage.Padding = New-Object System.Windows.Forms.Padding(8, 4, 8, 4)

    $inputPanel = New-Object System.Windows.Forms.Panel
    $inputPanel.Dock = 'Top'
    $inputPanel.Height = 64

    $resumeRadio = New-Object System.Windows.Forms.RadioButton
    $resumeRadio.Text = 'Résumé : commande, affaire, VP, premier VAN, modèle'
    $resumeRadio.AutoSize = $true
    $resumeRadio.Location = New-Object System.Drawing.Point(8, 2)
    $resumeRadio.Checked = $true
    [void]$inputPanel.Controls.Add($resumeRadio)

    $resumeVanRadio = New-Object System.Windows.Forms.RadioButton
    $resumeVanRadio.Text = 'Résumé + VAN : une ligne par VAN (mêmes colonnes)'
    $resumeVanRadio.AutoSize = $true
    $resumeVanRadio.Location = New-Object System.Drawing.Point(8, 20)
    [void]$inputPanel.Controls.Add($resumeVanRadio)

    $exportButton = New-Object System.Windows.Forms.Button
    $exportButton.Text = 'Exporter...'
    $exportButton.Location = New-Object System.Drawing.Point(634, 2)
    $exportButton.Size = New-Object System.Drawing.Size(100, 27)
    [void]$inputPanel.Controls.Add($exportButton)

    $hintLabel = New-Object System.Windows.Forms.Label
    $hintLabel.Text = 'Le fichier CSV (séparateur ;) s''ouvre dans Excel. Le résumé + VAN duplique la ligne de commande pour chaque VAN.'
    $hintLabel.AutoSize = $false
    $hintLabel.Width = 752
    $hintLabel.Height = 20
    $hintLabel.Location = New-Object System.Drawing.Point(4, 42)
    $hintLabel.ForeColor = [System.Drawing.Color]::DimGray
    [void]$inputPanel.Controls.Add($hintLabel)

    $resultView = New-CommandeCompareResultBox -HeaderText 'Export' -Compact
    [void]$tabPage.Controls.Add($resultView.ColumnPanel)
    [void]$tabPage.Controls.Add($inputPanel)

    Set-CommandeCompareResultText -ResultBox $resultView.ResultBox -Text 'Choisissez un type d''export puis cliquez sur Exporter.'

    return [PSCustomObject]@{
        TabPage        = $tabPage
        ResumeRadio    = $resumeRadio
        ResumeVanRadio = $resumeVanRadio
        ExportButton   = $exportButton
        HintLabel      = $hintLabel
        ResultHeader   = $resultView.Header
        ResultBox      = $resultView.ResultBox
    }
}

function New-CommandeCompareTabPage {
    $tabPage = New-Object System.Windows.Forms.TabPage
    $tabPage.Text = 'Comparer commandes'
    $tabPage.Padding = New-Object System.Windows.Forms.Padding(8, 4, 8, 4)

    $inputPanel = New-Object System.Windows.Forms.Panel
    $inputPanel.Dock = 'Top'
    $inputPanel.Height = 82

    $compareLabelLeft = 4
    $compareLabelWidth = 86
    $compareFieldWidth = 211
    $compareFieldGap = 10
    $compareLeftControlLeft = $compareLabelLeft + $compareLabelWidth + 2
    $compareRightLabelLeft = $compareLeftControlLeft + $compareFieldWidth + $compareFieldGap
    $compareRightControlLeft = $compareRightLabelLeft + $compareLabelWidth + 2
    $compareButtonLeft = $compareRightControlLeft + $compareFieldWidth + $compareFieldGap

    $compareLeftBox = Add-LabeledControl -Parent $inputPanel -LabelText 'Commande 1 :' -Top 2 -LabelLeft $compareLabelLeft -LabelWidth $compareLabelWidth -ControlLeft $compareLeftControlLeft -BuildControl {
        $textBox = New-Object System.Windows.Forms.TextBox
        $textBox.Width = $compareFieldWidth
        $textBox
    }

    $compareRightBox = Add-LabeledControl -Parent $inputPanel -LabelText 'Commande 2 :' -Top 2 -LabelLeft $compareRightLabelLeft -LabelWidth $compareLabelWidth -ControlLeft $compareRightControlLeft -BuildControl {
        $textBox = New-Object System.Windows.Forms.TextBox
        $textBox.Width = $compareFieldWidth
        $textBox
    }

    $compareLeftBox.Text = [string]$script:CommandeDefaults.CompareCommande1
    $compareRightBox.Text = [string]$script:CommandeDefaults.CompareCommande2

    $compareButton = New-Object System.Windows.Forms.Button
    $compareButton.Text = 'Comparer'
    $compareButton.Location = New-Object System.Drawing.Point(634, 2)
    $compareButton.Size = New-Object System.Drawing.Size(100, 27)
    [void]$inputPanel.Controls.Add($compareButton)

    $modeLabel = New-Object System.Windows.Forms.Label
    $modeLabel.Text = 'Facteur :'
    $modeLabel.AutoSize = $true
    $modeLabel.Location = New-Object System.Drawing.Point($compareLabelLeft, 34)
    [void]$inputPanel.Controls.Add($modeLabel)

    $optCtRadio = New-Object System.Windows.Forms.RadioButton
    $optCtRadio.Text = 'OPT-CT'
    $optCtRadio.AutoSize = $true
    $optCtRadio.Checked = $true
    $optCtRadio.Location = New-Object System.Drawing.Point($compareLeftControlLeft, 32)
    [void]$inputPanel.Controls.Add($optCtRadio)

    $flfRadio = New-Object System.Windows.Forms.RadioButton
    $flfRadio.Text = 'FLF'
    $flfRadio.AutoSize = $true
    $flfRadio.Checked = $false
    $flfRadio.Location = New-Object System.Drawing.Point(($compareLeftControlLeft + 90), 32)
    [void]$inputPanel.Controls.Add($flfRadio)

    $compareHintLabel = New-Object System.Windows.Forms.Label
    $compareHintLabel.Text = 'OPT-CT : facteur = commentaires + CT + OPT. FLF : facteur = FLF en plus/moins + quantit' + [char]233 + 's diff' + [char]233 + 'rentes. Chaque colonne liste les ' + [char]233 + 'carts propres ' + [char]224 + ' la commande.'
    $compareHintLabel.AutoSize = $false
    $compareHintLabel.Width = 752
    $compareHintLabel.Height = 28
    $compareHintLabel.Location = New-Object System.Drawing.Point(4, 52)
    $compareHintLabel.ForeColor = [System.Drawing.Color]::DimGray
    [void]$inputPanel.Controls.Add($compareHintLabel)

    $compareSplit = New-Object System.Windows.Forms.SplitContainer
    $compareSplit.Dock = 'Fill'
    $compareSplit.Orientation = 'Vertical'
    $compareSplit.Panel1MinSize = 120
    $compareSplit.Panel2MinSize = 120
    $compareSplit.Panel1.Padding = New-Object System.Windows.Forms.Padding(4, 0, 2, 0)
    $compareSplit.Panel2.Padding = New-Object System.Windows.Forms.Padding(2, 0, 4, 0)

    # Fill d'abord, Top ensuite : le split occupe l'espace restant sans chevauchement.
    [void]$tabPage.Controls.Add($compareSplit)
    [void]$tabPage.Controls.Add($inputPanel)

    $compareSplit.Tag = $false
    $compareSplit.Add_Resize({
        if ($this.Tag -eq $true -or $this.Width -le 0) {
            return
        }

        $half = [int](($this.Width - $this.SplitterWidth) / 2)
        if ($half -ge $this.Panel1MinSize -and $half -le ($this.Width - $this.Panel2MinSize - $this.SplitterWidth)) {
            $this.SplitterDistance = $half
            $this.Tag = $true
        }
    })

    $compareLeftView = New-CommandeCompareResultBox -HeaderText 'Commande 1' -Compact
    [void]$compareSplit.Panel1.Controls.Add($compareLeftView.ColumnPanel)

    $compareRightView = New-CommandeCompareResultBox -HeaderText 'Commande 2' -Compact
    [void]$compareSplit.Panel2.Controls.Add($compareRightView.ColumnPanel)

    return [PSCustomObject]@{
        TabPage         = $tabPage
        LeftBox         = $compareLeftBox
        RightBox        = $compareRightBox
        CompareButton   = $compareButton
        HintLabel       = $compareHintLabel
        OptCtRadio      = $optCtRadio
        FlfRadio        = $flfRadio
        LeftHeader      = $compareLeftView.Header
        RightHeader     = $compareRightView.Header
        LeftResult      = $compareLeftView.ResultBox
        RightResult     = $compareRightView.ResultBox
    }
}

if (-not (Test-CommandeGuiStillOpen)) {
    return
}

$iconPath = Get-CommandeAppIconPath
if ($null -eq $form.Icon -and (Test-Path -LiteralPath $iconPath -PathType Leaf)) {
    $form.Icon = New-Object System.Drawing.Icon($iconPath)
}

$script:CurrentDatabase = $null
$script:DatabaseZipPath = $null
$script:ReportRegularFont = $null
$script:ReportBoldFont = $null
$script:ReportLinkFont = $null

$topPanel = New-Object System.Windows.Forms.Panel
$topPanel.Dock = 'Top'
$topPanel.Height = 240
$topPanel.Padding = New-Object System.Windows.Forms.Padding(0, 0, 0, 8)

$bottomTabControl = New-Object System.Windows.Forms.TabControl
$bottomTabControl.Dock = 'Fill'

[void]$form.Controls.Add($bottomTabControl)
[void]$form.Controls.Add($topPanel)
Update-CommandeGuiLoading ('Pr' + [char]233 + "paration de l'interface...")

$detailTab = New-CommandeDetailTabPage
$compareTab = New-CommandeCompareTabPage
$similarityTab = New-CommandeSimilarityTabPage
$composantSearchTab = New-CommandeComposantSearchTabPage
$exportTab = New-CommandeExportTabPage
[void]$bottomTabControl.TabPages.Add($detailTab.TabPage)
[void]$bottomTabControl.TabPages.Add($compareTab.TabPage)
[void]$bottomTabControl.TabPages.Add($similarityTab.TabPage)
[void]$bottomTabControl.TabPages.Add($composantSearchTab.TabPage)
[void]$bottomTabControl.TabPages.Add($exportTab.TabPage)

# Placeholder controls retirés (génération déplacée vers _ROBOTS\drainer)
$folderBox = New-Object System.Windows.Forms.TextBox
$folderBox.Visible = $false
$folderLargeBox = New-Object System.Windows.Forms.TextBox
$folderLargeBox.Visible = $false
$methodeBox = New-Object System.Windows.Forms.TextBox
$methodeBox.Visible = $false
$browseFolderButton = New-Object System.Windows.Forms.Button
$browseFolderButton.Visible = $false
$browseFolderLargeButton = New-Object System.Windows.Forms.Button
$browseFolderLargeButton.Visible = $false
$browseMethodeButton = New-Object System.Windows.Forms.Button
$browseMethodeButton.Visible = $false
$regenerateButton = New-Object System.Windows.Forms.Button
$regenerateButton.Visible = $false

$searchRowPanel = New-Object System.Windows.Forms.Panel
$searchRowPanel.Dock = 'Top'
$searchRowPanel.Height = 44
$searchBox = Add-LabeledControl -Parent $searchRowPanel -LabelText 'Recherche :' -Top 8 -BuildControl {
    $textBox = New-Object System.Windows.Forms.TextBox
    $textBox.Width = 380
    $textBox.Text = [string]$script:CommandeDefaults.SearchQuery
    $textBox
}

$searchButton = New-Object System.Windows.Forms.Button
$searchButton.Text = 'Rechercher commande'
$searchButton.Location = New-Object System.Drawing.Point(560, 8)
$searchButton.Size = New-Object System.Drawing.Size(160, 27)
[void]$searchRowPanel.Controls.Add($searchButton)

$logoBox = New-Object System.Windows.Forms.PictureBox
$logoBox.Size = New-Object System.Drawing.Size(30, 30)
$logoBox.Location = New-Object System.Drawing.Point(750, 6)
$logoBox.SizeMode = [System.Windows.Forms.PictureBoxSizeMode]::Zoom
$logoBox.Cursor = [System.Windows.Forms.Cursors]::Help
$logoBox.BackColor = $searchRowPanel.BackColor
$logoPath = Get-CommandeAppLogoPath
if (Test-Path -LiteralPath $logoPath -PathType Leaf) {
    $loadedLogo = [System.Drawing.Image]::FromFile($logoPath)
    $logoBox.Image = New-Object System.Drawing.Bitmap($loadedLogo)
    $loadedLogo.Dispose()
}
[void]$searchRowPanel.Controls.Add($logoBox)
$logoBox.BringToFront()

$script:AppToolTip = New-Object System.Windows.Forms.ToolTip
$script:AppToolTip.AutoPopDelay = 8000
$script:AppToolTip.InitialDelay = 200
$script:AppToolTip.SetToolTip($logoBox, 'Réalisé par Franck Ginhoux')

$outputSplit = New-Object System.Windows.Forms.SplitContainer
$outputSplit.Dock = 'Fill'
$outputSplit.Orientation = 'Vertical'
$outputSplit.Panel1MinSize = 120
$outputSplit.Panel2MinSize = 120
$outputSplit.SplitterDistance = 382
$outputSplit.Padding = New-Object System.Windows.Forms.Padding(8, 4, 8, 0)
$outputSplit.Tag = $false
$outputSplit.Add_Resize({
    if ($this.Tag -eq $true -or $this.Width -le 0) {
        return
    }

    $half = [int](($this.Width - $this.SplitterWidth) / 2)
    if ($half -ge $this.Panel1MinSize -and $half -le ($this.Width - $this.Panel2MinSize - $this.SplitterWidth)) {
        $this.SplitterDistance = $half
        $this.Tag = $true
    }
})

$resultLabel = New-Object System.Windows.Forms.Label
$resultLabel.Text = 'Résultat :'
$resultLabel.Dock = 'Top'
$resultLabel.Height = 20
$resultLabel.Padding = New-Object System.Windows.Forms.Padding(8, 0, 0, 0)

$resultBox = New-Object System.Windows.Forms.RichTextBox
$resultBox.ReadOnly = $true
$resultBox.Multiline = $true
$resultBox.DetectUrls = $true
$resultBox.HideSelection = $true
$resultBox.ScrollBars = 'Vertical'
$resultBox.Dock = 'Fill'
$resultBox.Font = New-Object System.Drawing.Font('Segoe UI', 9)
$resultBox.Add_LinkClicked({
    Open-CommandeHyperlink -LinkText $_.LinkText
})
Register-CommandeReportLinkHandlers -ResultBox $resultBox
[void]$outputSplit.Panel1.Controls.Add($resultBox)
[void]$outputSplit.Panel1.Controls.Add($resultLabel)

$logLabel = New-Object System.Windows.Forms.Label
$logLabel.Text = 'Journal :'
$logLabel.Dock = 'Top'
$logLabel.Height = 20
$logLabel.Padding = New-Object System.Windows.Forms.Padding(8, 0, 0, 0)

$logBox = New-Object System.Windows.Forms.RichTextBox
$logBox.ReadOnly = $true
$logBox.Dock = 'Fill'
$logBox.BackColor = [System.Drawing.Color]::White
$logBox.Font = New-Object System.Drawing.Font('Segoe UI', 9)
[void]$outputSplit.Panel2.Controls.Add($logBox)
[void]$outputSplit.Panel2.Controls.Add($logLabel)

[void]$topPanel.Controls.Add($outputSplit)
[void]$topPanel.Controls.Add($searchRowPanel)

function Set-GuiBusyState {
    param([bool]$IsBusy)

    $form.Cursor = if ($IsBusy) { [System.Windows.Forms.Cursors]::WaitCursor } else { [System.Windows.Forms.Cursors]::Default }
    $searchButton.Enabled = -not $IsBusy
    $searchBox.Enabled = -not $IsBusy
    $compareTab.CompareButton.Enabled = -not $IsBusy
    $compareTab.LeftBox.Enabled = -not $IsBusy
    $compareTab.RightBox.Enabled = -not $IsBusy
    $similarityTab.CommandeBox.Enabled = -not $IsBusy
    $similarityTab.CountBox.Enabled = -not $IsBusy
    $similarityTab.SearchButton.Enabled = -not $IsBusy
    $similarityTab.SameModeleBox.Enabled = -not $IsBusy
    $similarityTab.SmallerVanBox.Enabled = -not $IsBusy
    $similarityTab.TraiteMethodesBox.Enabled = -not $IsBusy
    $composantSearchTab.FlfBox.Enabled = -not $IsBusy
    $composantSearchTab.FtBox.Enabled = -not $IsBusy
    $composantSearchTab.SearchButton.Enabled = -not $IsBusy
    $exportTab.ResumeRadio.Enabled = -not $IsBusy
    $exportTab.ResumeVanRadio.Enabled = -not $IsBusy
    $exportTab.ExportButton.Enabled = -not $IsBusy
    $bottomTabControl.Enabled = -not $IsBusy
    [System.Windows.Forms.Application]::DoEvents()
}

function Write-DatabaseMessages {
    param([object]$Database)

    foreach ($message in @($Database.Messages)) {
        Write-LogEntry -LogBox $logBox -Text $message -Color (Get-LogColorForMessage -Text $message)
    }
}

function Get-GuiZipPath {
    $zipPath = ''
    if ($null -ne $script:CommandeDefaults -and $null -ne $script:CommandeDefaults.PSObject.Properties['ZipPath']) {
        $zipPath = ([string]$script:CommandeDefaults.ZipPath).Trim()
    }
    if (-not [string]::IsNullOrWhiteSpace($zipPath)) {
        return $zipPath
    }

    return Get-DefaultCommandeDataZipPath
}

function Load-DatabaseForCurrentFolder {
    $zipPath = Get-GuiZipPath
    if ([string]::IsNullOrWhiteSpace($zipPath)) {
        Write-LogEntry -LogBox $logBox -Text 'Chemin de la base absent dans _CONFIG.' -Color ([System.Drawing.Color]::DarkOrange)
        $script:CurrentDatabase = $null
        return
    }

    $script:DatabaseZipPath = $zipPath
    $script:CurrentDatabase = Get-CommandeDatabaseForRoot -ZipPath $zipPath
    Write-DatabaseMessages -Database $script:CurrentDatabase
}

function Invoke-GuiRegeneration {
    [System.Windows.Forms.MessageBox]::Show(
        "La génération de la base a été déplacée vers le robot Drainer.`n`nLancez : Nono_bleu\_ROBOTS\drainer\Launch-Gui.bat",
        'Information',
        'OK',
        'Information') | Out-Null
}

function Invoke-GuiSearch {
    if ($null -eq $script:CurrentDatabase -or $script:CurrentDatabase.CommandeCount -eq 0) {
        [System.Windows.Forms.MessageBox]::Show('Aucune base en mémoire. Régénérez la base ou vérifiez le dossier.', 'Information', 'OK', 'Information') | Out-Null
        return
    }

    $query = Normalize-CommandeSearchQuery -Query $searchBox.Text
    $searchBox.Text = $query
    if ([string]::IsNullOrWhiteSpace($query)) {
        [System.Windows.Forms.MessageBox]::Show('Saisissez un numéro de commande, un VP, un VAN ou un RMV.', 'Information', 'OK', 'Information') | Out-Null
        return
    }

    $results = @((Find-Commandes -Database $script:CurrentDatabase -Query $query))
    if ($results.Count -eq 0) {
        Set-CommandeCompareResultText -ResultBox $resultBox -Text "Aucune commande trouvée pour : $query"
        Set-CommandeDetailView -DetailTab $detailTab -HeaderText 'Aucune commande trouvée' -DetailText "Aucune commande trouvée pour : $query"
        $bottomTabControl.SelectedTab = $detailTab.TabPage
        return
    }

    $commande = $results[0]
    if ($results.Count -gt 1) {
        Set-CommandeCompareResultText -ResultBox $resultBox -Text "Plusieurs commandes trouvées ($($results.Count)). Affichage de la première.`r`n`r`n$(Format-CommandeSearchSummary -Commande $commande)"
    }
    else {
        Set-CommandeCompareResultText -ResultBox $resultBox -Text (Format-CommandeSearchSummary -Commande $commande)
    }

    $detailModele = Get-CommandeTextProperty -Commande $commande -Name 'Modele'
    $detailVans = @(ConvertTo-CommandeStringList -Value $commande.VANs)
    $detailFirstVan = if ($detailVans.Count -gt 0) { [string]$detailVans[0] } else { '' }
    $detailHeader = "Commande : $($commande.NumeroCommande) / $($commande.PartNbr)"
    if (-not [string]::IsNullOrWhiteSpace($detailFirstVan)) {
        $detailHeader = "$detailHeader / $detailFirstVan"
    }
    if (-not [string]::IsNullOrWhiteSpace($detailModele)) {
        $detailHeader = "$detailHeader / $detailModele"
    }
    if ($results.Count -gt 1) {
        $detailHeader = "$detailHeader ($($results.Count) trouv" + [char]233 + "es, 1re affich" + [char]233 + "e)"
    }

    Set-CommandeDetailView -DetailTab $detailTab -HeaderText $detailHeader -DetailText (Format-CommandeDetailText -Commande $commande)
    $compareTab.LeftBox.Text = $commande.NumeroCommande
    $similarityTab.CommandeBox.Text = $commande.NumeroCommande
    $bottomTabControl.SelectedTab = $detailTab.TabPage
}

function Invoke-GuiSimilaritySearch {
    if ($null -eq $script:CurrentDatabase -or $script:CurrentDatabase.CommandeCount -eq 0) {
        [System.Windows.Forms.MessageBox]::Show('Aucune base en mémoire. Régénérez la base ou vérifiez le dossier.', 'Information', 'OK', 'Information') | Out-Null
        return
    }

    $query = Normalize-CommandeSearchQuery -Query $similarityTab.CommandeBox.Text
    $similarityTab.CommandeBox.Text = $query
    if ([string]::IsNullOrWhiteSpace($query)) {
        [System.Windows.Forms.MessageBox]::Show('Saisissez un numéro de commande, un VP, un VAN ou un RMV.', 'Information', 'OK', 'Information') | Out-Null
        return
    }

    $commande = Find-CommandeSingle -Database $script:CurrentDatabase -Query $query
    if ($null -eq $commande) {
        [System.Windows.Forms.MessageBox]::Show("Aucune commande trouvée pour : $query", 'Information', 'OK', 'Information') | Out-Null
        return
    }

    $maxResults = [int]$similarityTab.CountBox.Value
    $sameModele = [bool]$similarityTab.SameModeleBox.Checked
    $smallerVan = [bool]$similarityTab.SmallerVanBox.Checked
    $traiteMethodes = [bool]$similarityTab.TraiteMethodesBox.Checked
    $similarityMode = if ($similarityTab.FlfRadio.Checked) { 'FLF' } else { 'OPT-CT' }
    if ($sameModele -and [string]::IsNullOrWhiteSpace((Get-CommandeTextProperty -Commande $commande -Name 'Modele'))) {
        [System.Windows.Forms.MessageBox]::Show("La commande $($commande.NumeroCommande) n'a pas de modèle. Décochez « Même modèle » ou régénérez la base.", 'Information', 'OK', 'Information') | Out-Null
        return
    }
    if ($smallerVan -and [string]::IsNullOrWhiteSpace((Get-CommandeFirstVan -Commande $commande))) {
        [System.Windows.Forms.MessageBox]::Show("La commande $($commande.NumeroCommande) n'a pas de VAN. Décochez « N° VAN plus petit ».", 'Information', 'OK', 'Information') | Out-Null
        return
    }

    try {
        Set-GuiBusyState -IsBusy $true
        $results = @(Find-CommandesBySimilarity -Database $script:CurrentDatabase -Commande $commande -MaxResults $maxResults -SameModele:$sameModele -SmallerVan:$smallerVan -TraiteMethodes:$traiteMethodes -Mode $similarityMode)
        $results = @($results | Where-Object { -not (Test-CommandeSameNumero -Left $commande -Right $_.Commande) })
        $best = if ($results.Count -gt 0) { $results[0] } else { $null }
        $scopeParts = New-Object System.Collections.Generic.List[string]
        if ($sameModele) { [void]$scopeParts.Add('même modèle') }
        if ($smallerVan) { [void]$scopeParts.Add('VAN plus petit') }
        if ($traiteMethodes) { [void]$scopeParts.Add('traité méthodes') }
        $scope = if ($scopeParts.Count -gt 0) { ', ' + ($scopeParts -join ', ') } else { '' }
        $header = "Similitudes pour $($commande.NumeroCommande) ($($results.Count) résultat$(if ($results.Count -gt 1) { 's' } else { '' })$scope, $similarityMode)"
        $similarityTab.ResultHeader.Text = $header
        Set-CommandeCompareResultText -ResultBox $similarityTab.ResultBox -Text (Format-CommandeSimilarityResultText -Commande $commande -Results $results -SameModele:$sameModele -SmallerVan:$smallerVan -TraiteMethodes:$traiteMethodes -Mode $similarityMode)
        $bottomTabControl.SelectedTab = $similarityTab.TabPage

        if ($null -ne $best) {
            Write-LogEntry -LogBox $logBox -Text "Similitudes $($commande.NumeroCommande)$scope : plus proche $($best.Commande.NumeroCommande) (facteur $($best.Score.Total))." -Color ([System.Drawing.Color]::DarkBlue)
        }
        else {
            $emptyParts = New-Object System.Collections.Generic.List[string]
            if ($sameModele) { [void]$emptyParts.Add('du même modèle') }
            if ($smallerVan) { [void]$emptyParts.Add('avec un N° VAN plus petit') }
            if ($traiteMethodes) { [void]$emptyParts.Add('avec Traité = OUI') }
            $emptyMessage = if ($emptyParts.Count -gt 0) {
                "Similitudes $($commande.NumeroCommande) : aucune autre commande $($emptyParts -join ' et ')."
            }
            else {
                "Similitudes $($commande.NumeroCommande) : aucune autre commande."
            }
            Write-LogEntry -LogBox $logBox -Text $emptyMessage -Color ([System.Drawing.Color]::DarkOrange)
        }
    }
    catch {
        Write-LogEntry -LogBox $logBox -Text $_.Exception.Message -Color ([System.Drawing.Color]::Red)
        [System.Windows.Forms.MessageBox]::Show($_.Exception.Message, 'Erreur', 'OK', 'Error') | Out-Null
    }
    finally {
        Set-GuiBusyState -IsBusy $false
    }
}

function Invoke-GuiComposantSearch {
    if ($null -eq $script:CurrentDatabase -or $script:CurrentDatabase.CommandeCount -eq 0) {
        [System.Windows.Forms.MessageBox]::Show('Aucune base en mémoire. Régénérez la base ou vérifiez le dossier.', 'Information', 'OK', 'Information') | Out-Null
        return
    }

    $flfQuery = $composantSearchTab.FlfBox.Text.Trim()
    $ftQuery = $composantSearchTab.FtBox.Text.Trim()

    if ([string]::IsNullOrWhiteSpace($flfQuery) -and [string]::IsNullOrWhiteSpace($ftQuery)) {
        [System.Windows.Forms.MessageBox]::Show('Saisissez au moins une FLF et/ou une FT.', 'Information', 'OK', 'Information') | Out-Null
        return
    }

    $results = @(Find-CommandesByComposantCriteria -Database $script:CurrentDatabase -Flf $flfQuery -Ft $ftQuery)

    $composantSearchTab.ResultHeader.Text = "Résultats ($($results.Count) commande$(if ($results.Count -gt 1) { 's' } else { '' }))"
    Set-CommandeCompareResultText -ResultBox $composantSearchTab.ResultBox -Text (Format-CommandeComposantSearchResultText -Results $results -Flf $flfQuery -Ft $ftQuery -Database $script:CurrentDatabase)
    $bottomTabControl.SelectedTab = $composantSearchTab.TabPage
}

function Invoke-GuiExport {
    if ($null -eq $script:CurrentDatabase -or $script:CurrentDatabase.CommandeCount -eq 0) {
        [System.Windows.Forms.MessageBox]::Show('Aucune base en mémoire. Régénérez la base ou vérifiez le dossier.', 'Information', 'OK', 'Information') | Out-Null
        return
    }

    $mode = if ($exportTab.ResumeVanRadio.Checked) { 'ResumeVan' } else { 'Resume' }
    $defaultName = if ($mode -eq 'ResumeVan') { 'commandes-resume-van.csv' } else { 'commandes-resume.csv' }

    $saveDialog = New-Object System.Windows.Forms.SaveFileDialog
    $saveDialog.Title = 'Exporter les données'
    $saveDialog.Filter = 'Fichier CSV (*.csv)|*.csv|Tous les fichiers (*.*)|*.*'
    $saveDialog.AddExtension = $true
    $saveDialog.DefaultExt = 'csv'
    $saveDialog.FileName = $defaultName
    $saveDialog.OverwritePrompt = $true

    $initialDirectory = Get-CommandeExportsDirectory
    if (-not [string]::IsNullOrWhiteSpace($initialDirectory) -and (Test-Path -LiteralPath $initialDirectory -PathType Container)) {
        $saveDialog.InitialDirectory = $initialDirectory
    }

    if ($saveDialog.ShowDialog() -ne [System.Windows.Forms.DialogResult]::OK) {
        return
    }

    try {
        Set-GuiBusyState -IsBusy $true
        $export = Export-CommandeDatabaseCsv -Database $script:CurrentDatabase -Path $saveDialog.FileName -Mode $mode
        $label = if ($mode -eq 'ResumeVan') { 'résumé + VAN' } else { 'résumé' }
        $exportTab.ResultHeader.Text = "Export $label ($($export.RowCount) ligne$(if ($export.RowCount -gt 1) { 's' } else { '' }))"
        $previewLines = @($export.Csv -split '\r?\n' | Select-Object -First 21)
        $preview = "Fichier : $($export.Path)`r`nLignes : $($export.RowCount)`r`n`r`n$($previewLines -join [Environment]::NewLine)"
        Set-CommandeCompareResultText -ResultBox $exportTab.ResultBox -Text $preview
        $bottomTabControl.SelectedTab = $exportTab.TabPage
        Write-LogEntry -LogBox $logBox -Text "Export $label : $($export.RowCount) ligne(s) -> $($export.Path)" -Color ([System.Drawing.Color]::DarkBlue)
    }
    catch {
        Write-LogEntry -LogBox $logBox -Text $_.Exception.Message -Color ([System.Drawing.Color]::Red)
        [System.Windows.Forms.MessageBox]::Show($_.Exception.Message, 'Erreur', 'OK', 'Error') | Out-Null
    }
    finally {
        Set-GuiBusyState -IsBusy $false
    }
}

function Invoke-GuiCompare {
    if ($null -eq $script:CurrentDatabase -or $script:CurrentDatabase.CommandeCount -eq 0) {
        [System.Windows.Forms.MessageBox]::Show('Aucune base en mémoire. Régénérez la base ou vérifiez le dossier.', 'Information', 'OK', 'Information') | Out-Null
        return
    }

    $leftQuery = Normalize-CommandeSearchQuery -Query $compareTab.LeftBox.Text
    $rightQuery = Normalize-CommandeSearchQuery -Query $compareTab.RightBox.Text
    $compareTab.LeftBox.Text = $leftQuery
    $compareTab.RightBox.Text = $rightQuery

    if ([string]::IsNullOrWhiteSpace($leftQuery) -or [string]::IsNullOrWhiteSpace($rightQuery)) {
        [System.Windows.Forms.MessageBox]::Show('Saisissez une référence pour chaque commande.', 'Information', 'OK', 'Information') | Out-Null
        return
    }

    $commandeLeft = Find-CommandeSingle -Database $script:CurrentDatabase -Query $leftQuery
    if ($null -eq $commandeLeft) {
        [System.Windows.Forms.MessageBox]::Show("Aucune commande trouvée pour la commande 1 : $leftQuery", 'Information', 'OK', 'Information') | Out-Null
        return
    }

    $commandeRight = Find-CommandeSingle -Database $script:CurrentDatabase -Query $rightQuery
    if ($null -eq $commandeRight) {
        [System.Windows.Forms.MessageBox]::Show("Aucune commande trouvée pour la commande 2 : $rightQuery", 'Information', 'OK', 'Information') | Out-Null
        return
    }

    $compareMode = if ($compareTab.FlfRadio.Checked) { 'FLF' } else { 'OPT-CT' }
    $comparison = Compare-Commandes -CommandeLeft $commandeLeft -CommandeRight $commandeRight
    $score = Get-CommandeSimilarityScore -Comparison $comparison -Mode $compareMode

    $compareTab.LeftHeader.Text = "Commande 1 : $($commandeLeft.NumeroCommande) / $($commandeLeft.PartNbr)"
    $compareTab.RightHeader.Text = "Commande 2 : $($commandeRight.NumeroCommande) / $($commandeRight.PartNbr)"

    Set-CommandeCompareResultText -ResultBox $compareTab.LeftResult -Text (Format-CommandeComparisonColumnText `
        -Header $comparison.LeftHeader `
        -CommentairesDiff $comparison.Commentaires `
        -CtsDiff $comparison.CTs `
        -OptsDiff $comparison.OPTs `
        -FlfsDiff $comparison.FLFs `
        -Side 'Left' `
        -SideCommandeNumero $commandeLeft.NumeroCommande `
        -IncludeCommandHeader $false `
        -Score $score `
        -Mode $compareMode)

    Set-CommandeCompareResultText -ResultBox $compareTab.RightResult -Text (Format-CommandeComparisonColumnText `
        -Header $comparison.RightHeader `
        -CommentairesDiff $comparison.Commentaires `
        -CtsDiff $comparison.CTs `
        -OptsDiff $comparison.OPTs `
        -FlfsDiff $comparison.FLFs `
        -Side 'Right' `
        -SideCommandeNumero $commandeRight.NumeroCommande `
        -IncludeCommandHeader $false `
        -Score $score `
        -Mode $compareMode)

    Write-CommandeCompareSummaryToLog -LogBox $logBox -Comparison $comparison -LeftNumero $commandeLeft.NumeroCommande -RightNumero $commandeRight.NumeroCommande

    Schedule-CommandeCompareViewReset -ResultBoxes @($compareTab.LeftResult, $compareTab.RightResult)
}

$searchButton.Add_Click({ Invoke-GuiSearch })
$compareTab.CompareButton.Add_Click({ Invoke-GuiCompare })
$similarityTab.SearchButton.Add_Click({ Invoke-GuiSimilaritySearch })
$composantSearchTab.SearchButton.Add_Click({ Invoke-GuiComposantSearch })
$exportTab.ExportButton.Add_Click({ Invoke-GuiExport })

$searchBox.Add_KeyDown({
    if ($_.KeyCode -eq 'Enter') {
        Invoke-GuiSearch
    }
})

$compareTab.LeftBox.Add_KeyDown({
    if ($_.KeyCode -eq 'Enter') {
        Invoke-GuiCompare
    }
})

$compareTab.RightBox.Add_KeyDown({
    if ($_.KeyCode -eq 'Enter') {
        Invoke-GuiCompare
    }
})

$similarityTab.CommandeBox.Add_KeyDown({
    if ($_.KeyCode -eq 'Enter') {
        Invoke-GuiSimilaritySearch
    }
})

$composantSearchTab.FlfBox.Add_KeyDown({
    if ($_.KeyCode -eq 'Enter') {
        Invoke-GuiComposantSearch
    }
})

$composantSearchTab.FtBox.Add_KeyDown({
    if ($_.KeyCode -eq 'Enter') {
        Invoke-GuiComposantSearch
    }
})

Set-CommandeGuiButtonLook -Parent $form
foreach ($actionButton in @($searchButton, $compareTab.CompareButton, $similarityTab.SearchButton, $composantSearchTab.SearchButton, $exportTab.ExportButton)) {
    Set-CommandeActionButtonLook -Button $actionButton
}
Set-CommandeGuiTabLook -TabControl $bottomTabControl

if (-not (Test-CommandeGuiStillOpen)) {
    return
}

try {
    Update-CommandeGuiLoading 'Chargement de la base...'
    Write-LogEntry -LogBox $logBox -Text 'Chargement de la base...' -Color ([System.Drawing.Color]::Gray)
    Load-DatabaseForCurrentFolder
}
catch {
    if (Test-CommandeGuiStillOpen) {
        Write-LogEntry -LogBox $logBox -Text $_.Exception.Message -Color ([System.Drawing.Color]::Red)
        [System.Windows.Forms.MessageBox]::Show($_.Exception.Message, 'suivi-commandes', 'OK', 'Error') | Out-Null
    }
}
finally {
    if (-not $form.IsDisposed -and -not $script:CommandeGuiCancelled) {
        $loadingPanel.Visible = $false
        $form.UseWaitCursor = $false
        $form.Cursor = [System.Windows.Forms.Cursors]::Default
        $script:CommandeGuiReady = $true
    }
}

if (-not $form.IsDisposed -and -not $script:CommandeGuiCancelled) {
    $form.Add_Load({
        $buttonWidth = 100
        $rightMargin = 26
        foreach ($button in @($compareTab.CompareButton, $similarityTab.SearchButton, $composantSearchTab.SearchButton, $exportTab.ExportButton)) {
            $button.Size = New-Object System.Drawing.Size($buttonWidth, 27)
            $button.Left = $button.Parent.ClientSize.Width - $buttonWidth - $rightMargin
            $button.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Right
        }
        foreach ($hint in @($compareTab.HintLabel, $similarityTab.HintLabel, $composantSearchTab.HintLabel, $exportTab.HintLabel)) {
            $hint.Left = 4
            $hint.Width = [Math]::Max(40, $hint.Parent.ClientSize.Width - 8)
            $hint.Anchor = [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Right
        }
        $logoBox.Left = $form.ClientSize.Width - 34
        $logoBox.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Right
    })
    [System.Windows.Forms.Application]::Run($form)
}
