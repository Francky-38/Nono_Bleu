#Requires -Version 5.1
<#
.SYNOPSIS
    Notes NONO : petite application de prise de notes (liste de points).
.DESCRIPTION
    Une zone de saisie pour ajouter un point, une liste des points enregistrés, et les actions
    Modifier / Supprimer / Monter / Descendre. Chaque changement est enregistré aussitôt dans
    _DATA\notes_nono.json. Lancée par IHM_NONO, elle se ferme avec lui (-ParentPid).
.PARAMETER ParentPid
    Processus parent (IHM_NONO) : Notes se ferme quand il a disparu.
#>
param(
    [int]$ParentPid = 0
)

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$script:WindowTitle = 'Notes NONO'
$script:NonoRoot = Split-Path -Parent $PSScriptRoot
$script:DataDir = Join-Path $script:NonoRoot '_DATA'
$script:DataPath = Join-Path $script:DataDir 'notes_nono.json'
$script:LogoPath = Join-Path $script:NonoRoot 'IHM_NONO\IconNotes.png'

if (-not ('Nono.NotesWindow' -as [type])) {
    Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
namespace Nono {
    public static class NotesWindow {
        [DllImport("user32.dll")] public static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);
        [DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr hWnd);
        public static void Reveal(IntPtr handle) {
            ShowWindow(handle, 9);
            SetForegroundWindow(handle);
        }
    }
}
'@
}

# Une seule instance : si Notes est deja ouverte, on ramene sa fenetre.
$createdNew = $false
$script:Mutex = New-Object System.Threading.Mutex($true, 'Local\Nono_Notes', [ref]$createdNew)
if (-not $createdNew) {
    $existing = Get-Process -Name powershell -ErrorAction SilentlyContinue |
        Where-Object { $_.Id -ne $PID -and $_.MainWindowTitle -like ($script:WindowTitle + '*') } |
        Select-Object -First 1
    if ($null -ne $existing) { [Nono.NotesWindow]::Reveal($existing.MainWindowHandle) }
    return
}

# --- Donnees -------------------------------------------------------------------------------------

$script:Points = New-Object System.Collections.Generic.List[object]
$script:EditIndex = -1

function New-NotesPoint {
    param([string]$Texte, [string]$Date = '')
    if ([string]::IsNullOrEmpty($Date)) { $Date = (Get-Date).ToString('dd/MM/yyyy HH:mm') }
    return [pscustomobject]@{ Date = $Date; Texte = $Texte }
}

function Read-NotesPoints {
    $script:Points.Clear()
    if (-not (Test-Path -LiteralPath $script:DataPath -PathType Leaf)) { return }
    try {
        $json = [System.IO.File]::ReadAllText($script:DataPath) | ConvertFrom-Json
        $prop = $json.PSObject.Properties['Points']
        if ($null -ne $prop -and $null -ne $prop.Value) {
            foreach ($item in $prop.Value) {
                $texte = [string]$item.Texte
                if ([string]::IsNullOrWhiteSpace($texte)) { continue }
                $date = ''
                if ($null -ne $item.PSObject.Properties['Date']) { $date = [string]$item.Date }
                $script:Points.Add((New-NotesPoint -Texte $texte -Date $date))
            }
        }
    }
    catch {
        # Fichier illisible : on le garde de cote pour ne rien perdre, puis on repart d'une liste vide.
        $script:Points.Clear()
        $saved = $script:DataPath + '.illisible-' + (Get-Date).ToString('yyyyMMddHHmmss')
        try { Move-Item -LiteralPath $script:DataPath -Destination $saved -Force } catch { }
        [System.Windows.Forms.MessageBox]::Show(
            ('Le fichier de notes est illisible. Il a été conservé sous :' + [Environment]::NewLine + $saved),
            $script:WindowTitle, 'OK', 'Warning') | Out-Null
    }
}

function Save-NotesPoints {
    try {
        if (-not (Test-Path -LiteralPath $script:DataDir -PathType Container)) {
            [void](New-Item -ItemType Directory -Path $script:DataDir -Force)
        }
        $items = New-Object System.Collections.Generic.List[object]
        foreach ($point in $script:Points) {
            $items.Add([ordered]@{ Date = [string]$point.Date; Texte = [string]$point.Texte })
        }
        $root = [ordered]@{ Points = $items.ToArray() }
        $text = $root | ConvertTo-Json -Depth 4
        $tmp = $script:DataPath + '.tmp'
        [System.IO.File]::WriteAllText($tmp, $text, (New-Object System.Text.UTF8Encoding($true)))
        Move-Item -LiteralPath $tmp -Destination $script:DataPath -Force
        return $true
    }
    catch {
        [System.Windows.Forms.MessageBox]::Show(
            ('Enregistrement impossible :' + [Environment]::NewLine + $_.Exception.Message),
            $script:WindowTitle, 'OK', 'Error') | Out-Null
        return $false
    }
}

# --- Interface -----------------------------------------------------------------------------------

$form = New-Object System.Windows.Forms.Form
$form.Text = $script:WindowTitle
$form.StartPosition = 'CenterScreen'
$form.ClientSize = New-Object System.Drawing.Size(560, 440)
$form.MinimumSize = New-Object System.Drawing.Size(420, 320)
$form.Font = New-Object System.Drawing.Font('Segoe UI', 9.5)
$form.BackColor = [System.Drawing.Color]::White

if (Test-Path -LiteralPath $script:LogoPath -PathType Leaf) {
    try {
        $logoImage = [System.Drawing.Image]::FromFile($script:LogoPath)
        $iconBitmap = New-Object System.Drawing.Bitmap(32, 32, [System.Drawing.Imaging.PixelFormat]::Format32bppArgb)
        $iconGraphics = [System.Drawing.Graphics]::FromImage($iconBitmap)
        $iconGraphics.InterpolationMode = [System.Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic
        $iconGraphics.DrawImage($logoImage, 2, 0, 28, 32)
        $iconGraphics.Dispose()
        $logoImage.Dispose()
        $form.Icon = [System.Drawing.Icon]::FromHandle($iconBitmap.GetHicon())
    }
    catch { }
}

$hintLabel = New-Object System.Windows.Forms.Label
$hintLabel.AutoSize = $true
$hintLabel.Location = New-Object System.Drawing.Point(12, 10)
$hintLabel.ForeColor = [System.Drawing.Color]::FromArgb(70, 70, 90)
$hintLabel.Text = 'Nouveau point :'
$form.Controls.Add($hintLabel)

$addButton = New-Object System.Windows.Forms.Button
$addButton.Text = 'Ajouter'
$addButton.Size = New-Object System.Drawing.Size(100, 28)
$addButton.Location = New-Object System.Drawing.Point(448, 31)
$addButton.Anchor = 'Top, Right'
$addButton.FlatStyle = 'System'
$form.Controls.Add($addButton)

$inputBox = New-Object System.Windows.Forms.TextBox
$inputBox.Location = New-Object System.Drawing.Point(12, 33)
$inputBox.Size = New-Object System.Drawing.Size(426, 26)
$inputBox.Anchor = 'Top, Left, Right'
$form.Controls.Add($inputBox)

$list = New-Object System.Windows.Forms.ListView
$list.Location = New-Object System.Drawing.Point(12, 72)
$list.Size = New-Object System.Drawing.Size(536, 304)
$list.Anchor = 'Top, Bottom, Left, Right'
$list.View = 'Details'
$list.FullRowSelect = $true
$list.MultiSelect = $false
$list.HideSelection = $false
$list.GridLines = $true
$list.HeaderStyle = 'Nonclickable'
[void]$list.Columns.Add('Date', 125)
[void]$list.Columns.Add('Point', 390)
$form.Controls.Add($list)

function New-NotesButton {
    param([string]$Text, [int]$X, [int]$Width)
    $b = New-Object System.Windows.Forms.Button
    $b.Text = $Text
    $b.Size = New-Object System.Drawing.Size($Width, 28)
    $b.Location = New-Object System.Drawing.Point($X, 392)
    $b.Anchor = 'Bottom, Left'
    $b.FlatStyle = 'System'
    $form.Controls.Add($b)
    return $b
}

$editButton = New-NotesButton -Text 'Modifier' -X 12 -Width 90
$deleteButton = New-NotesButton -Text 'Supprimer' -X 108 -Width 90
$upButton = New-NotesButton -Text ('Monter ' + [char]0x25B2) -X 204 -Width 90
$downButton = New-NotesButton -Text ('Descendre ' + [char]0x25BC) -X 300 -Width 100

$countLabel = New-Object System.Windows.Forms.Label
$countLabel.AutoSize = $false
$countLabel.TextAlign = 'MiddleRight'
$countLabel.Size = New-Object System.Drawing.Size(140, 28)
$countLabel.Location = New-Object System.Drawing.Point(408, 392)
$countLabel.Anchor = 'Bottom, Right'
$countLabel.ForeColor = [System.Drawing.Color]::FromArgb(90, 90, 110)
$form.Controls.Add($countLabel)

$toolTip = New-Object System.Windows.Forms.ToolTip

function Update-NotesLayout {
    $width = $list.ClientSize.Width - $list.Columns[0].Width
    if ($width -lt 100) { $width = 100 }
    $list.Columns[1].Width = $width
}

function Update-NotesButtons {
    $hasSelection = ($list.SelectedIndices.Count -gt 0)
    $index = -1
    if ($hasSelection) { $index = $list.SelectedIndices[0] }
    $editing = ($script:EditIndex -ge 0)
    $editButton.Enabled = $hasSelection -and -not $editing
    $deleteButton.Enabled = $hasSelection -and -not $editing
    $upButton.Enabled = $hasSelection -and -not $editing -and $index -gt 0
    $downButton.Enabled = $hasSelection -and -not $editing -and $index -lt ($script:Points.Count - 1)
    $list.Enabled = -not $editing
    $n = $script:Points.Count
    if ($n -eq 0) { $countLabel.Text = 'Aucun point' }
    elseif ($n -eq 1) { $countLabel.Text = '1 point' }
    else { $countLabel.Text = "$n points" }
}

function Update-NotesList {
    param([int]$Select = -1)
    $list.BeginUpdate()
    try {
        $list.Items.Clear()
        foreach ($point in $script:Points) {
            $item = New-Object System.Windows.Forms.ListViewItem([string]$point.Date)
            [void]$item.SubItems.Add([string]$point.Texte)
            [void]$list.Items.Add($item)
        }
        if ($Select -ge 0 -and $Select -lt $list.Items.Count) {
            $list.Items[$Select].Selected = $true
            $list.Items[$Select].Focused = $true
            $list.EnsureVisible($Select)
        }
    }
    finally { $list.EndUpdate() }
    Update-NotesButtons
}

function Set-NotesEditMode {
    param([int]$Index)
    $script:EditIndex = $Index
    if ($Index -ge 0) {
        $hintLabel.Text = 'Modification du point (Entrée : enregistrer, Échap : annuler) :'
        $addButton.Text = 'Enregistrer'
        $inputBox.Text = [string]$script:Points[$Index].Texte
        $inputBox.SelectionStart = $inputBox.TextLength
    }
    else {
        $hintLabel.Text = 'Nouveau point :'
        $addButton.Text = 'Ajouter'
        $inputBox.Text = ''
    }
    Update-NotesButtons
    $inputBox.Focus()
}

function Submit-NotesInput {
    $texte = $inputBox.Text.Trim()
    if ([string]::IsNullOrEmpty($texte)) { $inputBox.Focus(); return }
    if ($script:EditIndex -ge 0) {
        $index = $script:EditIndex
        $script:Points[$index].Texte = $texte
        [void](Save-NotesPoints)
        Set-NotesEditMode -Index -1
        Update-NotesList -Select $index
    }
    else {
        $script:Points.Add((New-NotesPoint -Texte $texte))
        [void](Save-NotesPoints)
        $inputBox.Text = ''
        Update-NotesList -Select ($script:Points.Count - 1)
        $inputBox.Focus()
    }
}

function Move-NotesPoint {
    param([int]$Delta)
    if ($list.SelectedIndices.Count -eq 0) { return }
    $index = $list.SelectedIndices[0]
    $target = $index + $Delta
    if ($target -lt 0 -or $target -ge $script:Points.Count) { return }
    $point = $script:Points[$index]
    $script:Points.RemoveAt($index)
    $script:Points.Insert($target, $point)
    [void](Save-NotesPoints)
    Update-NotesList -Select $target
}

function Remove-NotesPoint {
    if ($list.SelectedIndices.Count -eq 0) { return }
    $index = $list.SelectedIndices[0]
    $answer = [System.Windows.Forms.MessageBox]::Show(
        ('Supprimer ce point ?' + [Environment]::NewLine + [Environment]::NewLine + [string]$script:Points[$index].Texte),
        $script:WindowTitle, 'YesNo', 'Question')
    if ($answer -ne [System.Windows.Forms.DialogResult]::Yes) { return }
    $script:Points.RemoveAt($index)
    [void](Save-NotesPoints)
    $next = [Math]::Min($index, $script:Points.Count - 1)
    Update-NotesList -Select $next
}

function Start-NotesEdit {
    if ($list.SelectedIndices.Count -eq 0) { return }
    Set-NotesEditMode -Index $list.SelectedIndices[0]
}

$addButton.Add_Click({ Submit-NotesInput })
$editButton.Add_Click({ Start-NotesEdit })
$deleteButton.Add_Click({ Remove-NotesPoint })
$upButton.Add_Click({ Move-NotesPoint -Delta -1 })
$downButton.Add_Click({ Move-NotesPoint -Delta 1 })
$list.Add_SelectedIndexChanged({ Update-NotesButtons })
$list.Add_DoubleClick({ Start-NotesEdit })
$list.Add_KeyDown({
    param($sender, $e)
    if ($e.KeyCode -eq [System.Windows.Forms.Keys]::Delete) { $e.Handled = $true; Remove-NotesPoint }
    elseif ($e.KeyCode -eq [System.Windows.Forms.Keys]::Enter) { $e.Handled = $true; Start-NotesEdit }
})
$list.Add_Resize({ Update-NotesLayout })

$inputBox.Add_KeyDown({
    param($sender, $e)
    if ($e.KeyCode -eq [System.Windows.Forms.Keys]::Enter) {
        $e.Handled = $true
        $e.SuppressKeyPress = $true
        Submit-NotesInput
    }
    elseif ($e.KeyCode -eq [System.Windows.Forms.Keys]::Escape -and $script:EditIndex -ge 0) {
        $e.Handled = $true
        $e.SuppressKeyPress = $true
        $index = $script:EditIndex
        Set-NotesEditMode -Index -1
        Update-NotesList -Select $index
    }
})

$toolTip.SetToolTip($list, 'Double-clic ou Entrée : modifier ; Suppr : supprimer')

# Ferme Notes quand IHM_NONO a disparu.
$script:WatchTimer = New-Object System.Windows.Forms.Timer
$script:WatchTimer.Interval = 500
$script:WatchTimer.Add_Tick({
    try {
        if ($ParentPid -gt 0) {
            $alive = $true
            try { [void][System.Diagnostics.Process]::GetProcessById($ParentPid) } catch { $alive = $false }
            if (-not $alive) { $form.Close() }
        }
    }
    catch { }
})

$form.Add_Shown({
    Update-NotesLayout
    $inputBox.Focus()
    $script:WatchTimer.Start()
})
$form.Add_FormClosing({ $script:WatchTimer.Stop() })

Read-NotesPoints
Update-NotesList -Select ($script:Points.Count - 1)
Update-NotesLayout

try {
    [System.Windows.Forms.Application]::Run($form)
}
finally {
    $script:WatchTimer.Dispose()
    $toolTip.Dispose()
    $form.Dispose()
    try { $script:Mutex.ReleaseMutex() } catch { }
    $script:Mutex.Dispose()
}
