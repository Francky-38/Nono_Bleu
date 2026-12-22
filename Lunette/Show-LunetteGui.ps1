#Requires -Version 5.1
<#
.SYNOPSIS
    Lunette : affiche une paire de lunettes a intervalle regulier, pour rappeler une pause visuelle.
.DESCRIPTION
    Petite fenetre de reglage. A chaque echeance, les lunettes restent a l'ecran jusqu'au clic.
    Apres le clic, un compte a rebours les efface, puis l'intervalle repart.
    Lancee par IHM_NONO, elle se ferme avec elle (-ParentPid).
.PARAMETER ParentPid
    Processus parent (IHM_NONO) : Lunette se ferme quand il a disparu.
#>
param(
    [int]$ParentPid = 0
)

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$script:WindowTitle = 'Lunette'
$script:NonoRoot = Split-Path -Parent $PSScriptRoot
$script:DataDir = Join-Path $script:NonoRoot '_DATA'
$script:StatePath = Join-Path $script:DataDir 'lunette_etat.json'
$script:LogoPath = Join-Path $PSScriptRoot 'lunette-fond-transparent.png'
if (-not (Test-Path -LiteralPath $script:LogoPath -PathType Leaf)) {
    $script:LogoPath = Join-Path $PSScriptRoot 'lunette.png'
}

if (-not ('Nono.LunetteWindow' -as [type])) {
    Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
namespace Nono {
    public static class LunetteWindow {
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

$createdNew = $false
$script:Mutex = New-Object System.Threading.Mutex($true, 'Local\Nono_Lunette', [ref]$createdNew)
if (-not $createdNew) {
    $existing = Get-Process -Name powershell -ErrorAction SilentlyContinue |
        Where-Object { $_.Id -ne $PID -and $_.MainWindowTitle -like ($script:WindowTitle + '*') } |
        Select-Object -First 1
    if ($null -ne $existing) { [Nono.LunetteWindow]::Reveal($existing.MainWindowHandle) }
    return
}

function Get-LunetteDefaultState {
    return [pscustomobject]@{
        FrequenceMinutes = 20
        DureeSecondes    = 20
    }
}

function Read-LunetteState {
    $state = Get-LunetteDefaultState
    if (-not (Test-Path -LiteralPath $script:StatePath -PathType Leaf)) { return $state }
    try {
        $raw = [System.IO.File]::ReadAllText($script:StatePath)
        $json = $raw | ConvertFrom-Json
        $freq = 0
        $duree = 0
        if ($null -ne $json.PSObject.Properties['FrequenceMinutes']) { [void][int]::TryParse([string]$json.FrequenceMinutes, [ref]$freq) }
        if ($null -ne $json.PSObject.Properties['DureeSecondes']) { [void][int]::TryParse([string]$json.DureeSecondes, [ref]$duree) }
        if ($freq -ge 1 -and $freq -le 240) { $state.FrequenceMinutes = $freq }
        if ($duree -ge 1 -and $duree -le 600) { $state.DureeSecondes = $duree }
    }
    catch { }
    return $state
}

function Save-LunetteState {
    param([int]$FrequenceMinutes, [int]$DureeSecondes)
    if (-not (Test-Path -LiteralPath $script:DataDir -PathType Container)) {
        New-Item -ItemType Directory -Path $script:DataDir -Force | Out-Null
    }
    $payload = [ordered]@{
        FrequenceMinutes = $FrequenceMinutes
        DureeSecondes    = $DureeSecondes
    }
    $json = ($payload | ConvertTo-Json -Compress)
    $utf8 = New-Object System.Text.UTF8Encoding $true
    [System.IO.File]::WriteAllText($script:StatePath, $json, $utf8)
}

function Get-LunetteImage {
    $loaded = [System.Drawing.Image]::FromFile($script:LogoPath)
    try {
        $bitmap = New-Object System.Drawing.Bitmap($loaded.Width, $loaded.Height, [System.Drawing.Imaging.PixelFormat]::Format32bppArgb)
        for ($y = 0; $y -lt $loaded.Height; $y++) {
            for ($x = 0; $x -lt $loaded.Width; $x++) {
                $pixel = $loaded.GetPixel($x, $y)
                if ($pixel.A -lt 16) {
                    $bitmap.SetPixel($x, $y, [System.Drawing.Color]::FromArgb(0, 0, 0, 0))
                    continue
                }
                $nearWhite = ($pixel.R -ge 245 -and $pixel.G -ge 245 -and $pixel.B -ge 245)
                $blue = ($pixel.B -gt ($pixel.R + 12) -and $pixel.B -gt ($pixel.G + 4))
                if ($nearWhite -and -not $blue) {
                    $bitmap.SetPixel($x, $y, [System.Drawing.Color]::FromArgb(0, 0, 0, 0))
                }
                else {
                    $bitmap.SetPixel($x, $y, [System.Drawing.Color]::FromArgb(255, $pixel.R, $pixel.G, $pixel.B))
                }
            }
        }
        return $bitmap
    }
    finally {
        $loaded.Dispose()
    }
}

$script:State = Read-LunetteState
$script:Running = $false
$script:NextAt = $null
$script:Overlay = $null
$script:CountdownLeft = 0
$script:GlassesImage = $null

$form = New-Object System.Windows.Forms.Form
$form.Text = $script:WindowTitle
$form.StartPosition = 'CenterScreen'
$form.FormBorderStyle = 'FixedDialog'
$form.MaximizeBox = $false
$form.MinimizeBox = $true
$form.ClientSize = New-Object System.Drawing.Size(340, 248)
$form.BackColor = [System.Drawing.Color]::White
$form.Font = New-Object System.Drawing.Font('Segoe UI', 9)

$freqLabel = New-Object System.Windows.Forms.Label
$freqLabel.Text = 'Fréquence (minutes)'
$freqLabel.Location = New-Object System.Drawing.Point(16, 18)
$freqLabel.AutoSize = $true
[void]$form.Controls.Add($freqLabel)

$freqBox = New-Object System.Windows.Forms.NumericUpDown
$freqBox.Minimum = 1
$freqBox.Maximum = 240
$freqBox.Value = [decimal]$script:State.FrequenceMinutes
$freqBox.Location = New-Object System.Drawing.Point(200, 14)
$freqBox.Size = New-Object System.Drawing.Size(120, 24)
[void]$form.Controls.Add($freqBox)

$dureeLabel = New-Object System.Windows.Forms.Label
$dureeLabel.Text = 'Durée après clic (secondes)'
$dureeLabel.Location = New-Object System.Drawing.Point(16, 54)
$dureeLabel.AutoSize = $true
[void]$form.Controls.Add($dureeLabel)

$dureeBox = New-Object System.Windows.Forms.NumericUpDown
$dureeBox.Minimum = 1
$dureeBox.Maximum = 600
$dureeBox.Value = [decimal]$script:State.DureeSecondes
$dureeBox.Location = New-Object System.Drawing.Point(200, 50)
$dureeBox.Size = New-Object System.Drawing.Size(120, 24)
[void]$form.Controls.Add($dureeBox)

$startButton = New-Object System.Windows.Forms.Button
$startButton.Text = 'Démarrer'
$startButton.Location = New-Object System.Drawing.Point(16, 96)
$startButton.Size = New-Object System.Drawing.Size(100, 30)
$startButton.FlatStyle = 'Flat'
$startButton.BackColor = [System.Drawing.Color]::FromArgb(244, 244, 244)
[void]$form.Controls.Add($startButton)

$stopButton = New-Object System.Windows.Forms.Button
$stopButton.Text = 'Arrêter'
$stopButton.Location = New-Object System.Drawing.Point(124, 96)
$stopButton.Size = New-Object System.Drawing.Size(100, 30)
$stopButton.FlatStyle = 'Flat'
$stopButton.BackColor = [System.Drawing.Color]::FromArgb(244, 244, 244)
$stopButton.Enabled = $false
[void]$form.Controls.Add($stopButton)

$testButton = New-Object System.Windows.Forms.Button
$testButton.Text = 'Tester'
$testButton.Location = New-Object System.Drawing.Point(232, 96)
$testButton.Size = New-Object System.Drawing.Size(88, 30)
$testButton.FlatStyle = 'Flat'
$testButton.BackColor = [System.Drawing.Color]::FromArgb(244, 244, 244)
[void]$form.Controls.Add($testButton)

$statusLabel = New-Object System.Windows.Forms.Label
$statusLabel.Location = New-Object System.Drawing.Point(16, 144)
$statusLabel.Size = New-Object System.Drawing.Size(308, 84)
$statusLabel.Text = 'Arrêté.'
[void]$form.Controls.Add($statusLabel)

function Get-LunetteFrequence {
    return [int]$freqBox.Value
}

function Get-LunetteDuree {
    return [int]$dureeBox.Value
}

function Save-LunetteUiState {
    Save-LunetteState -FrequenceMinutes (Get-LunetteFrequence) -DureeSecondes (Get-LunetteDuree)
}

function Update-LunetteStatus {
    if ($null -ne $script:Overlay -and -not $script:Overlay.IsDisposed -and $script:Overlay.Visible) {
        if ($script:CountdownLeft -gt 0) {
            $statusLabel.Text = ('Lunettes affichées. Disparition dans {0} s.' -f $script:CountdownLeft)
        }
        else {
            $statusLabel.Text = 'Lunettes affichées. Cliquez dessus pour lancer le compte à rebours.'
        }
        return
    }
    if ($script:Running -and $null -ne $script:NextAt) {
        $statusLabel.Text = ('En marche. Prochain affichage à {0}.' -f $script:NextAt.ToString('HH:mm:ss'))
        return
    }
    $statusLabel.Text = 'Arrêté.'
}

function Close-LunetteOverlay {
    $script:CountdownLeft = 0
    if ($null -ne $script:CountdownTimer) { $script:CountdownTimer.Stop() }
    if ($null -ne $script:Overlay) {
        try {
            if (-not $script:Overlay.IsDisposed) { $script:Overlay.Close() }
        }
        catch { }
        $script:Overlay = $null
    }
}

function Start-LunetteCountdown {
    if ($script:CountdownLeft -gt 0) { return }
    $script:CountdownLeft = Get-LunetteDuree
    if ($null -ne $script:CountdownLabel -and -not $script:CountdownLabel.IsDisposed) {
        $script:CountdownLabel.Text = ('{0} s' -f $script:CountdownLeft)
        $script:CountdownLabel.Visible = $true
    }
    $script:CountdownTimer.Start()
    Update-LunetteStatus
}

function Show-LunetteOverlay {
    if ($null -ne $script:Overlay -and -not $script:Overlay.IsDisposed -and $script:Overlay.Visible) {
        $script:Overlay.BringToFront()
        return
    }
    Close-LunetteOverlay
    if ($null -eq $script:GlassesImage) {
        $script:GlassesImage = Get-LunetteImage
    }

    $scale = 3.4
    $imgW = [int][Math]::Round($script:GlassesImage.Width * $scale)
    $imgH = [int][Math]::Round($script:GlassesImage.Height * $scale)

    $overlay = New-Object System.Windows.Forms.Form
    $overlay.FormBorderStyle = 'None'
    $overlay.ShowInTaskbar = $false
    $overlay.TopMost = $true
    $overlay.StartPosition = 'Manual'
    $overlay.BackColor = [System.Drawing.Color]::Magenta
    $overlay.TransparencyKey = [System.Drawing.Color]::Magenta
    $overlay.ClientSize = New-Object System.Drawing.Size(($imgW + 16), ($imgH + 36))

    $picture = New-Object System.Windows.Forms.PictureBox
    $picture.SizeMode = [System.Windows.Forms.PictureBoxSizeMode]::Zoom
    $picture.Image = $script:GlassesImage
    $picture.BackColor = [System.Drawing.Color]::Magenta
    $picture.Location = New-Object System.Drawing.Point(8, 4)
    $picture.Size = New-Object System.Drawing.Size($imgW, $imgH)
    $picture.Cursor = [System.Windows.Forms.Cursors]::Hand
    [void]$overlay.Controls.Add($picture)

    $countLabel = New-Object System.Windows.Forms.Label
    $countLabel.AutoSize = $false
    $countLabel.TextAlign = 'MiddleCenter'
    $countLabel.Font = New-Object System.Drawing.Font('Segoe UI', 11)
    $countLabel.ForeColor = [System.Drawing.Color]::FromArgb(20, 70, 140)
    $countLabel.BackColor = [System.Drawing.Color]::FromArgb(245, 250, 255)
    $countLabel.Location = New-Object System.Drawing.Point(8, ($imgH + 6))
    $countLabel.Size = New-Object System.Drawing.Size($imgW, 24)
    $countLabel.Visible = $false
    [void]$overlay.Controls.Add($countLabel)
    $script:CountdownLabel = $countLabel

    $onClick = {
        Start-LunetteCountdown
    }
    $picture.Add_Click($onClick)
    $overlay.Add_Click($onClick)

    $area = [System.Windows.Forms.Screen]::PrimaryScreen.WorkingArea
    $overlay.Location = New-Object System.Drawing.Point(
        ($area.Left + [int](($area.Width - $overlay.Width) / 2)),
        ($area.Top + [int](($area.Height - $overlay.Height) / 3))
    )

    $script:Overlay = $overlay
    $script:CountdownLeft = 0
    $overlay.Show()
    $overlay.BringToFront()
    Update-LunetteStatus
}

function Start-LunetteSchedule {
    Save-LunetteUiState
    $script:Running = $true
    $script:NextAt = (Get-Date).AddMinutes((Get-LunetteFrequence))
    $startButton.Enabled = $false
    $stopButton.Enabled = $true
    Update-LunetteStatus
}

function Stop-LunetteSchedule {
    $script:Running = $false
    $script:NextAt = $null
    Close-LunetteOverlay
    $startButton.Enabled = $true
    $stopButton.Enabled = $false
    Update-LunetteStatus
}

$script:CountdownLabel = $null
$script:CountdownTimer = New-Object System.Windows.Forms.Timer
$script:CountdownTimer.Interval = 1000
$script:CountdownTimer.Add_Tick({
    if ($script:CountdownLeft -le 0) {
        $script:CountdownTimer.Stop()
        return
    }
    $script:CountdownLeft--
    if ($script:CountdownLeft -le 0) {
        $script:CountdownTimer.Stop()
        Close-LunetteOverlay
        if ($script:Running) {
            $script:NextAt = (Get-Date).AddMinutes((Get-LunetteFrequence))
        }
        Update-LunetteStatus
        return
    }
    if ($null -ne $script:CountdownLabel -and -not $script:CountdownLabel.IsDisposed) {
        $script:CountdownLabel.Text = ('{0} s' -f $script:CountdownLeft)
    }
    Update-LunetteStatus
})

$script:WatchTimer = New-Object System.Windows.Forms.Timer
$script:WatchTimer.Interval = 500
$script:WatchTimer.Add_Tick({
    try {
        if ($ParentPid -gt 0) {
            $alive = $true
            try { [void][System.Diagnostics.Process]::GetProcessById($ParentPid) } catch { $alive = $false }
            if (-not $alive) {
                $form.Close()
                return
            }
        }
        if ($script:Running -and $null -ne $script:NextAt -and (Get-Date) -ge $script:NextAt) {
            $showing = ($null -ne $script:Overlay -and -not $script:Overlay.IsDisposed -and $script:Overlay.Visible)
            if (-not $showing) {
                $script:NextAt = $null
                Show-LunetteOverlay
            }
        }
        elseif ($script:Running) {
            Update-LunetteStatus
        }
    }
    catch { }
})

$startButton.Add_Click({ Start-LunetteSchedule })
$stopButton.Add_Click({ Stop-LunetteSchedule })
$testButton.Add_Click({
    Save-LunetteUiState
    Show-LunetteOverlay
})
$freqBox.Add_ValueChanged({ Save-LunetteUiState })
$dureeBox.Add_ValueChanged({ Save-LunetteUiState })

$form.Add_FormClosing({
    Save-LunetteUiState
    $script:Running = $false
    Close-LunetteOverlay
    $script:WatchTimer.Stop()
    $script:CountdownTimer.Stop()
})

$form.Add_Shown({
    Update-LunetteStatus
    $script:WatchTimer.Start()
})

try {
    [System.Windows.Forms.Application]::Run($form)
}
finally {
    $script:WatchTimer.Dispose()
    $script:CountdownTimer.Dispose()
    if ($null -ne $script:GlassesImage) { $script:GlassesImage.Dispose() }
    $form.Dispose()
    try { $script:Mutex.ReleaseMutex() } catch { }
    $script:Mutex.Dispose()
}
