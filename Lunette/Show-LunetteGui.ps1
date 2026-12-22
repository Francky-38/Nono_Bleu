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

if (-not ('Nono.LunetteOverlayForm' -as [type])) {
    Add-Type -ReferencedAssemblies @('System.Windows.Forms', 'System.Drawing') -TypeDefinition @'
using System;
using System.Drawing;
using System.Drawing.Imaging;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace Nono {
    public class LunetteOverlayForm : Form {
        public LunetteOverlayForm() {
            FormBorderStyle = FormBorderStyle.None;
            ShowInTaskbar = false;
            TopMost = true;
            StartPosition = FormStartPosition.Manual;
            KeyPreview = true;
        }

        protected override CreateParams CreateParams {
            get {
                CreateParams cp = base.CreateParams;
                cp.ExStyle |= 0x00080000; // WS_EX_LAYERED
                cp.ExStyle |= 0x00000080; // WS_EX_TOOLWINDOW
                return cp;
            }
        }

        public void ApplyBitmap(Bitmap bitmap) {
            if (bitmap == null) { throw new ArgumentNullException("bitmap"); }
            IntPtr screenDc = GetDC(IntPtr.Zero);
            IntPtr memDc = CreateCompatibleDC(screenDc);
            IntPtr dib = IntPtr.Zero;
            IntPtr old = IntPtr.Zero;
            try {
                BITMAPINFOHEADER header = new BITMAPINFOHEADER();
                header.biSize = 40;
                header.biWidth = bitmap.Width;
                header.biHeight = -bitmap.Height;
                header.biPlanes = 1;
                header.biBitCount = 32;
                header.biCompression = 0;
                IntPtr bits;
                dib = CreateDIBSection(screenDc, ref header, 0, out bits, IntPtr.Zero, 0);
                if (dib == IntPtr.Zero || bits == IntPtr.Zero) {
                    throw new InvalidOperationException("CreateDIBSection a echoue.");
                }
                CopyPremultiplied(bitmap, bits);
                old = SelectObject(memDc, dib);
                SIZE size = new SIZE(bitmap.Width, bitmap.Height);
                POINT source = new POINT(0, 0);
                POINT dest = new POINT(Left, Top);
                BLENDFUNCTION blend = new BLENDFUNCTION();
                blend.BlendOp = 0;
                blend.BlendFlags = 0;
                blend.SourceConstantAlpha = 255;
                blend.AlphaFormat = 1;
                UpdateLayeredWindow(Handle, screenDc, ref dest, ref size, memDc, ref source, 0, ref blend, 2);
            }
            finally {
                if (dib != IntPtr.Zero) {
                    SelectObject(memDc, old);
                    DeleteObject(dib);
                }
                DeleteDC(memDc);
                ReleaseDC(IntPtr.Zero, screenDc);
            }
        }

        private static void CopyPremultiplied(Bitmap bitmap, IntPtr bits) {
            BitmapData data = bitmap.LockBits(
                new Rectangle(0, 0, bitmap.Width, bitmap.Height),
                ImageLockMode.ReadOnly,
                PixelFormat.Format32bppArgb);
            try {
                int stride = data.Stride;
                byte[] pixels = new byte[stride * bitmap.Height];
                Marshal.Copy(data.Scan0, pixels, 0, pixels.Length);
                byte[] packed = new byte[bitmap.Width * bitmap.Height * 4];
                int dest = 0;
                for (int y = 0; y < bitmap.Height; y++) {
                    int row = y * stride;
                    for (int x = 0; x < bitmap.Width; x++) {
                        int i = row + (x * 4);
                        int alpha = pixels[i + 3];
                        packed[dest] = (byte)(pixels[i] * alpha / 255);
                        packed[dest + 1] = (byte)(pixels[i + 1] * alpha / 255);
                        packed[dest + 2] = (byte)(pixels[i + 2] * alpha / 255);
                        packed[dest + 3] = (byte)alpha;
                        dest += 4;
                    }
                }
                Marshal.Copy(packed, 0, bits, packed.Length);
            }
            finally {
                bitmap.UnlockBits(data);
            }
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct POINT { public int X; public int Y; public POINT(int x, int y) { X = x; Y = y; } }
        [StructLayout(LayoutKind.Sequential)]
        private struct SIZE { public int Width; public int Height; public SIZE(int w, int h) { Width = w; Height = h; } }
        [StructLayout(LayoutKind.Sequential, Pack = 1)]
        private struct BLENDFUNCTION {
            public byte BlendOp;
            public byte BlendFlags;
            public byte SourceConstantAlpha;
            public byte AlphaFormat;
        }
        [StructLayout(LayoutKind.Sequential)]
        private struct BITMAPINFOHEADER {
            public int biSize;
            public int biWidth;
            public int biHeight;
            public short biPlanes;
            public short biBitCount;
            public int biCompression;
            public int biSizeImage;
            public int biXPelsPerMeter;
            public int biYPelsPerMeter;
            public int biClrUsed;
            public int biClrImportant;
        }

        [DllImport("user32.dll")] private static extern IntPtr GetDC(IntPtr hWnd);
        [DllImport("user32.dll")] private static extern int ReleaseDC(IntPtr hWnd, IntPtr hDc);
        [DllImport("user32.dll")] private static extern bool UpdateLayeredWindow(IntPtr hwnd, IntPtr hdcDst, ref POINT pptDst, ref SIZE psize, IntPtr hdcSrc, ref POINT pptSrc, int crKey, ref BLENDFUNCTION pblend, int dwFlags);
        [DllImport("gdi32.dll")] private static extern IntPtr CreateCompatibleDC(IntPtr hDc);
        [DllImport("gdi32.dll")] private static extern bool DeleteDC(IntPtr hDc);
        [DllImport("gdi32.dll")] private static extern IntPtr SelectObject(IntPtr hDc, IntPtr hObject);
        [DllImport("gdi32.dll")] private static extern bool DeleteObject(IntPtr hObject);
        [DllImport("gdi32.dll")] private static extern IntPtr CreateDIBSection(IntPtr hdc, ref BITMAPINFOHEADER pbmi, uint iUsage, out IntPtr ppvBits, IntPtr hSection, uint dwOffset);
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

function Get-LunetteImagePaths {
    $dir = Join-Path $PSScriptRoot 'images'
    $files = @()
    if (Test-Path -LiteralPath $dir -PathType Container) {
        $files = @(Get-ChildItem -LiteralPath $dir -Filter '*.png' -File | Sort-Object Name | ForEach-Object { $_.FullName })
    }
    if ($files.Count -eq 0) { return @($script:LogoPath) }
    return $files
}

function Select-LunetteImagePath {
    $paths = @(Get-LunetteImagePaths)
    if ($paths.Count -le 1) {
        $script:LastImagePath = $paths[0]
        return $paths[0]
    }
    $choices = @($paths | Where-Object { $_ -ne $script:LastImagePath })
    if ($choices.Count -eq 0) { $choices = $paths }
    $pick = $choices[(Get-Random -Maximum $choices.Count)]
    $script:LastImagePath = $pick
    return $pick
}

function Get-LunetteImage {
    param([string]$Path)
    $loaded = [System.Drawing.Image]::FromFile($Path)
    try {
        $bitmap = New-Object System.Drawing.Bitmap($loaded.Width, $loaded.Height, [System.Drawing.Imaging.PixelFormat]::Format32bppArgb)
        $graphics = [System.Drawing.Graphics]::FromImage($bitmap)
        $graphics.DrawImage($loaded, 0, 0, $loaded.Width, $loaded.Height)
        $graphics.Dispose()

        $hasAlpha = $false
        for ($y = 0; $y -lt $bitmap.Height -and -not $hasAlpha; $y++) {
            for ($x = 0; $x -lt $bitmap.Width; $x++) {
                if ($bitmap.GetPixel($x, $y).A -lt 250) { $hasAlpha = $true; break }
            }
        }
        if ($hasAlpha) { return $bitmap }

        # Logo de secours sans canal alpha : le fond blanc devient transparent.
        for ($y = 0; $y -lt $bitmap.Height; $y++) {
            for ($x = 0; $x -lt $bitmap.Width; $x++) {
                $pixel = $bitmap.GetPixel($x, $y)
                $nearWhite = ($pixel.R -ge 245 -and $pixel.G -ge 245 -and $pixel.B -ge 245)
                $blue = ($pixel.B -gt ($pixel.R + 12) -and $pixel.B -gt ($pixel.G + 4))
                if ($nearWhite -and -not $blue) {
                    $bitmap.SetPixel($x, $y, [System.Drawing.Color]::FromArgb(0, 0, 0, 0))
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
$script:LastImagePath = ''
$script:CloseRect = [System.Drawing.Rectangle]::Empty
$script:OverlayBitmap = $null

$form = New-Object System.Windows.Forms.Form
$form.Text = $script:WindowTitle
$form.StartPosition = 'CenterScreen'
$form.FormBorderStyle = 'FixedDialog'
$form.MaximizeBox = $false
$form.MinimizeBox = $true
$form.ClientSize = New-Object System.Drawing.Size(420, 292)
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
$freqBox.Location = New-Object System.Drawing.Point(280, 14)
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
$dureeBox.Location = New-Object System.Drawing.Point(280, 50)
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
$testButton.Size = New-Object System.Drawing.Size(168, 30)
$testButton.FlatStyle = 'Flat'
$testButton.BackColor = [System.Drawing.Color]::FromArgb(244, 244, 244)
[void]$form.Controls.Add($testButton)

$statusLabel = New-Object System.Windows.Forms.Label
$statusLabel.Location = New-Object System.Drawing.Point(16, 140)
$statusLabel.Size = New-Object System.Drawing.Size(388, 48)
$statusLabel.Text = 'Arrêté.'
[void]$form.Controls.Add($statusLabel)

$helpLabel = New-Object System.Windows.Forms.Label
$helpLabel.Location = New-Object System.Drawing.Point(16, 196)
$helpLabel.Size = New-Object System.Drawing.Size(388, 80)
$helpLabel.Text = 'Clic gauche sur les lunettes : lance le décompte · × / clic droit / Échap : fermer sans décompte'
[void]$form.Controls.Add($helpLabel)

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
    if ($null -ne $script:OverlayBitmap) {
        $script:OverlayBitmap.Dispose()
        $script:OverlayBitmap = $null
    }
    if ($null -ne $script:GlassesImage) {
        $script:GlassesImage.Dispose()
        $script:GlassesImage = $null
    }
}

function Dismiss-LunetteOverlay {
    # Ferme les lunettes sans lancer le compte a rebours. La frequence repart si l'affichage est en marche.
    Close-LunetteOverlay
    if ($script:Running) {
        $script:NextAt = (Get-Date).AddMinutes((Get-LunetteFrequence))
    }
    Update-LunetteStatus
}

function New-LunetteRoundedRect {
    param([System.Drawing.Rectangle]$Rect, [int]$Radius)
    $path = New-Object System.Drawing.Drawing2D.GraphicsPath
    $d = $Radius * 2
    $path.AddArc($Rect.X, $Rect.Y, $d, $d, 180, 90)
    $path.AddArc(($Rect.Right - $d), $Rect.Y, $d, $d, 270, 90)
    $path.AddArc(($Rect.Right - $d), ($Rect.Bottom - $d), $d, $d, 0, 90)
    $path.AddArc($Rect.X, ($Rect.Bottom - $d), $d, $d, 90, 90)
    $path.CloseFigure()
    return $path
}

function Update-LunetteOverlayBitmap {
    if ($null -eq $script:Overlay -or $script:Overlay.IsDisposed -or $null -eq $script:GlassesImage) { return }

    $pad = 14
    $closeSize = 22
    $drawW = $script:GlassesImage.Width
    $drawH = $script:GlassesImage.Height
    if ($drawW -lt 280) {
        $scale = 320.0 / $drawW
        $drawW = [int][Math]::Round($drawW * $scale)
        $drawH = [int][Math]::Round($drawH * $scale)
    }
    $countH = 0
    if ($script:CountdownLeft -gt 0) { $countH = 34 }
    $width = [Math]::Max($drawW, 120) + ($pad * 2)
    $height = $pad + $drawH + 8 + $countH + $pad
    $bitmap = New-Object System.Drawing.Bitmap($width, $height, [System.Drawing.Imaging.PixelFormat]::Format32bppArgb)
    $graphics = [System.Drawing.Graphics]::FromImage($bitmap)
    $graphics.Clear([System.Drawing.Color]::Transparent)
    $graphics.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
    $graphics.InterpolationMode = [System.Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic
    $graphics.PixelOffsetMode = [System.Drawing.Drawing2D.PixelOffsetMode]::HighQuality
    $graphics.CompositingQuality = [System.Drawing.Drawing2D.CompositingQuality]::HighQuality
    $graphics.TextRenderingHint = [System.Drawing.Text.TextRenderingHint]::AntiAliasGridFit

    $imgX = [int](($width - $drawW) / 2)
    $imgY = $pad
    $graphics.DrawImage($script:GlassesImage, $imgX, $imgY, $drawW, $drawH)

    $closeX = $width - $pad - $closeSize
    $closeY = 6
    $script:CloseRect = New-Object System.Drawing.Rectangle($closeX, $closeY, $closeSize, $closeSize)
    $closeBrush = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(170, 30, 40, 55))
    $graphics.FillEllipse($closeBrush, $script:CloseRect)
    $closeBrush.Dispose()
    $closePen = New-Object System.Drawing.Pen([System.Drawing.Color]::FromArgb(235, 255, 255, 255), 1.6)
    $graphics.DrawLine($closePen, ($closeX + 6), ($closeY + 6), ($closeX + $closeSize - 7), ($closeY + $closeSize - 7))
    $graphics.DrawLine($closePen, ($closeX + $closeSize - 7), ($closeY + 6), ($closeX + 6), ($closeY + $closeSize - 7))
    $closePen.Dispose()

    if ($script:CountdownLeft -gt 0) {
        $text = ('{0} s' -f $script:CountdownLeft)
        $font = New-Object System.Drawing.Font('Segoe UI', 12, [System.Drawing.FontStyle]::Bold)
        $size = $graphics.MeasureString($text, $font)
        $pillW = [int][Math]::Ceiling($size.Width) + 22
        $pillH = 26
        $pillX = [int](($width - $pillW) / 2)
        $pillY = $imgY + $drawH + 8
        $pill = New-Object System.Drawing.Rectangle($pillX, $pillY, $pillW, $pillH)
        $pillPath = New-LunetteRoundedRect -Rect $pill -Radius 12
        $pillBrush = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(190, 245, 250, 255))
        $graphics.FillPath($pillBrush, $pillPath)
        $pillBrush.Dispose()
        $pillPath.Dispose()
        $textBrush = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(240, 20, 55, 110))
        $format = New-Object System.Drawing.StringFormat
        $format.Alignment = [System.Drawing.StringAlignment]::Center
        $format.LineAlignment = [System.Drawing.StringAlignment]::Center
        $graphics.DrawString($text, $font, $textBrush, (New-Object System.Drawing.RectangleF($pillX, $pillY, $pillW, $pillH)), $format)
        $textBrush.Dispose()
        $font.Dispose()
        $format.Dispose()
    }
    $graphics.Dispose()

    if ($null -ne $script:OverlayBitmap) { $script:OverlayBitmap.Dispose() }
    $script:OverlayBitmap = $bitmap
    $script:Overlay.ClientSize = New-Object System.Drawing.Size($width, $height)
    $script:Overlay.ApplyBitmap($bitmap)
}

function Start-LunetteCountdown {
    if ($script:CountdownLeft -gt 0) { return }
    $script:CountdownLeft = Get-LunetteDuree
    Update-LunetteOverlayBitmap
    $script:CountdownTimer.Start()
    Update-LunetteStatus
}

function Get-LunetteRandomLocation {
    # Position aleatoire dans la zone de travail de l'ecran principal. La hauteur reservee tient compte de la pastille du
    # compte a rebours, ajoutee sous les lunettes apres le clic : elle ne sort donc jamais de l'ecran.
    param([System.Drawing.Rectangle]$Area, [int]$Width, [int]$Height)
    $margin = 8
    $countdownHeight = 34
    $minX = $Area.Left + $margin
    $minY = $Area.Top + $margin
    $maxX = $Area.Right - $Width - $margin
    $maxY = $Area.Bottom - $Height - $countdownHeight - $margin
    $x = $minX
    $y = $minY
    if ($maxX -gt $minX) { $x = Get-Random -Minimum $minX -Maximum ($maxX + 1) }
    if ($maxY -gt $minY) { $y = Get-Random -Minimum $minY -Maximum ($maxY + 1) }
    return New-Object System.Drawing.Point($x, $y)
}

function Show-LunetteOverlay {
    if ($null -ne $script:Overlay -and -not $script:Overlay.IsDisposed -and $script:Overlay.Visible) {
        $script:Overlay.BringToFront()
        $script:Overlay.Activate()
        return
    }
    Close-LunetteOverlay
    $imagePath = Select-LunetteImagePath
    $script:GlassesImage = Get-LunetteImage -Path $imagePath

    $overlay = New-Object Nono.LunetteOverlayForm
    $overlay.Cursor = [System.Windows.Forms.Cursors]::Hand
    $overlay.Add_MouseUp({
        param($sender, $eventArgs)
        if ($eventArgs.Button -eq [System.Windows.Forms.MouseButtons]::Right) {
            Dismiss-LunetteOverlay
            return
        }
        if ($eventArgs.Button -ne [System.Windows.Forms.MouseButtons]::Left) { return }
        if ($script:CloseRect.Contains($eventArgs.Location)) {
            Dismiss-LunetteOverlay
            return
        }
        Start-LunetteCountdown
    })
    $overlay.Add_KeyDown({
        param($sender, $eventArgs)
        if ($eventArgs.KeyCode -eq [System.Windows.Forms.Keys]::Escape) {
            Dismiss-LunetteOverlay
        }
    })

    $area = [System.Windows.Forms.Screen]::PrimaryScreen.WorkingArea
    $script:Overlay = $overlay
    $script:CountdownLeft = 0
    $overlay.Show()
    Update-LunetteOverlayBitmap
    $overlay.Location = Get-LunetteRandomLocation -Area $area -Width $overlay.Width -Height $overlay.Height
    $overlay.ApplyBitmap($script:OverlayBitmap)
    $overlay.Activate()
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
    Update-LunetteOverlayBitmap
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
    if ($null -ne $script:OverlayBitmap) { $script:OverlayBitmap.Dispose() }
    if ($null -ne $script:GlassesImage) { $script:GlassesImage.Dispose() }
    $form.Dispose()
    try { $script:Mutex.ReleaseMutex() } catch { }
    $script:Mutex.Dispose()
}
