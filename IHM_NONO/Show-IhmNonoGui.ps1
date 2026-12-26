#Requires -Version 5.1

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

if (-not ('Nono.Native.ColorTabControl' -as [type])) {
    Add-Type -ReferencedAssemblies @('System.Windows.Forms', 'System.Drawing') -TypeDefinition @'
using System;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace Nono.Native {
    [StructLayout(LayoutKind.Sequential)]
    public struct TabRect {
        public int Left;
        public int Top;
        public int Right;
        public int Bottom;
    }

    public class ColorTabControl : TabControl {
        private const int WmPaint = 0x000F;
        private const int TcmAdjustRect = 0x1328;

        public ColorTabControl() {
            DrawMode = TabDrawMode.OwnerDrawFixed;
        }

        protected override void WndProc(ref Message m) {
            if (m.Msg == TcmAdjustRect && !DesignMode) {
                base.WndProc(ref m);
                TabRect rc = (TabRect)Marshal.PtrToStructure(m.LParam, typeof(TabRect));
                rc.Left -= 4;
                rc.Right += 4;
                rc.Top -= 2;
                rc.Bottom += 4;
                Marshal.StructureToPtr(rc, m.LParam, true);
                return;
            }

            base.WndProc(ref m);

            if (m.Msg == WmPaint && TabCount > 0) {
                using (Graphics g = Graphics.FromHwnd(Handle)) {
                    Color strip = Parent != null ? Parent.BackColor : BackColor;
                    Color page = SelectedTab != null ? SelectedTab.BackColor : BackColor;
                    Rectangle lastTab = GetTabRect(TabCount - 1);
                    int unusedWidth = ClientSize.Width - lastTab.Right;
                    if (unusedWidth > 0) {
                        using (SolidBrush b = new SolidBrush(strip)) {
                            g.FillRectangle(b, lastTab.Right, 0, unusedWidth, lastTab.Bottom + 2);
                        }
                    }

                    Rectangle display = DisplayRectangle;
                    using (SolidBrush b = new SolidBrush(page)) {
                        if (display.Left > 0) {
                            g.FillRectangle(b, 0, display.Top, display.Left, ClientSize.Height - display.Top);
                        }
                        int rightW = ClientSize.Width - display.Right;
                        if (rightW > 0) {
                            g.FillRectangle(b, display.Right, display.Top, rightW, ClientSize.Height - display.Top);
                        }
                        int bottomH = ClientSize.Height - display.Bottom;
                        if (bottomH > 0) {
                            g.FillRectangle(b, 0, display.Bottom, ClientSize.Width, bottomH);
                        }
                    }
                }
            }
        }
    }
}
'@
}

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

# Masquer la fenetre console eventuelle (lancement .ps1 direct)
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

$script:NonoRoot = Split-Path -Parent $PSScriptRoot

function Get-IhmConfigProfileRule {
    # Profil attendu pour l'utilisateur Windows, d'apres _CONFIG\profils_utilisateurs.ps1 ($null si aucune regle).
    param(
        [Parameter(Mandatory = $true)][string]$ConfigRoot,
        [Parameter(Mandatory = $true)][string]$UserName
    )

    $path = Join-Path $ConfigRoot 'profils_utilisateurs.ps1'
    if (-not (Test-Path -LiteralPath $path -PathType Leaf)) { return $null }
    $table = $null
    try { $table = & $path } catch { return $null }
    if ($table -isnot [hashtable]) { return $null }
    $map = $table['ProfilParUtilisateur']
    if ($map -isnot [hashtable]) { return $null }
    foreach ($key in @($map.Keys)) {
        if (-not ([string]$key).Equals($UserName, [System.StringComparison]::OrdinalIgnoreCase)) { continue }
        $profil = ([string]$map[$key]).Trim()
        if ($profil -notin @('Maison', 'Iveco')) { return $null }
        $temoin = ([string]$table['FichierTemoin']).Trim()
        if ([string]::IsNullOrWhiteSpace($temoin)) { $temoin = '_nono_bleu' }
        return [pscustomobject]@{ Profil = $profil; Temoin = $temoin }
    }
    return $null
}

function Test-IhmConfigConforme {
    param([string]$ActivePath, [string]$VariantPath)

    if (-not (Test-Path -LiteralPath $ActivePath -PathType Leaf)) { return $false }
    if (-not (Test-Path -LiteralPath $VariantPath -PathType Leaf)) { return $false }
    return ((Get-FileHash -LiteralPath $ActivePath -Algorithm SHA256).Hash -eq (Get-FileHash -LiteralPath $VariantPath -Algorithm SHA256).Hash)
}

function Confirm-IhmConfigProfile {
    # Verifie que _CONFIG correspond au profil de l'utilisateur ; sinon lance la Configuration en arriere plan (sans fenetre).
    param(
        [string]$ConfigRoot = (Join-Path $script:NonoRoot '_CONFIG'),
        [string]$UserName = [Environment]::UserName
    )

    $rule = Get-IhmConfigProfileRule -ConfigRoot $ConfigRoot -UserName $UserName
    if ($null -eq $rule) { return $true }
    $active = Join-Path $ConfigRoot ($rule.Temoin + '.ps1')
    $variant = Join-Path $ConfigRoot ($rule.Temoin + ' - ' + $rule.Profil + '.ps1')
    if (-not (Test-Path -LiteralPath $variant -PathType Leaf)) { return $true }
    if (Test-IhmConfigConforme -ActivePath $active -VariantPath $variant) { return $true }

    $gui = Join-Path $ConfigRoot 'Show-ConfigProfileGui.ps1'
    if (-not (Test-Path -LiteralPath $gui -PathType Leaf)) { return $false }
    try {
        $arguments = @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-WindowStyle', 'Hidden', '-File', ('"' + $gui + '"'), '-Profile', $rule.Profil)
        $process = Start-Process -FilePath 'powershell.exe' -ArgumentList $arguments -WindowStyle Hidden -PassThru
        if (-not $process.WaitForExit(60000)) {
            try { $process.Kill() } catch { }
        }
    }
    catch {
        return $false
    }
    return (Test-IhmConfigConforme -ActivePath $active -VariantPath $variant)
}

if (-not (Confirm-IhmConfigProfile)) {
    [void][System.Windows.Forms.MessageBox]::Show(
        ('Les fichiers de configuration ne correspondent pas au profil de l''utilisateur ' + [Environment]::UserName + '.' + [Environment]::NewLine + 'Lancez "Configuration profils" pour les mettre a jour.'),
        'IHM NONO',
        'OK',
        'Warning')
}
function Get-IhmNonoVersionLabel {
    $versionsPath = Join-Path $script:NonoRoot 'Versions.txt'
    if (-not (Test-Path -LiteralPath $versionsPath -PathType Leaf)) {
        return 'V00'
    }

    # Versions.txt est écrit de la plus récente à la plus ancienne : on retient le plus grand numéro, quel que soit l'ordre.
    $lastMatch = $null
    $lastNumber = -1
    foreach ($line in @(Get-Content -LiteralPath $versionsPath -Encoding UTF8)) {
        if ($line -match '^(V(\d+))\b') {
            $number = [int]$Matches[2]
            if ($number -gt $lastNumber) {
                $lastNumber = $number
                $lastMatch = $Matches[1]
            }
        }
    }

    if ([string]::IsNullOrWhiteSpace($lastMatch)) {
        return 'V00'
    }

    return $lastMatch
}

function Get-NonoToolEntries {
    $configRoot = Join-Path $script:NonoRoot '_CONFIG'
    $datadoc = Join-Path $script:NonoRoot 'Recherche_ref-SOP\DataDoc\Scripts'
    $configServeur = Join-Path $configRoot 'datadoc_EG.ps1'
    $configNg = Join-Path $configRoot 'datadoc_NG.ps1'
    $configLocale = Join-Path $configRoot 'datadoc_L.ps1'
    $preparationExport = 'Pr' + [char]233 + 'paration_export'
    $preCompo = 'Pr' + [char]233 + '_compo'

    return @(
        [PSCustomObject]@{
            Title       = 'Configuration profils'
            Group       = 'Configuration'
            Enabled     = $true
            ScriptPath  = (Join-Path $configRoot 'Show-ConfigProfileGui.ps1')
            Arguments   = @()
        }
        [PSCustomObject]@{
            Title       = 'Drainer'
            Group       = 'Robots'
            Enabled     = $true
            ScriptPath  = (Join-Path $script:NonoRoot '_ROBOTS\drainer\Show-DrainerGui.ps1')
            Arguments   = @()
        }
        [PSCustomObject]@{
            Title       = 'Suivi commandes'
            Group       = 'Commandes'
            Enabled     = $true
            ScriptPath  = (Join-Path $script:NonoRoot 'Commandes_Hautes\suivi-commandes\Show-CommandeDatabaseGui.ps1')
            Arguments   = @()
        }
        [PSCustomObject]@{
            Title       = 'boost_export'
            Group       = $preparationExport
            Enabled     = $true
            ScriptPath  = (Join-Path $script:NonoRoot ($preparationExport + '\boost_export\Show-CompilExportGui.ps1'))
            Arguments   = @()
        }
        [PSCustomObject]@{
            Title       = 'compare_export'
            Group       = $preparationExport
            Enabled     = $true
            ScriptPath  = (Join-Path $script:NonoRoot ($preparationExport + '\compare_export\Show-NomenclatureCompareGui.ps1'))
            Arguments   = @()
        }
        [PSCustomObject]@{
            Title       = 'Maj_maquette'
            Group       = 'Manip PP'
            Placement   = 'SideBySide'
            Enabled     = $true
            ScriptPath  = (Join-Path $script:NonoRoot 'Maj_maquette\Show-PptxDuplicatorGui.ps1')
            Arguments   = @()
        }
        [PSCustomObject]@{
            Title       = ('Pr' + [char]233 + '_compo')
            Group       = 'Manip PP'
            Placement   = 'SideBySide'
            Enabled     = $true
            ScriptPath  = (Join-Path $script:NonoRoot ($preCompo + '\Show-PreCompoGui.ps1'))
            Arguments   = @()
        }
        [PSCustomObject]@{
            Title       = 'Search LiveText - EG'
            Group       = 'DataDoc'
            Tab         = 'EG'
            Enabled     = $true
            ScriptPath  = (Join-Path $datadoc 'SearchGui-LiveText.ps1')
            Arguments   = @('-ConfigPath', $configServeur)
        }
        [PSCustomObject]@{
            Title       = 'Search References - EG'
            Group       = 'DataDoc'
            Tab         = 'EG'
            Enabled     = $true
            ScriptPath  = (Join-Path $datadoc 'SearchGui-References.ps1')
            Arguments   = @('-ConfigPath', $configServeur)
        }
        [PSCustomObject]@{
            Title       = 'Search LiveText - NG'
            Group       = 'DataDoc'
            Tab         = 'NG'
            Enabled     = $true
            ScriptPath  = (Join-Path $datadoc 'SearchGui-LiveText.ps1')
            Arguments   = @('-ConfigPath', $configNg)
        }
        [PSCustomObject]@{
            Title       = 'Search References - NG'
            Group       = 'DataDoc'
            Tab         = 'NG'
            Enabled     = $true
            ScriptPath  = (Join-Path $datadoc 'SearchGui-References.ps1')
            Arguments   = @('-ConfigPath', $configNg)
        }
        [PSCustomObject]@{
            Title       = 'Search LiveText - Local'
            Group       = 'DataDoc'
            Tab         = 'Local'
            Enabled     = $true
            ScriptPath  = (Join-Path $datadoc 'SearchGui-LiveText.ps1')
            Arguments   = @('-ConfigPath', $configLocale)
        }
        [PSCustomObject]@{
            Title       = 'Search References - Local'
            Group       = 'DataDoc'
            Tab         = 'Local'
            Enabled     = $true
            ScriptPath  = (Join-Path $datadoc 'SearchGui-References.ps1')
            Arguments   = @('-ConfigPath', $configLocale)
        }
        [PSCustomObject]@{
            Title       = 'Histo_PP'
            Group       = ''
            Placement   = 'Footer'
            Enabled     = $true
            LaunchKind  = 'Toggle'
            ScriptPath  = (Join-Path $script:NonoRoot 'Histo_PP\histo_PP.ps1')
            Arguments   = @()
        }
        [PSCustomObject]@{
            Title       = 'Mes_AHK'
            Group       = ''
            Placement   = 'Footer'
            Enabled     = $true
            LaunchKind  = 'Ahk'
            ColorLatch  = $true
            ScriptPath  = (Join-Path $script:NonoRoot 'MyAutoHK\Mes_AHK.ahk')
            Arguments   = @()
        }
        [PSCustomObject]@{
            Title       = 'Maj_Plani'
            Group       = ''
            Placement   = 'Footer'
            Enabled     = $true
            LaunchKind  = 'Sta'
            ColorLatch  = $true
            ScriptPath  = (Join-Path $script:NonoRoot 'Plani_prod\Maj_Plani_IHM.ps1')
            Arguments   = @()
        }
    )
}

function Get-AutoHotkeyExecutable {
    $candidates = @(
        (Join-Path $env:USERPROFILE 'Documents\AutoHK\v2\AutoHotkey64.exe')
        (Join-Path $env:USERPROFILE 'OneDrive - Iveco Group\Documents\AutoHK\v2\AutoHotkey64.exe')
        'C:\Users\F88109A\OneDrive - Iveco Group\Documents\AutoHK\v2\AutoHotkey64.exe'
        (Join-Path ${env:ProgramFiles} 'AutoHotkey\v2\AutoHotkey64.exe')
        (Join-Path ${env:ProgramFiles} 'AutoHotkey\v2\AutoHotkey.exe')
        (Join-Path ${env:ProgramFiles} 'AutoHotkey\AutoHotkey.exe')
        (Join-Path ${env:ProgramFiles(x86)} 'AutoHotkey\AutoHotkey.exe')
        (Join-Path $env:LocalAppData 'Programs\AutoHotkey\v2\AutoHotkey64.exe')
    )

    foreach ($candidate in $candidates) {
        if (-not [string]::IsNullOrWhiteSpace($candidate) -and (Test-Path -LiteralPath $candidate -PathType Leaf)) {
            return $candidate
        }
    }

    $fromPath = Get-Command 'AutoHotkey64.exe', 'AutoHotkey.exe', 'autohotkey' -ErrorAction SilentlyContinue |
        Select-Object -First 1 -ExpandProperty Source
    if (-not [string]::IsNullOrWhiteSpace($fromPath) -and (Test-Path -LiteralPath $fromPath -PathType Leaf)) {
        return $fromPath
    }

    return $null
}

function Start-NonoTool {
    param(
        [Parameter(Mandatory = $true)]
        [object]$Entry,
        [switch]$PassThru
    )

    if (-not $Entry.Enabled) {
        return
    }

    if (-not (Test-Path -LiteralPath $Entry.ScriptPath -PathType Leaf)) {
        [System.Windows.Forms.MessageBox]::Show(
            "Script introuvable :`n$($Entry.ScriptPath)",
            'IHM_NONO',
            'OK',
            'Warning') | Out-Null
        return
    }

    $launchKind = 'PowerShell'
    if ($null -ne $Entry.PSObject.Properties['LaunchKind'] -and -not [string]::IsNullOrWhiteSpace([string]$Entry.LaunchKind)) {
        $launchKind = [string]$Entry.LaunchKind
    }

    try {
        if ($launchKind -eq 'Ahk') {
            $ahkExe = Get-AutoHotkeyExecutable
            $workDir = Split-Path -Parent $Entry.ScriptPath
            if (-not [string]::IsNullOrWhiteSpace($ahkExe)) {
                Start-Process -FilePath $ahkExe -WorkingDirectory $workDir `
                    -ArgumentList ('"{0}"' -f $Entry.ScriptPath) | Out-Null
                return
            }

            # Tentative via association de fichier .ahk
            try {
                Start-Process -FilePath $Entry.ScriptPath -WorkingDirectory $workDir | Out-Null
                return
            }
            catch {
                [System.Windows.Forms.MessageBox]::Show(
                    ("AutoHotkey n'" + [char]233 + "st pas install" + [char]233 + " ou introuvable sur ce poste.`n`nScript :`n$($Entry.ScriptPath)`n`nInstallez AutoHotkey v2, ou v" + [char]233 + "rifiez le chemin AutoHK\v2\AutoHotkey64.exe."),
                    'IHM_NONO - Mes_AHK',
                    'OK',
                    'Warning') | Out-Null
                return
            }
        }

        $quotedArgs = foreach ($argument in @($Entry.Arguments)) {
            if ($argument -match '[\s"]') {
                '"{0}"' -f ($argument -replace '"', '`"')
            }
            else {
                $argument
            }
        }
        $windowStyle = if ($launchKind -eq 'PowerShellVisible') { 'Normal' } else { 'Hidden' }
        $staSwitch = ''
        if ($launchKind -eq 'Toggle' -or $launchKind -eq 'Sta') {
            $staSwitch = '-STA '
        }
        $argumentString = '-NoProfile {0}-ExecutionPolicy Bypass -WindowStyle {1} -File "{2}"' -f $staSwitch, $windowStyle, $Entry.ScriptPath
        if (@($quotedArgs).Count -gt 0) {
            $argumentString = $argumentString + ' ' + ($quotedArgs -join ' ')
        }

        $process = Start-Process -FilePath 'powershell.exe' `
            -WorkingDirectory (Split-Path -Parent $Entry.ScriptPath) `
            -WindowStyle $windowStyle `
            -PassThru `
            -ArgumentList $argumentString
        if ($PassThru) {
            return $process
        }
    }
    catch {
        [System.Windows.Forms.MessageBox]::Show($_.Exception.Message, 'IHM_NONO', 'OK', 'Error') | Out-Null
    }
}

function Get-IhmPlanificateurConfig {
    # Lit _CONFIG\planificateur.ps1 (table) ; $null si absent ou illisible.
    $path = Join-Path $script:NonoRoot '_CONFIG\planificateur.ps1'
    if (-not (Test-Path -LiteralPath $path -PathType Leaf)) { return $null }
    try {
        $result = & ([scriptblock]::Create([System.IO.File]::ReadAllText($path)))
        if ($result -is [hashtable]) { return $result }
    }
    catch { }
    return $null
}

function Start-IhmLunette {
    # Lance Lunette (ou ramene sa fenetre si deja ouverte). Elle se ferme avec IHM_NONO (-ParentPid).
    $lunetteScript = Join-Path $script:NonoRoot 'Lunette\Show-LunetteGui.ps1'
    if (-not (Test-Path -LiteralPath $lunetteScript -PathType Leaf)) {
        [System.Windows.Forms.MessageBox]::Show(('Lunette introuvable :' + [Environment]::NewLine + $lunetteScript), 'IHM_NONO', 'OK', 'Warning') | Out-Null
        return
    }
    try {
        $argumentString = '-NoProfile -ExecutionPolicy Bypass -STA -WindowStyle Hidden -File "{0}" -ParentPid {1}' -f $lunetteScript, $PID
        Start-Process -FilePath 'powershell.exe' -WorkingDirectory (Split-Path -Parent $lunetteScript) -WindowStyle Hidden -ArgumentList $argumentString | Out-Null
    }
    catch {
        [System.Windows.Forms.MessageBox]::Show($_.Exception.Message, 'IHM_NONO', 'OK', 'Error') | Out-Null
    }
}

function Start-IhmNotes {
    # Lance Notes NONO (ou ramene sa fenetre si deja ouverte). Elle se ferme avec IHM_NONO (-ParentPid).
    $notesScript = Join-Path $script:NonoRoot 'Notes\Show-NotesGui.ps1'
    if (-not (Test-Path -LiteralPath $notesScript -PathType Leaf)) {
        [System.Windows.Forms.MessageBox]::Show(('Notes NONO introuvable :' + [Environment]::NewLine + $notesScript), 'IHM_NONO', 'OK', 'Warning') | Out-Null
        return
    }
    try {
        $argumentString = '-NoProfile -ExecutionPolicy Bypass -STA -WindowStyle Hidden -File "{0}" -ParentPid {1}' -f $notesScript, $PID
        Start-Process -FilePath 'powershell.exe' -WorkingDirectory (Split-Path -Parent $notesScript) -WindowStyle Hidden -ArgumentList $argumentString | Out-Null
    }
    catch {
        [System.Windows.Forms.MessageBox]::Show($_.Exception.Message, 'IHM_NONO', 'OK', 'Error') | Out-Null
    }
}

function Start-IhmPlanificateur {
    # Lance le Planificateur (ou ramene sa fenetre si deja ouvert). Il se ferme avec IHM_NONO (-ParentPid).
    param([switch]$Minimized)

    $planifScript = Join-Path $script:NonoRoot 'Planificateur\Show-PlanificateurGui.ps1'
    if (-not (Test-Path -LiteralPath $planifScript -PathType Leaf)) {
        if (-not $Minimized) {
            [System.Windows.Forms.MessageBox]::Show(('Planificateur introuvable :' + [Environment]::NewLine + $planifScript), 'IHM_NONO', 'OK', 'Warning') | Out-Null
        }
        return
    }
    try {
        $argumentString = '-NoProfile -ExecutionPolicy Bypass -STA -WindowStyle Hidden -File "{0}" -ParentPid {1}' -f $planifScript, $PID
        if ($Minimized) { $argumentString += ' -Minimized' }
        Start-Process -FilePath 'powershell.exe' -WorkingDirectory (Split-Path -Parent $planifScript) -WindowStyle Hidden -ArgumentList $argumentString | Out-Null
    }
    catch {
        [System.Windows.Forms.MessageBox]::Show($_.Exception.Message, 'IHM_NONO', 'OK', 'Error') | Out-Null
    }
}

function Test-IhmToggleLaunchKind {
    param([object]$Entry)

    return ($null -ne $Entry.PSObject.Properties['LaunchKind'] -and [string]$Entry.LaunchKind -eq 'Toggle')
}

function Test-IhmFooterPlacement {
    param([object]$Entry)

    return ($null -ne $Entry.PSObject.Properties['Placement'] -and [string]$Entry.Placement -eq 'Footer')
}

function Test-IhmSideBySidePlacement {
    param([object]$Entry)

    return ($null -ne $Entry.PSObject.Properties['Placement'] -and [string]$Entry.Placement -eq 'SideBySide')
}

function Test-IhmColorLatch {
    param([object]$Entry)

    return ($null -ne $Entry.PSObject.Properties['ColorLatch'] -and [bool]$Entry.ColorLatch)
}

function Get-IhmFormBackColorFromConfig {
    param(
        [string]$ConfigPath,
        [System.Drawing.Color]$Fallback
    )

    if ([string]::IsNullOrWhiteSpace($ConfigPath) -or -not (Test-Path -LiteralPath $ConfigPath -PathType Leaf)) {
        return $Fallback
    }

    try {
        $loaded = & {
            param($path)
            . $path
        } $ConfigPath
        if ($loaded -is [hashtable] -and $loaded.ContainsKey('FormBackColor')) {
            $name = [string]$loaded.FormBackColor
            if (-not [string]::IsNullOrWhiteSpace($name)) {
                $color = [System.Drawing.Color]::FromName($name)
                if ($color.A -gt 0) {
                    return $color
                }
            }
        }
    }
    catch {
    }

    return $Fallback
}

function Get-IhmEntryConfigPath {
    param([object]$Entry)

    $args = @($Entry.Arguments)
    for ($n = 0; $n -lt $args.Count - 1; $n++) {
        if ([string]$args[$n] -eq '-ConfigPath') {
            return [string]$args[$n + 1]
        }
    }
    return $null
}

function Get-PlaniProdHtmlPath {
    $configPath = Join-Path $script:NonoRoot '_CONFIG\plani_prod.ps1'
    if (-not (Test-Path -LiteralPath $configPath -PathType Leaf)) {
        throw "Configuration introuvable : $configPath"
    }

    $bytes = [System.IO.File]::ReadAllBytes($configPath)
    $text = $null
    if ($bytes.Length -ge 3 -and $bytes[0] -eq 239 -and $bytes[1] -eq 187 -and $bytes[2] -eq 191) {
        $text = [System.Text.Encoding]::UTF8.GetString($bytes, 3, $bytes.Length - 3)
    }
    elseif ($bytes.Length -ge 2 -and $bytes[0] -eq 255 -and $bytes[1] -eq 254) {
        $text = [System.Text.Encoding]::Unicode.GetString($bytes, 2, $bytes.Length - 2)
    }
    else {
        $utf8Strict = New-Object System.Text.UTF8Encoding $false, $true
        try {
            $text = $utf8Strict.GetString($bytes)
        }
        catch {
            $text = [System.Text.Encoding]::GetEncoding(1252).GetString($bytes)
        }
    }

    $configDir = [System.IO.Path]::GetDirectoryName([System.IO.Path]::GetFullPath($configPath))
    $text = $text.Replace('$PSScriptRoot', ("'" + $configDir.Replace("'", "''") + "'"))
    $config = & ([scriptblock]::Create($text))
    $output = ''
    if ($null -ne $config -and $config.ContainsKey('OutputPath') -and $null -ne $config.OutputPath) {
        $output = [string]$config.OutputPath
    }
    $output = $output.Trim().Trim('"')
    if ([string]::IsNullOrWhiteSpace($output)) {
        throw 'OutputPath est vide dans _CONFIG\plani_prod.ps1'
    }
    if (-not [System.IO.Path]::IsPathRooted($output)) {
        $output = Join-Path $script:NonoRoot $output
    }
    $output = [System.IO.Path]::GetFullPath($output)
    if ($output.EndsWith('.html', [System.StringComparison]::OrdinalIgnoreCase)) {
        return $output
    }
    return (Join-Path $output 'Plani_prod.html')
}

function New-IhmColoredButtonState {
    param([object]$Entry)

    return @{
        Entry             = $Entry
        Process           = $null
        IdleBackColor     = [System.Drawing.Color]::FromArgb(244, 244, 244)
        IdleBorderColor   = [System.Drawing.Color]::FromArgb(120, 160, 130)
        ActiveBackColor   = [System.Drawing.Color]::Gold
        ActiveBorderColor = [System.Drawing.Color]::FromArgb(184, 134, 11)
    }
}

function Set-IhmToggleButtonAppearance {
    param(
        [Parameter(Mandatory = $true)]
        [System.Windows.Forms.Button]$Button,
        [bool]$Active
    )

    $state = $Button.Tag
    if ($Active) {
        $Button.BackColor = $state.ActiveBackColor
        $Button.FlatAppearance.BorderColor = $state.ActiveBorderColor
    }
    else {
        $Button.BackColor = $state.IdleBackColor
        $Button.FlatAppearance.BorderColor = $state.IdleBorderColor
    }
}

function Stop-IhmToggleProcess {
    param([object]$State)

    $process = $State.Process
    if ($null -eq $process) {
        return
    }

    try {
        if (-not $process.HasExited) {
            $process.Kill()
            [void]$process.WaitForExit(3000)
        }
    }
    catch {
    }
    finally {
        $State.Process = $null
    }
}

function Update-IhmToggleButtons {
    foreach ($button in @($script:ToggleButtons)) {
        $state = $button.Tag
        if ($null -eq $state.Process) {
            continue
        }

        $exited = $false
        try {
            $exited = $state.Process.HasExited
        }
        catch {
            $exited = $true
        }

        if ($exited) {
            $state.Process = $null
            Set-IhmToggleButtonAppearance -Button $button -Active $false
        }
    }
}

function Stop-IhmToggleProcesses {
    foreach ($button in @($script:ToggleButtons)) {
        Stop-IhmToggleProcess -State $button.Tag
        Set-IhmToggleButtonAppearance -Button $button -Active $false
    }
}

function New-IhmNonoToolButton {
    param(
        [Parameter(Mandatory = $true)]
        [object]$Entry,
        [int]$X,
        [int]$Y,
        [int]$Width = 268
    )

    $button = New-Object System.Windows.Forms.Button
    $button.Text = $Entry.Title
    $button.Location = New-Object System.Drawing.Point($X, $Y)
    $button.Size = New-Object System.Drawing.Size($Width, 30)
    $button.FlatStyle = 'Flat'
    $button.TextAlign = 'MiddleLeft'
    $button.Padding = New-Object System.Windows.Forms.Padding(8, 0, 0, 0)
    $button.Font = New-Object System.Drawing.Font('Segoe UI', 8.5)
    $button.Tag = $Entry

    $scriptExists = Test-Path -LiteralPath $Entry.ScriptPath -PathType Leaf
    if (-not $Entry.Enabled -or -not $scriptExists) {
        $button.Enabled = $false
        if (-not $scriptExists) {
            $button.Text = "$($Entry.Title) (introuvable)"
        }
        $button.BackColor = [System.Drawing.Color]::Gainsboro
    }
    else {
        $button.BackColor = [System.Drawing.Color]::FromArgb(244, 244, 244)
        $button.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(120, 160, 130)
        if (Test-IhmToggleLaunchKind -Entry $Entry) {
            $button.Tag = New-IhmColoredButtonState -Entry $Entry
            $button.Add_Click({
                param($sender, $eventArgs)
                $state = $sender.Tag
                $running = $false
                if ($null -ne $state.Process) {
                    try {
                        $running = -not $state.Process.HasExited
                    }
                    catch {
                        $running = $false
                    }
                }
                if ($running) {
                    Stop-IhmToggleProcess -State $state
                    Set-IhmToggleButtonAppearance -Button $sender -Active $false
                    return
                }

                $started = Start-NonoTool -Entry $state.Entry -PassThru
                if ($null -ne $started) {
                    $state.Process = $started
                    Set-IhmToggleButtonAppearance -Button $sender -Active $true
                }
            })
            [void]$script:ToggleButtons.Add($button)
        }
        elseif (Test-IhmColorLatch -Entry $Entry) {
            $button.Tag = New-IhmColoredButtonState -Entry $Entry
            $button.Add_Click({
                param($sender, $eventArgs)
                $state = $sender.Tag
                Start-NonoTool -Entry $state.Entry
                Set-IhmToggleButtonAppearance -Button $sender -Active $true
            })
        }
        else {
            $button.Add_Click({
                param($sender, $eventArgs)
                Start-NonoTool -Entry $sender.Tag
            })
        }
    }

    return $button
}

$script:IhmVersion = Get-IhmNonoVersionLabel
$script:ToggleButtons = New-Object System.Collections.ArrayList

$form = New-Object System.Windows.Forms.Form
$form.Text = ('IHM-NONO -' + $script:IhmVersion)
$form.StartPosition = 'CenterScreen'
$form.FormBorderStyle = 'FixedDialog'
$form.MaximizeBox = $false
$form.ClientSize = New-Object System.Drawing.Size(300, 900)
$form.BackColor = [System.Drawing.Color]::White

$iconPath = Join-Path $PSScriptRoot 'nono bleu.ico'
if (Test-Path -LiteralPath $iconPath -PathType Leaf) {
    $form.Icon = New-Object System.Drawing.Icon($iconPath)
}

$titleLabel = New-Object System.Windows.Forms.Label
$titleLabel.Text = 'IHM_NONO'
$titleLabel.Font = New-Object System.Drawing.Font('Segoe UI Semibold', 14, [System.Drawing.FontStyle]::Bold)
$titleLabel.AutoSize = $true
$titleLabel.Location = New-Object System.Drawing.Point(14, 12)
$titleLabel.ForeColor = [System.Drawing.Color]::FromArgb(20, 60, 90)
[void]$form.Controls.Add($titleLabel)

$logoBox = New-Object System.Windows.Forms.PictureBox
$logoBox.Size = New-Object System.Drawing.Size(36, 36)
$logoBox.Location = New-Object System.Drawing.Point(252, 8)
$logoBox.SizeMode = [System.Windows.Forms.PictureBoxSizeMode]::Zoom
$logoBox.BackColor = $form.BackColor
$logoBox.Cursor = [System.Windows.Forms.Cursors]::Hand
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

$script:VersionsPath = Join-Path $script:NonoRoot 'Versions.txt'
$logoBox.Add_Click({
    if (-not (Test-Path -LiteralPath $script:VersionsPath -PathType Leaf)) {
        [System.Windows.Forms.MessageBox]::Show(
            ('Fichier Versions.txt introuvable :' + [Environment]::NewLine + $script:VersionsPath),
            'IHM_NONO',
            'OK',
            'Warning') | Out-Null
        return
    }
    Start-Process -FilePath $script:VersionsPath | Out-Null
})

$toolTip = New-Object System.Windows.Forms.ToolTip
$toolTip.AutoPopDelay = 8000
$toolTip.InitialDelay = 200
$toolTip.SetToolTip($logoBox, ('R' + [char]233 + 'alis' + [char]233 + ' par Franck Ginhoux - clic : Versions.txt'))

$headerHeight = 52
$panel = New-Object System.Windows.Forms.Panel
$panel.Location = New-Object System.Drawing.Point(12, $headerHeight)
$panel.Size = New-Object System.Drawing.Size(276, 780)
$panel.AutoScroll = $false
$panel.BackColor = $form.BackColor
[void]$form.Controls.Add($panel)

try {
$entries = @(Get-NonoToolEntries)
$y = 0
$lastGroup = ''
$i = 0
$footerEntries = New-Object System.Collections.ArrayList

while ($i -lt $entries.Count) {
    $entry = $entries[$i]

    if (Test-IhmFooterPlacement -Entry $entry) {
        [void]$footerEntries.Add($entry)
        $i++
        continue
    }

    if ([string]$entry.Group -eq 'DataDoc') {
        if ($y -gt 0) { $y += 6 }
        $groupLabel = New-Object System.Windows.Forms.Label
        $groupLabel.Text = 'DataDoc'
        $groupLabel.Font = New-Object System.Drawing.Font('Segoe UI Semibold', 8.5)
        $groupLabel.AutoSize = $true
        $groupLabel.Location = New-Object System.Drawing.Point(2, $y)
        $groupLabel.ForeColor = [System.Drawing.Color]::FromArgb(40, 90, 70)
        [void]$panel.Controls.Add($groupLabel)
        $y += 20
        $lastGroup = 'DataDoc'

        $byTab = [ordered]@{}
        while ($i -lt $entries.Count -and [string]$entries[$i].Group -eq 'DataDoc') {
            $dataEntry = $entries[$i]
            $tabName = 'EG'
            if ($null -ne $dataEntry.PSObject.Properties['Tab'] -and -not [string]::IsNullOrWhiteSpace([string]$dataEntry.Tab)) {
                $tabName = [string]$dataEntry.Tab
            }
            if ($byTab.Keys -notcontains $tabName) {
                $byTab[$tabName] = New-Object System.Collections.ArrayList
            }
            [void]$byTab[$tabName].Add($dataEntry)
            $i++
        }

        $tabControl = New-Object Nono.Native.ColorTabControl
        $tabControl.Location = New-Object System.Drawing.Point(2, $y)
        $tabControl.Size = New-Object System.Drawing.Size(268, 140)
        $tabControl.Font = New-Object System.Drawing.Font('Segoe UI', 8.5)
        $tabControl.DrawMode = [System.Windows.Forms.TabDrawMode]::OwnerDrawFixed
        $tabControl.BackColor = $form.BackColor
        $tabControl.Padding = New-Object System.Drawing.Point(10, 4)
        $tabControl.Add_DrawItem({
            param($sender, $e)
            $page = $sender.TabPages[$e.Index]
            $g = $e.Graphics
            $bounds = $e.Bounds
            $selected = ($e.State -band [System.Windows.Forms.DrawItemState]::Selected) -ne 0
            $fillHeight = $bounds.Height
            if ($selected) {
                $fillHeight = $bounds.Height + 4
            }
            $fill = New-Object System.Drawing.SolidBrush $page.BackColor
            $g.FillRectangle($fill, $bounds.X, $bounds.Y, $bounds.Width, $fillHeight)
            $fill.Dispose()

            $font = $sender.Font
            $ownFont = $false
            if ($selected) {
                $font = New-Object System.Drawing.Font($sender.Font, [System.Drawing.FontStyle]::Bold)
                $ownFont = $true
            }
            $sf = New-Object System.Drawing.StringFormat
            $sf.Alignment = [System.Drawing.StringAlignment]::Center
            $sf.LineAlignment = [System.Drawing.StringAlignment]::Center
            $textBrush = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::FromArgb(20, 60, 90))
            $textRect = New-Object System.Drawing.RectangleF($bounds.X, $bounds.Y, $bounds.Width, $bounds.Height)
            $g.DrawString($page.Text, $font, $textBrush, $textRect, $sf)
            $textBrush.Dispose()
            $sf.Dispose()
            if ($ownFont) {
                $font.Dispose()
            }
        })

        $maxButtons = 1
        foreach ($tabName in $byTab.Keys) {
            $tabPage = New-Object System.Windows.Forms.TabPage
            $tabPage.Text = $tabName
            $tabEntries = $byTab[$tabName]
            $tabConfigPath = $null
            if ($tabEntries.Count -gt 0) {
                $tabConfigPath = Get-IhmEntryConfigPath -Entry $tabEntries[0]
            }
            $tabColor = Get-IhmFormBackColorFromConfig -ConfigPath $tabConfigPath -Fallback $form.BackColor
            $tabPage.BackColor = $tabColor
            $tabPage.UseVisualStyleBackColor = $false

            $innerY = 8
            if ($tabEntries.Count -gt $maxButtons) {
                $maxButtons = $tabEntries.Count
            }
            for ($b = $tabEntries.Count - 1; $b -ge 0; $b--) {
                $dataEntry = $tabEntries[$b]
                $button = New-IhmNonoToolButton -Entry $dataEntry -X 4 -Y $innerY -Width 250
                [void]$tabPage.Controls.Add($button)
                $innerY += 34
            }
            [void]$tabControl.TabPages.Add($tabPage)
        }

        $tabControl.Height = 28 + 8 + ($maxButtons * 34) + 8
        [void]$panel.Controls.Add($tabControl)
        $y += $tabControl.Height + 6
        continue
    }

    if (Test-IhmSideBySidePlacement -Entry $entry) {
        if ($entry.Group -ne $lastGroup) {
            if ($y -gt 0) { $y += 6 }
            $groupLabel = New-Object System.Windows.Forms.Label
            $groupLabel.Text = $entry.Group
            $groupLabel.Font = New-Object System.Drawing.Font('Segoe UI Semibold', 8.5)
            $groupLabel.AutoSize = $true
            $groupLabel.Location = New-Object System.Drawing.Point(2, $y)
            $groupLabel.ForeColor = [System.Drawing.Color]::FromArgb(40, 90, 70)
            [void]$panel.Controls.Add($groupLabel)
            $y += 20
            $lastGroup = $entry.Group
        }

        $rowEntries = New-Object System.Collections.ArrayList
        while ($i -lt $entries.Count -and (Test-IhmSideBySidePlacement -Entry $entries[$i]) -and [string]$entries[$i].Group -eq [string]$lastGroup) {
            [void]$rowEntries.Add($entries[$i])
            $i++
        }

        $gap = 8
        $available = 268
        $rowCount = $rowEntries.Count
        if ($rowCount -lt 1) { $rowCount = 1 }
        $btnWidth = [int](($available - ($gap * ($rowCount - 1))) / $rowCount)
        $x = 2
        foreach ($rowEntry in @($rowEntries.ToArray())) {
            $button = New-IhmNonoToolButton -Entry $rowEntry -X $x -Y $y -Width $btnWidth
            $button.TextAlign = 'MiddleCenter'
            $button.Padding = New-Object System.Windows.Forms.Padding(0)
            [void]$panel.Controls.Add($button)
            $x += $btnWidth + $gap
        }
        $y += 34
        continue
    }

    if ($entry.Group -ne $lastGroup) {
        if ($y -gt 0) { $y += 6 }
        $groupLabel = New-Object System.Windows.Forms.Label
        $groupLabel.Text = $entry.Group
        $groupLabel.Font = New-Object System.Drawing.Font('Segoe UI Semibold', 8.5)
        $groupLabel.AutoSize = $true
        $groupLabel.Location = New-Object System.Drawing.Point(2, $y)
        $groupLabel.ForeColor = [System.Drawing.Color]::FromArgb(40, 90, 70)
        [void]$panel.Controls.Add($groupLabel)
        $y += 20
        $lastGroup = $entry.Group
    }

    $toolWidth = 268
    $planifLogoPath = Join-Path $PSScriptRoot 'IconPlanif.png'
    $lunetteLogoPath = Join-Path $script:NonoRoot 'Lunette\lunette-fond-transparent.png'
    if (-not (Test-Path -LiteralPath $lunetteLogoPath -PathType Leaf)) {
        $lunetteLogoPath = Join-Path $script:NonoRoot 'Lunette\lunette.png'
    }
    $notesLogoPath = Join-Path $PSScriptRoot 'IconNotes.png'
    $planifLogo = $null
    $lunetteLogo = $null
    $notesLogo = $null
    $logoGap = 6
    $logosWidth = 0
    if ([string]$entry.Title -eq 'Configuration profils' -and (Test-Path -LiteralPath $notesLogoPath -PathType Leaf)) {
        # Logo Notes NONO entre le bouton et le logo Lunette : un peu plus petit que le Planificateur (26 px au lieu de 30), centre sur la ligne du bouton.
        $notesHeight = 26
        $loadedNotes = [System.Drawing.Image]::FromFile($notesLogoPath)
        $notesBitmap = New-Object System.Drawing.Bitmap($loadedNotes)
        $notesWidth = [int][Math]::Round($notesHeight * $loadedNotes.Width / $loadedNotes.Height)
        $loadedNotes.Dispose()
        $notesLogo = New-Object System.Windows.Forms.PictureBox
        $notesLogo.Size = New-Object System.Drawing.Size($notesWidth, $notesHeight)
        $notesLogo.SizeMode = [System.Windows.Forms.PictureBoxSizeMode]::Zoom
        $notesLogo.BackColor = $form.BackColor
        $notesLogo.Image = $notesBitmap
        $notesLogo.Cursor = [System.Windows.Forms.Cursors]::Hand
        $toolTip.SetToolTip($notesLogo, ('Notes NONO : prise de notes (clic : ouvrir la fen' + [char]234 + 'tre)'))
        $notesLogo.Add_Click({ Start-IhmNotes })
        $logosWidth += $logoGap + $notesWidth
    }
    if ([string]$entry.Title -eq 'Configuration profils' -and (Test-Path -LiteralPath $lunetteLogoPath -PathType Leaf)) {
        # Logo entre le bouton et le Planificateur : les deux tiers de la hauteur du logo Planificateur (30 px), centre sur la ligne du bouton.
        $lunetteHeight = 20
        $loadedLunette = [System.Drawing.Image]::FromFile($lunetteLogoPath)
        $lunetteBitmap = New-Object System.Drawing.Bitmap($loadedLunette)
        $lunetteWidth = [int][Math]::Round($lunetteHeight * $loadedLunette.Width / $loadedLunette.Height)
        $loadedLunette.Dispose()
        $lunetteLogo = New-Object System.Windows.Forms.PictureBox
        $lunetteLogo.Size = New-Object System.Drawing.Size($lunetteWidth, $lunetteHeight)
        $lunetteLogo.SizeMode = [System.Windows.Forms.PictureBoxSizeMode]::Zoom
        $lunetteLogo.BackColor = $form.BackColor
        $lunetteLogo.Image = $lunetteBitmap
        $lunetteLogo.Cursor = [System.Windows.Forms.Cursors]::Hand
        $toolTip.SetToolTip($lunetteLogo, ('Lunette : rappel des lunettes (clic : ouvrir la fen' + [char]234 + 'tre)'))
        $lunetteLogo.Add_Click({ Start-IhmLunette })
        $logosWidth += $logoGap + $lunetteWidth
    }
    if ([string]$entry.Title -eq 'Configuration profils' -and (Test-Path -LiteralPath $planifLogoPath -PathType Leaf)) {
        # Logo a droite du bouton, de meme hauteur (30 px), largeur selon les proportions de l'image.
        $loadedPlanif = [System.Drawing.Image]::FromFile($planifLogoPath)
        $planifBitmap = New-Object System.Drawing.Bitmap($loadedPlanif)
        $logoWidth = [int][Math]::Round(30 * $loadedPlanif.Width / $loadedPlanif.Height)
        $loadedPlanif.Dispose()
        $planifLogo = New-Object System.Windows.Forms.PictureBox
        $planifLogo.Size = New-Object System.Drawing.Size($logoWidth, 30)
        $planifLogo.SizeMode = [System.Windows.Forms.PictureBoxSizeMode]::Zoom
        $planifLogo.BackColor = $form.BackColor
        $planifLogo.Image = $planifBitmap
        $planifLogo.Cursor = [System.Windows.Forms.Cursors]::Hand
        $toolTip.SetToolTip($planifLogo, ('Planificateur : lancements planifi' + [char]233 + 's (clic : ouvrir la fen' + [char]234 + 'tre)'))
        $planifLogo.Add_Click({ Start-IhmPlanificateur })
        $logosWidth += $logoGap + $logoWidth
    }
    if ($logosWidth -gt 0) { $toolWidth = 268 - $logosWidth }

    $button = New-IhmNonoToolButton -Entry $entry -X 2 -Y $y -Width $toolWidth
    [void]$panel.Controls.Add($button)
    $logoX = 2 + $toolWidth + $logoGap
    if ($null -ne $notesLogo) {
        $notesLogo.Location = New-Object System.Drawing.Point($logoX, ($y + [int][Math]::Round((30 - $notesLogo.Height) / 2)))
        [void]$panel.Controls.Add($notesLogo)
        $logoX = $notesLogo.Right + $logoGap
    }
    if ($null -ne $lunetteLogo) {
        $lunetteLogo.Location = New-Object System.Drawing.Point($logoX, ($y + [int][Math]::Round((30 - $lunetteLogo.Height) / 2)))
        [void]$panel.Controls.Add($lunetteLogo)
        $logoX = $lunetteLogo.Right + $logoGap
    }
    if ($null -ne $planifLogo) {
        $planifLogo.Location = New-Object System.Drawing.Point($logoX, $y)
        [void]$panel.Controls.Add($planifLogo)
    }
    $y += 34
    $i++
}

if ($footerEntries.Count -gt 0) {
    if ($y -gt 0) { $y += 10 }
    $gap = 8
    $iconGap = 6
    $iconSize = 30
    $available = 268
    $footerCount = $footerEntries.Count
    $hasPlaniIcon = @($footerEntries | Where-Object { [string]$_.Title -eq 'Maj_Plani' }).Count -gt 0
    $reserved = 0
    if ($hasPlaniIcon) {
        $reserved = $iconGap + $iconSize
    }
    $btnWidth = [int](($available - $reserved - ($gap * ($footerCount - 1))) / $footerCount)
    $x = 2
    $planiButton = $null
    foreach ($footerEntry in @($footerEntries.ToArray())) {
        $button = New-IhmNonoToolButton -Entry $footerEntry -X $x -Y $y -Width $btnWidth
        $button.TextAlign = 'MiddleCenter'
        $button.Padding = New-Object System.Windows.Forms.Padding(0)
        [void]$panel.Controls.Add($button)
        if ([string]$footerEntry.Title -eq 'Maj_Plani') {
            $planiButton = $button
        }
        $x += $btnWidth + $gap
    }

    if ($null -ne $planiButton) {
        $planiIconPath = Join-Path $PSScriptRoot 'IconPlani.png'
        $planiOpen = New-Object System.Windows.Forms.Button
        $planiOpen.Location = New-Object System.Drawing.Point(($planiButton.Right + $iconGap), $planiButton.Top)
        $planiOpen.Size = New-Object System.Drawing.Size($iconSize, $planiButton.Height)
        $planiOpen.FlatStyle = 'Flat'
        $planiOpen.UseVisualStyleBackColor = $false
        $planiOpen.BackColor = [System.Drawing.Color]::FromArgb(244, 244, 244)
        $planiOpen.FlatAppearance.BorderSize = 0
        $planiOpen.FlatAppearance.MouseOverBackColor = [System.Drawing.Color]::FromArgb(235, 235, 235)
        $planiOpen.FlatAppearance.MouseDownBackColor = [System.Drawing.Color]::FromArgb(220, 220, 220)
        $planiOpen.Cursor = [System.Windows.Forms.Cursors]::Hand
        $planiOpen.Text = ''
        if (Test-Path -LiteralPath $planiIconPath -PathType Leaf) {
            $loadedIcon = [System.Drawing.Image]::FromFile($planiIconPath)
            $flatIcon = New-Object System.Drawing.Bitmap($loadedIcon.Width, $loadedIcon.Height, [System.Drawing.Imaging.PixelFormat]::Format32bppArgb)
            $iconGraphics = [System.Drawing.Graphics]::FromImage($flatIcon)
            $iconGraphics.Clear([System.Drawing.Color]::FromArgb(244, 244, 244))
            $iconGraphics.DrawImage($loadedIcon, 0, 0, $flatIcon.Width, $flatIcon.Height)
            $iconGraphics.Dispose()
            $loadedIcon.Dispose()
            $planiOpen.BackgroundImage = $flatIcon
            $planiOpen.BackgroundImageLayout = 'Zoom'
        }
        $toolTip.SetToolTip($planiOpen, 'Ouvrir Plani_prod.html')
        $planiOpen.Add_Click({
            try {
                $htmlPath = Get-PlaniProdHtmlPath
                if (-not (Test-Path -LiteralPath $htmlPath -PathType Leaf)) {
                    [System.Windows.Forms.MessageBox]::Show(
                        ("Plani_prod.html introuvable :`n" + $htmlPath + "`n`nLancez Maj_Plani d'abord."),
                        'IHM_NONO',
                        'OK',
                        'Information') | Out-Null
                    return
                }
                Start-Process -FilePath $htmlPath | Out-Null
            }
            catch {
                [System.Windows.Forms.MessageBox]::Show($_.Exception.Message, 'IHM_NONO', 'OK', 'Error') | Out-Null
            }
        })
        [void]$panel.Controls.Add($planiOpen)
        $planiOpen.BringToFront()
    }
    $y += 34
}

$panel.Height = $y + 4
$barHeight = 5
$barTop = $headerHeight + $panel.Height + 8
$script:TestAppEntry = [PSCustomObject]@{
    Title      = 'Application de test'
    Enabled    = $true
    LaunchKind = 'Sta'
    ScriptPath = (Join-Path $PSScriptRoot 'Test_app\Show-TestApp.ps1')
    Arguments  = @()
}
$testBar = New-Object System.Windows.Forms.Button
$testBar.Text = ''
$testBar.Location = New-Object System.Drawing.Point(0, $barTop)
$testBar.Size = New-Object System.Drawing.Size(300, $barHeight)
$testBar.FlatStyle = 'Flat'
$testBar.BackColor = [System.Drawing.Color]::FromArgb(40, 90, 70)
$testBar.FlatAppearance.BorderSize = 0
$testBar.Cursor = [System.Windows.Forms.Cursors]::Hand
$testBar.Add_Click({ Start-NonoTool -Entry $script:TestAppEntry })
[void]$form.Controls.Add($testBar)
$form.ClientSize = New-Object System.Drawing.Size(300, ($barTop + $barHeight))

    $toggleTimer = New-Object System.Windows.Forms.Timer
    $toggleTimer.Interval = 800
    $toggleTimer.Add_Tick({ Update-IhmToggleButtons })
    $form.Add_FormClosing({
        $toggleTimer.Stop()
        Stop-IhmToggleProcesses
        $toggleTimer.Dispose()
    })
    $toggleTimer.Start()

    $histoToggle = @($script:ToggleButtons) | Select-Object -First 1
    if ($null -ne $histoToggle) {
        $toolTip.SetToolTip($histoToggle, 'Clic : demarrer / arreter Histo_PP')
    }

    $form.Add_Shown({
        $planifConfig = Get-IhmPlanificateurConfig
        if ($null -ne $planifConfig -and $planifConfig.ContainsKey('DemarrageAvecIhm') -and [bool]$planifConfig.DemarrageAvecIhm) {
            Start-IhmPlanificateur -Minimized
        }
    })

    [void]$form.ShowDialog()
}
catch {
    [System.Windows.Forms.MessageBox]::Show(
        $_.Exception.Message,
        'IHM_NONO',
        'OK',
        'Error') | Out-Null
}