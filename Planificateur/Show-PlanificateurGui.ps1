#Requires -Version 5.1
<#
.SYNOPSIS
    Planificateur NONO : lance des programmes a des jours et heures donnes, tant que la fenetre est ouverte.
.DESCRIPTION
    N'utilise pas le Planificateur de taches Windows. La planification est dans _CONFIG\planificateur.ps1.
    Lance par IHM_NONO (au demarrage ou par clic sur le logo), il se ferme avec elle quand aucune tache n'est en cours.
.PARAMETER Minimized
    Demarre reduit dans la barre des taches.
.PARAMETER ParentPid
    Processus parent (IHM_NONO) : le planificateur se ferme quand il a disparu.
.PARAMETER ConfigPath
    Fichier de configuration (defaut : _CONFIG\planificateur.ps1).
#>
param(
    [switch]$Minimized,
    [int]$ParentPid = 0,
    [string]$ConfigPath = ''
)

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$script:WindowTitle = 'Planificateur NONO'
$script:NonoRoot = Split-Path -Parent $PSScriptRoot
if ([string]::IsNullOrWhiteSpace($ConfigPath)) {
    $ConfigPath = Join-Path $script:NonoRoot '_CONFIG\planificateur.ps1'
}
$script:ConfigPath = $ConfigPath
$script:DataDir = Join-Path $script:NonoRoot '_DATA'
$script:StatePath = Join-Path $script:DataDir 'planificateur_etat.json'
$script:LogDir = Join-Path $script:DataDir 'Planificateur'

if (-not ('Nono.PlanifWindow' -as [type])) {
    Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
namespace Nono {
    public static class PlanifWindow {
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

# ---------- Instance unique ----------
$createdNew = $false
$script:Mutex = New-Object System.Threading.Mutex($true, 'Local\Nono_Planificateur', [ref]$createdNew)
if (-not $createdNew) {
    if (-not $Minimized) {
        $existing = Get-Process -Name powershell -ErrorAction SilentlyContinue |
            Where-Object { $_.Id -ne $PID -and $_.MainWindowTitle -like ($script:WindowTitle + '*') } |
            Select-Object -First 1
        if ($null -ne $existing) { [Nono.PlanifWindow]::Reveal($existing.MainWindowHandle) }
    }
    return
}

# ---------- Configuration ----------
$script:DayNames = [ordered]@{
    'lun' = [System.DayOfWeek]::Monday
    'mar' = [System.DayOfWeek]::Tuesday
    'mer' = [System.DayOfWeek]::Wednesday
    'jeu' = [System.DayOfWeek]::Thursday
    'ven' = [System.DayOfWeek]::Friday
    'sam' = [System.DayOfWeek]::Saturday
    'dim' = [System.DayOfWeek]::Sunday
}
$script:ShortDays = @{
    [int][System.DayOfWeek]::Monday = 'Lun'; [int][System.DayOfWeek]::Tuesday = 'Mar'; [int][System.DayOfWeek]::Wednesday = 'Mer'
    [int][System.DayOfWeek]::Thursday = 'Jeu'; [int][System.DayOfWeek]::Friday = 'Ven'; [int][System.DayOfWeek]::Saturday = 'Sam'
    [int][System.DayOfWeek]::Sunday = 'Dim'
}

function Get-PlanifHashValue {
    param($Table, [string]$Key, $Default = $null)
    if ($null -ne $Table -and $Table.ContainsKey($Key) -and $null -ne $Table[$Key]) { return $Table[$Key] }
    return $Default
}

function Import-PlanifConfigFile {
    param([Parameter(Mandatory = $true)][string]$LiteralPath)

    if (-not (Test-Path -LiteralPath $LiteralPath -PathType Leaf)) {
        throw "Configuration introuvable : $LiteralPath"
    }
    $text = [System.IO.File]::ReadAllText([System.IO.Path]::GetFullPath($LiteralPath))
    $result = & ([scriptblock]::Create($text))
    if ($result -isnot [hashtable]) {
        throw "La configuration n'a pas renvoye de table : $LiteralPath"
    }
    return $result
}

function ConvertTo-PlanifTask {
    param([hashtable]$Raw, [System.Collections.Generic.List[string]]$Problems)

    $id = [string](Get-PlanifHashValue $Raw 'Id' '')
    if ([string]::IsNullOrWhiteSpace($id)) { [void]$Problems.Add('Tache sans Id ignoree.'); return $null }
    $nom = [string](Get-PlanifHashValue $Raw 'Nom' $id)

    $days = New-Object System.Collections.Generic.List[int]
    $joursRaw = Get-PlanifHashValue $Raw 'Jours' 'Tous'
    foreach ($item in @($joursRaw)) {
        $key = ([string]$item).Trim().ToLowerInvariant()
        if ($key -eq 'tous' -or $key -eq 'tous les jours') {
            foreach ($d in $script:DayNames.Values) { if (-not $days.Contains([int]$d)) { $days.Add([int]$d) } }
        }
        elseif ($key.Length -ge 3 -and $script:DayNames.Contains($key.Substring(0, 3))) {
            $d = [int]$script:DayNames[$key.Substring(0, 3)]
            if (-not $days.Contains($d)) { $days.Add($d) }
        }
        else {
            [void]$Problems.Add("Tache $id : jour inconnu '$item'.")
        }
    }
    $times = New-Object System.Collections.Generic.List[timespan]
    foreach ($item in @((Get-PlanifHashValue $Raw 'Heures' @()))) {
        $parsed = [timespan]::Zero
        if ([timespan]::TryParseExact(([string]$item).Trim(), 'h\:mm', [cultureinfo]::InvariantCulture, [ref]$parsed) -or
            [timespan]::TryParseExact(([string]$item).Trim(), 'hh\:mm', [cultureinfo]::InvariantCulture, [ref]$parsed)) {
            if (-not $times.Contains($parsed)) { $times.Add($parsed) }
        }
        else {
            [void]$Problems.Add("Tache $id : heure invalide '$item' (format HH:mm).")
        }
    }
    $times.Sort()

    $scriptPath = [string](Get-PlanifHashValue $Raw 'Script' '')
    if ([string]::IsNullOrWhiteSpace($scriptPath)) { [void]$Problems.Add("Tache $id : Script manquant."); return $null }
    if (-not [System.IO.Path]::IsPathRooted($scriptPath)) { $scriptPath = Join-Path $script:NonoRoot $scriptPath }

    $dayList = @($days.ToArray() | Sort-Object { (([int]$_ + 6) % 7) })
    $joursTexte = 'Tous les jours'
    if ($dayList.Count -ne 7) { $joursTexte = (@($dayList | ForEach-Object { $script:ShortDays[[int]$_] }) -join ' ') }
    if ($dayList.Count -eq 0) { $joursTexte = '-' }

    return [pscustomobject]@{
        Id                 = $id
        Nom                = $nom
        Actif              = [bool](Get-PlanifHashValue $Raw 'Actif' $true)
        Jours              = $dayList
        JoursTexte         = $joursTexte
        Heures             = @($times.ToArray())
        HeuresTexte        = (@($times.ToArray() | ForEach-Object { $_.ToString('hh\:mm') }) -join ' ')
        Script             = $scriptPath
        Arguments          = @(@((Get-PlanifHashValue $Raw 'Arguments' @())) | ForEach-Object { [string]$_ })
        SuccesCodes        = @(@((Get-PlanifHashValue $Raw 'SuccesCodes' @(0))) | ForEach-Object { [int]$_ })
        AvertissementCodes = @(@((Get-PlanifHashValue $Raw 'AvertissementCodes' @())) | ForEach-Object { [int]$_ })
        SuccesTexte        = [string](Get-PlanifHashValue $Raw 'SuccesTexte' '')
        DureeMaxMinutes    = [int](Get-PlanifHashValue $Raw 'DureeMaxMinutes' 120)
    }
}

function Read-PlanifConfig {
    $table = Import-PlanifConfigFile -LiteralPath $script:ConfigPath
    $problems = New-Object System.Collections.Generic.List[string]
    $tasks = New-Object System.Collections.Generic.List[object]
    foreach ($raw in @((Get-PlanifHashValue $table 'Taches' @()))) {
        if ($raw -isnot [hashtable]) { continue }
        $task = ConvertTo-PlanifTask -Raw $raw -Problems $problems
        if ($null -eq $task) { continue }
        if (@($tasks | Where-Object { $_.Id -eq $task.Id }).Count -gt 0) {
            [void]$problems.Add("Tache $($task.Id) en double ignoree.")
            continue
        }
        $tasks.Add($task)
    }
    $script:Tasks = @($tasks.ToArray())
    $script:RattrapageMinutes = [int](Get-PlanifHashValue $table 'RattrapageMinutes' 60)
    $script:ConfigStamp = (Get-Item -LiteralPath $script:ConfigPath).LastWriteTimeUtc
    return $problems
}

# ---------- Etat memorise ----------
$script:State = @{}

function Read-PlanifState {
    $script:State = @{}
    if (-not (Test-Path -LiteralPath $script:StatePath -PathType Leaf)) { return }
    try {
        $json = [System.IO.File]::ReadAllText($script:StatePath) | ConvertFrom-Json
        foreach ($prop in $json.PSObject.Properties) {
            $entry = @{}
            foreach ($inner in $prop.Value.PSObject.Properties) { $entry[$inner.Name] = $inner.Value }
            $script:State[$prop.Name] = $entry
        }
    }
    catch {
        $script:State = @{}
    }
}

function Save-PlanifState {
    try {
        if (-not (Test-Path -LiteralPath $script:DataDir -PathType Container)) {
            New-Item -ItemType Directory -Path $script:DataDir -Force | Out-Null
        }
        $json = $script:State | ConvertTo-Json -Depth 4
        [System.IO.File]::WriteAllText($script:StatePath, $json, (New-Object System.Text.UTF8Encoding($false)))
    }
    catch {
        Write-PlanifLog -Text ('AVERTISSEMENT : etat non enregistre : ' + $_.Exception.Message) -Color ([System.Drawing.Color]::DarkGoldenrod)
    }
}

function Get-PlanifStateEntry {
    param([string]$Id)
    if (-not $script:State.ContainsKey($Id)) { $script:State[$Id] = @{} }
    return $script:State[$Id]
}

function Get-PlanifStateValue {
    param([string]$Id, [string]$Key, $Default = $null)
    if ($script:State.ContainsKey($Id) -and $script:State[$Id].ContainsKey($Key) -and $null -ne $script:State[$Id][$Key]) {
        return $script:State[$Id][$Key]
    }
    return $Default
}

# ---------- Journal ----------
$script:LogBox = $null
$script:TimeFormat = 'yyyy-MM-dd HH:mm'

function Write-PlanifLogFile {
    param([string]$Line, [string]$Name = '')
    try {
        if (-not (Test-Path -LiteralPath $script:LogDir -PathType Container)) {
            New-Item -ItemType Directory -Path $script:LogDir -Force | Out-Null
        }
        if ([string]::IsNullOrWhiteSpace($Name)) { $Name = 'Planificateur_' + (Get-Date).ToString('yyyyMMdd') + '.log' }
        [System.IO.File]::AppendAllText((Join-Path $script:LogDir $Name), $Line + [Environment]::NewLine, (New-Object System.Text.UTF8Encoding($true)))
    }
    catch { }
}

function Write-PlanifLog {
    param(
        [AllowEmptyString()][string]$Text = '',
        [System.Drawing.Color]$Color = [System.Drawing.Color]::Black,
        [switch]$NoFile
    )

    $line = (Get-Date).ToString('HH:mm:ss') + '  ' + $Text
    if (-not $NoFile) { Write-PlanifLogFile -Line ((Get-Date).ToString('yyyy-MM-dd HH:mm:ss') + '  ' + $Text) }
    $box = $script:LogBox
    if ($null -eq $box -or $box.IsDisposed) { return }
    if ($box.TextLength -gt 400000) {
        $box.Select(0, 200000)
        $box.SelectedText = ''
    }
    $box.SelectionStart = $box.TextLength
    $box.SelectionLength = 0
    $box.SelectionColor = $Color
    $box.AppendText($line + [Environment]::NewLine)
    $box.SelectionStart = $box.TextLength
    $box.ScrollToCaret()
}

# ---------- Calcul des creneaux ----------
function Get-PlanifLatestSlot {
    param($Task, [datetime]$Now)
    if (@($Task.Heures).Count -eq 0) { return $null }
    for ($back = 0; $back -le 7; $back++) {
        $day = $Now.Date.AddDays(-$back)
        if (@($Task.Jours) -notcontains [int]$day.DayOfWeek) { continue }
        foreach ($time in @($Task.Heures | Sort-Object -Descending)) {
            $slot = $day.Add($time)
            if ($slot -le $Now) { return $slot }
        }
    }
    return $null
}

function Get-PlanifNextSlot {
    param($Task, [datetime]$Now)
    if (@($Task.Heures).Count -eq 0) { return $null }
    for ($ahead = 0; $ahead -le 8; $ahead++) {
        $day = $Now.Date.AddDays($ahead)
        if (@($Task.Jours) -notcontains [int]$day.DayOfWeek) { continue }
        foreach ($time in @($Task.Heures | Sort-Object)) {
            $slot = $day.Add($time)
            if ($slot -gt $Now) { return $slot }
        }
    }
    return $null
}

function Test-PlanifTaskEnabled {
    param($Task)
    if (-not $Task.Actif) { return $false }
    return (-not [bool](Get-PlanifStateValue -Id $Task.Id -Key 'Desactive' -Default $false))
}

# ---------- Execution ----------
$script:Queue = New-Object System.Collections.Generic.List[object]
$script:Running = $null
$script:OemEncoding = [System.Text.Encoding]::GetEncoding([System.Globalization.CultureInfo]::CurrentCulture.TextInfo.OEMCodePage)

function Add-PlanifToQueue {
    param($Task, [string]$Reason)

    $already = ($null -ne $script:Running -and $script:Running.Task.Id -eq $Task.Id) -or
        (@($script:Queue | Where-Object { $_.Task.Id -eq $Task.Id }).Count -gt 0)
    if ($already) {
        Write-PlanifLog -Text ($Task.Nom + ' : deja en cours ou en attente, lancement ignore (' + $Reason + ').') -Color ([System.Drawing.Color]::DarkGoldenrod)
        return $false
    }
    $script:Queue.Add(@{ Task = $Task; Reason = $Reason })
    if ($null -ne $script:Running) {
        Write-PlanifLog -Text ($Task.Nom + ' : mis en attente (' + $Reason + '), apres ' + $script:Running.Task.Nom + '.') -Color ([System.Drawing.Color]::DarkSlateGray)
    }
    return $true
}

function Quote-PlanifArgument {
    param([string]$Value)
    if ($Value -match '[\s"]') { return '"' + ($Value -replace '"', '\"') + '"' }
    return $Value
}

function Start-PlanifTask {
    param($Item)

    $task = $Item.Task
    $runStamp = (Get-Date).ToString('yyyyMMdd_HHmmss')
    $logName = $task.Id + '_' + $runStamp + '.log'
    Write-PlanifLog -Text ('=== ' + $task.Nom + ' : demarrage (' + $Item.Reason + ') ===') -Color ([System.Drawing.Color]::DarkBlue)
    $entry = Get-PlanifStateEntry -Id $task.Id
    $entry['LastStart'] = (Get-Date).ToString($script:TimeFormat)
    $entry['LastResult'] = 'En cours'
    Save-PlanifState

    if (-not (Test-Path -LiteralPath $task.Script -PathType Leaf)) {
        Complete-PlanifRun -Run @{ Task = $task; LogName = $logName; Stopwatch = [System.Diagnostics.Stopwatch]::StartNew() } -Result 'Echec : script introuvable' -Failed
        Write-PlanifLog -Text ('Script introuvable : ' + $task.Script) -Color ([System.Drawing.Color]::Firebrick)
        return
    }

    $arguments = @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-STA', '-File', ('"' + $task.Script + '"'))
    foreach ($argument in @($task.Arguments)) { $arguments += (Quote-PlanifArgument -Value $argument) }
    $psi = New-Object System.Diagnostics.ProcessStartInfo
    $psi.FileName = 'powershell.exe'
    $psi.Arguments = ($arguments -join ' ')
    $psi.WorkingDirectory = Split-Path -Parent $task.Script
    $psi.UseShellExecute = $false
    $psi.CreateNoWindow = $true
    $psi.RedirectStandardOutput = $true
    $psi.RedirectStandardError = $true
    $psi.StandardOutputEncoding = $script:OemEncoding
    $psi.StandardErrorEncoding = $script:OemEncoding

    $run = @{
        Task        = $task
        Reason      = $Item.Reason
        LogName     = $logName
        Stopwatch   = [System.Diagnostics.Stopwatch]::StartNew()
        Process     = $null
        OutTask     = $null
        ErrTask     = $null
        SuccessSeen = $false
        ExitedAt    = $null
        Lines       = 0
    }
    try {
        $process = [System.Diagnostics.Process]::Start($psi)
        $run.Process = $process
        $run.OutTask = $process.StandardOutput.ReadLineAsync()
        $run.ErrTask = $process.StandardError.ReadLineAsync()
        $script:Running = $run
    }
    catch {
        Write-PlanifLog -Text ('Lancement impossible : ' + $_.Exception.Message) -Color ([System.Drawing.Color]::Firebrick)
        Complete-PlanifRun -Run $run -Result 'Echec : lancement impossible' -Failed
    }
}

function Receive-PlanifOutput {
    param($Run)

    foreach ($stream in 'Out', 'Err') {
        $key = $stream + 'Task'
        for ($n = 0; $n -lt 300; $n++) {
            $pending = $Run[$key]
            if ($null -eq $pending -or -not $pending.IsCompleted) { break }
            $line = $null
            try { $line = $pending.Result } catch { $line = $null }
            if ($null -eq $line) { $Run[$key] = $null; break }
            $Run.Lines++
            Write-PlanifLogFile -Line $line -Name $Run.LogName
            $color = [System.Drawing.Color]::FromArgb(60, 60, 60)
            if ($stream -eq 'Err') { $color = [System.Drawing.Color]::Firebrick }
            elseif ($line -match 'AVERTISSEMENT|WARNING') { $color = [System.Drawing.Color]::DarkGoldenrod }
            if (-not [string]::IsNullOrWhiteSpace($Run.Task.SuccesTexte) -and $line.Trim() -eq $Run.Task.SuccesTexte) { $Run.SuccessSeen = $true }
            Write-PlanifLog -Text ('   ' + $line) -Color $color -NoFile
            try {
                if ($stream -eq 'Out') { $Run[$key] = $Run.Process.StandardOutput.ReadLineAsync() }
                else { $Run[$key] = $Run.Process.StandardError.ReadLineAsync() }
            }
            catch { $Run[$key] = $null; break }
        }
    }
}

function Complete-PlanifRun {
    param($Run, [string]$Result, [switch]$Failed)

    $task = $Run.Task
    $elapsed = $Run.Stopwatch.Elapsed
    $duration = '{0:00}:{1:00}:{2:00}' -f [int][Math]::Floor($elapsed.TotalHours), $elapsed.Minutes, $elapsed.Seconds
    $entry = Get-PlanifStateEntry -Id $task.Id
    $entry['LastEnd'] = (Get-Date).ToString($script:TimeFormat)
    $entry['LastResult'] = $Result
    $entry['LastDuration'] = $duration
    Save-PlanifState
    $color = [System.Drawing.Color]::DarkGreen
    if ($Failed) { $color = [System.Drawing.Color]::Firebrick }
    elseif ($Result -like 'Avertissements*') { $color = [System.Drawing.Color]::DarkGoldenrod }
    Write-PlanifLog -Text ('=== ' + $task.Nom + ' : ' + $Result + ' (duree ' + $duration + ') ===') -Color $color
    if ($null -ne $script:Running -and $script:Running.Task.Id -eq $task.Id) { $script:Running = $null }
}

function Stop-PlanifProcessTree {
    param($Process)
    try { & taskkill.exe /PID $Process.Id /T /F 2>&1 | Out-Null } catch { }
}

function Update-PlanifRunning {
    $run = $script:Running
    if ($null -eq $run) { return }
    Receive-PlanifOutput -Run $run
    $process = $run.Process

    $exited = $false
    try { $exited = $process.HasExited } catch { $exited = $true }
    if (-not $exited) {
        if ($run.Stopwatch.Elapsed.TotalMinutes -gt $run.Task.DureeMaxMinutes) {
            Write-PlanifLog -Text ('Duree maximale depassee (' + $run.Task.DureeMaxMinutes + ' min) : arret de la tache.') -Color ([System.Drawing.Color]::Firebrick)
            Stop-PlanifProcessTree -Process $process
            Complete-PlanifRun -Run $run -Result 'Echec : duree maximale depassee' -Failed
        }
        return
    }
    if ($null -eq $run.ExitedAt) { $run.ExitedAt = Get-Date }
    $drained = ($null -eq $run.OutTask -and $null -eq $run.ErrTask)
    if (-not $drained -and ((Get-Date) - $run.ExitedAt).TotalSeconds -lt 5) { return }

    $code = 0
    try { $code = [int]$process.ExitCode } catch { $code = -1 }
    try { $process.Dispose() } catch { }
    $task = $run.Task
    if (@($task.AvertissementCodes) -contains $code) {
        Complete-PlanifRun -Run $run -Result ('Avertissements (code ' + $code + ')')
    }
    elseif (@($task.SuccesCodes) -notcontains $code) {
        Complete-PlanifRun -Run $run -Result ('Echec (code ' + $code + ')') -Failed
    }
    elseif (-not [string]::IsNullOrWhiteSpace($task.SuccesTexte) -and -not $run.SuccessSeen) {
        Complete-PlanifRun -Run $run -Result 'Echec : fin normale non confirmee' -Failed
    }
    else {
        Complete-PlanifRun -Run $run -Result 'OK'
    }
}

function Start-PlanifNextInQueue {
    if ($null -ne $script:Running -or $script:Queue.Count -eq 0) { return }
    $item = $script:Queue[0]
    $script:Queue.RemoveAt(0)
    Start-PlanifTask -Item $item
}

function Test-PlanifSchedule {
    $now = Get-Date
    foreach ($task in @($script:Tasks)) {
        if (-not (Test-PlanifTaskEnabled -Task $task)) { continue }
        $slot = Get-PlanifLatestSlot -Task $task -Now $now
        if ($null -eq $slot) { continue }
        $lastText = [string](Get-PlanifStateValue -Id $task.Id -Key 'LastSlot' -Default '')
        $last = [datetime]::MinValue
        if (-not [string]::IsNullOrWhiteSpace($lastText)) {
            [void][datetime]::TryParseExact($lastText, $script:TimeFormat, [cultureinfo]::InvariantCulture, [System.Globalization.DateTimeStyles]::None, [ref]$last)
        }
        if ($slot -le $last) { continue }
        if (($now - $slot).TotalMinutes -gt $script:RattrapageMinutes) { continue }
        $entry = Get-PlanifStateEntry -Id $task.Id
        $entry['LastSlot'] = $slot.ToString($script:TimeFormat)
        Save-PlanifState
        $late = ''
        if (($now - $slot).TotalMinutes -ge 2) { $late = ', rattrapage de ' + [int]($now - $slot).TotalMinutes + ' min' }
        [void](Add-PlanifToQueue -Task $task -Reason ('planifie a ' + $slot.ToString('HH:mm') + $late))
    }
}

# ---------- Interface ----------
Read-PlanifState
$configProblems = $null
$configError = ''
try { $configProblems = Read-PlanifConfig }
catch {
    $script:Tasks = @()
    $script:RattrapageMinutes = 60
    $script:ConfigStamp = [datetime]::MinValue
    $configError = $_.Exception.Message
    $configProblems = New-Object System.Collections.Generic.List[string]
}

$form = New-Object System.Windows.Forms.Form
$form.Text = $script:WindowTitle
$form.StartPosition = 'CenterScreen'
$form.ClientSize = New-Object System.Drawing.Size(840, 580)
$form.MinimumSize = New-Object System.Drawing.Size(700, 460)
$form.Font = New-Object System.Drawing.Font('Segoe UI', 9)
$form.BackColor = [System.Drawing.Color]::White
$iconPath = Join-Path $script:NonoRoot 'IHM_NONO\nono bleu.ico'
if (Test-Path -LiteralPath $iconPath -PathType Leaf) { $form.Icon = New-Object System.Drawing.Icon($iconPath) }

$title = New-Object System.Windows.Forms.Label
$title.Text = 'Tâches planifiées'
$title.AutoSize = $true
$title.Font = New-Object System.Drawing.Font('Segoe UI Semibold', 10)
$title.Location = New-Object System.Drawing.Point(16, 12)
[void]$form.Controls.Add($title)

$list = New-Object System.Windows.Forms.ListView
$list.View = 'Details'
$list.FullRowSelect = $true
$list.CheckBoxes = $true
$list.HideSelection = $false
$list.MultiSelect = $false
$list.GridLines = $true
$list.Location = New-Object System.Drawing.Point(16, 38)
$list.Size = New-Object System.Drawing.Size(808, 150)
$list.Anchor = 'Top, Left, Right'
foreach ($column in @(@('Tâche', 185), @('Jours', 100), @('Heures', 85), @('Prochain lancement', 125), @('Dernier lancement', 105), @('Résultat', 205))) {
    [void]$list.Columns.Add($column[0], $column[1])
}
[void]$form.Controls.Add($list)

function New-PlanifButton {
    param([string]$Text, [int]$X, [int]$Width)
    $button = New-Object System.Windows.Forms.Button
    $button.Text = $Text
    $button.Location = New-Object System.Drawing.Point($X, 198)
    $button.Size = New-Object System.Drawing.Size($Width, 28)
    $button.FlatStyle = 'Flat'
    $button.BackColor = [System.Drawing.Color]::FromArgb(244, 244, 244)
    $button.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(120, 160, 130)
    $button.Anchor = 'Top, Left'
    [void]$form.Controls.Add($button)
    return $button
}
$runButton = New-PlanifButton -Text 'Lancer maintenant' -X 16 -Width 140
$reloadButton = New-PlanifButton -Text 'Recharger la configuration' -X 164 -Width 180
$configButton = New-PlanifButton -Text 'Ouvrir la configuration' -X 352 -Width 160
$logsButton = New-PlanifButton -Text 'Dossier des journaux' -X 520 -Width 150

$statusLabel = New-Object System.Windows.Forms.Label
$statusLabel.AutoSize = $false
$statusLabel.Location = New-Object System.Drawing.Point(16, 236)
$statusLabel.Size = New-Object System.Drawing.Size(808, 20)
$statusLabel.Anchor = 'Top, Left, Right'
$statusLabel.ForeColor = [System.Drawing.Color]::FromArgb(40, 90, 70)
[void]$form.Controls.Add($statusLabel)

$logBox = New-Object System.Windows.Forms.RichTextBox
$logBox.ReadOnly = $true
$logBox.Location = New-Object System.Drawing.Point(16, 260)
$logBox.Size = New-Object System.Drawing.Size(808, 304)
$logBox.Anchor = 'Top, Bottom, Left, Right'
$logBox.Font = New-Object System.Drawing.Font('Consolas', 9)
$logBox.BackColor = [System.Drawing.Color]::White
$logBox.BorderStyle = 'FixedSingle'
$script:LogBox = $logBox
[void]$form.Controls.Add($logBox)

$script:Refreshing = $false
function Update-PlanifList {
    $script:Refreshing = $true
    try {
        $selectedId = ''
        if ($list.SelectedItems.Count -gt 0) { $selectedId = [string]$list.SelectedItems[0].Tag }
        $list.BeginUpdate()
        $list.Items.Clear()
        $now = Get-Date
        foreach ($task in @($script:Tasks)) {
            $enabled = Test-PlanifTaskEnabled -Task $task
            $next = ''
            if ($enabled) {
                $nextSlot = Get-PlanifNextSlot -Task $task -Now $now
                if ($null -ne $nextSlot) { $next = $nextSlot.ToString('ddd dd/MM HH:mm', [cultureinfo]::GetCultureInfo('fr-FR')) }
            }
            else { $next = '(desactive)' }
            $lastStart = [string](Get-PlanifStateValue -Id $task.Id -Key 'LastStart' -Default '')
            if ($lastStart.Length -ge 16) {
                $parsed = [datetime]::MinValue
                if ([datetime]::TryParseExact($lastStart, $script:TimeFormat, [cultureinfo]::InvariantCulture, [System.Globalization.DateTimeStyles]::None, [ref]$parsed)) {
                    $lastStart = $parsed.ToString('dd/MM HH:mm')
                }
            }
            $result = [string](Get-PlanifStateValue -Id $task.Id -Key 'LastResult' -Default '')
            $duration = [string](Get-PlanifStateValue -Id $task.Id -Key 'LastDuration' -Default '')
            if ($result -ne '' -and $duration -ne '' -and $result -ne 'En cours') { $result = $result + ' (' + $duration + ')' }
            if ($null -ne $script:Running -and $script:Running.Task.Id -eq $task.Id) { $result = 'En cours' }
            elseif (@($script:Queue | Where-Object { $_.Task.Id -eq $task.Id }).Count -gt 0) { $result = 'En attente' }
            $item = New-Object System.Windows.Forms.ListViewItem($task.Nom)
            [void]$item.SubItems.Add($task.JoursTexte)
            [void]$item.SubItems.Add($task.HeuresTexte)
            [void]$item.SubItems.Add($next)
            [void]$item.SubItems.Add($lastStart)
            [void]$item.SubItems.Add($result)
            $item.UseItemStyleForSubItems = $false
            $item.Tag = $task.Id
            $item.Checked = $enabled
            if ($result -like 'Echec*') { $item.SubItems[5].ForeColor = [System.Drawing.Color]::Firebrick }
            elseif ($result -like 'Avertissements*') { $item.SubItems[5].ForeColor = [System.Drawing.Color]::DarkGoldenrod }
            elseif ($result -like 'OK*') { $item.SubItems[5].ForeColor = [System.Drawing.Color]::DarkGreen }
            [void]$list.Items.Add($item)
            if ($task.Id -eq $selectedId) { $item.Selected = $true }
        }
        $list.EndUpdate()
    }
    finally {
        $script:Refreshing = $false
    }

    if ($null -ne $script:Running) {
        $since = [int]$script:Running.Stopwatch.Elapsed.TotalSeconds
        $statusLabel.Text = ('En cours : ' + $script:Running.Task.Nom + ' (depuis ' + [timespan]::FromSeconds($since).ToString('hh\:mm\:ss') + '). File d''attente : ' + $script:Queue.Count)
    }
    elseif ($script:ExitWhenIdle) {
        $statusLabel.Text = 'Fermeture en cours...'
    }
    else {
        $statusLabel.Text = 'Aucune tâche en cours. La planification reste active tant que cette fenêtre est ouverte (réduisez-la, ne la fermez pas).'
    }
}

$list.Add_ItemChecked({
    param($sender, $eventArgs)
    if ($script:Refreshing) { return }
    $id = [string]$eventArgs.Item.Tag
    $entry = Get-PlanifStateEntry -Id $id
    $entry['Desactive'] = (-not $eventArgs.Item.Checked)
    Save-PlanifState
    $taskName = $eventArgs.Item.Text
    $text = if ($eventArgs.Item.Checked) { 'activee' } else { 'desactivee' }
    Write-PlanifLog -Text ('Tache ' + $taskName + ' ' + $text + '.') -Color ([System.Drawing.Color]::DarkSlateGray)
})

function Invoke-PlanifReload {
    param([switch]$Auto)
    try {
        $problems = Read-PlanifConfig
        $suffix = ''
        if ($Auto) { $suffix = ' (fichier modifie)' }
        Write-PlanifLog -Text ('Configuration rechargee' + $suffix + ' : ' + @($script:Tasks).Count + ' tache(s).') -Color ([System.Drawing.Color]::DarkSlateGray)
        foreach ($problem in $problems) { Write-PlanifLog -Text ('AVERTISSEMENT : ' + $problem) -Color ([System.Drawing.Color]::DarkGoldenrod) }
    }
    catch {
        $script:ConfigStamp = (Get-Item -LiteralPath $script:ConfigPath -ErrorAction SilentlyContinue).LastWriteTimeUtc
        Write-PlanifLog -Text ('Configuration illisible, ancienne planification conservee : ' + $_.Exception.Message) -Color ([System.Drawing.Color]::Firebrick)
    }
    Update-PlanifList
}

$runButton.Add_Click({
    if ($list.SelectedItems.Count -eq 0) {
        [System.Windows.Forms.MessageBox]::Show('Selectionnez une tache.', $script:WindowTitle, 'OK', 'Information') | Out-Null
        return
    }
    $id = [string]$list.SelectedItems[0].Tag
    $task = @($script:Tasks | Where-Object { $_.Id -eq $id }) | Select-Object -First 1
    if ($null -eq $task) { return }
    [void](Add-PlanifToQueue -Task $task -Reason 'lancement manuel')
    Start-PlanifNextInQueue
    Update-PlanifList
})
$reloadButton.Add_Click({ Invoke-PlanifReload })
$configButton.Add_Click({
    try { Start-Process -FilePath $script:ConfigPath | Out-Null }
    catch { [System.Windows.Forms.MessageBox]::Show($_.Exception.Message, $script:WindowTitle, 'OK', 'Error') | Out-Null }
})
$logsButton.Add_Click({
    try {
        if (-not (Test-Path -LiteralPath $script:LogDir -PathType Container)) { New-Item -ItemType Directory -Path $script:LogDir -Force | Out-Null }
        Start-Process -FilePath $script:LogDir | Out-Null
    }
    catch { [System.Windows.Forms.MessageBox]::Show($_.Exception.Message, $script:WindowTitle, 'OK', 'Error') | Out-Null }
})

$script:ExitWhenIdle = $false
$script:ForceClose = $false
$script:LastScheduleCheck = [datetime]::MinValue
$script:LastListRefresh = [datetime]::MinValue

$form.Add_FormClosing({
    param($sender, $eventArgs)
    if ($script:ForceClose -or $eventArgs.CloseReason -ne [System.Windows.Forms.CloseReason]::UserClosing) { return }
    $answer = [System.Windows.Forms.MessageBox]::Show(
        "Fermer le Planificateur ?`nLes lancements planifiés ne seront plus effectués.",
        $script:WindowTitle, 'YesNo', 'Question')
    if ($answer -ne [System.Windows.Forms.DialogResult]::Yes) { $eventArgs.Cancel = $true; return }
    if ($null -ne $script:Running) {
        $eventArgs.Cancel = $true
        $script:ExitWhenIdle = $true
        $script:Queue.Clear()
        $form.WindowState = 'Minimized'
        Write-PlanifLog -Text ('Fermeture demandee : arret apres la fin de ' + $script:Running.Task.Nom + '.') -Color ([System.Drawing.Color]::DarkGoldenrod)
    }
})

$timer = New-Object System.Windows.Forms.Timer
$timer.Interval = 500
$timer.Add_Tick({
    try {
        $now = Get-Date
        Update-PlanifRunning
        if ($script:ExitWhenIdle) {
            if ($null -eq $script:Running) {
                $script:ForceClose = $true
                $timer.Stop()
                $form.Close()
            }
            return
        }
        if ($null -eq $script:Running) { Start-PlanifNextInQueue }

        if (($now - $script:LastScheduleCheck).TotalSeconds -ge 15) {
            $script:LastScheduleCheck = $now
            if ($ParentPid -gt 0) {
                $parentAlive = $true
                try { [void][System.Diagnostics.Process]::GetProcessById($ParentPid) } catch { $parentAlive = $false }
                if (-not $parentAlive) {
                    Write-PlanifLog -Text 'IHM_NONO est fermee : arret du Planificateur.' -Color ([System.Drawing.Color]::DarkSlateGray)
                    $script:ExitWhenIdle = $true
                    $script:Queue.Clear()
                    return
                }
            }
            try {
                $stamp = (Get-Item -LiteralPath $script:ConfigPath -ErrorAction Stop).LastWriteTimeUtc
                if ($stamp -ne $script:ConfigStamp) { Invoke-PlanifReload -Auto }
            }
            catch { }
            Test-PlanifSchedule
            if ($null -eq $script:Running) { Start-PlanifNextInQueue }
        }
        if (($now - $script:LastListRefresh).TotalSeconds -ge 2) {
            $script:LastListRefresh = $now
            Update-PlanifList
        }
    }
    catch {
        Write-PlanifLog -Text ('ERREUR : ' + $_.Exception.Message) -Color ([System.Drawing.Color]::Firebrick)
    }
})

$form.Add_Shown({
    Write-PlanifLog -Text ('Planificateur demarre. Rattrapage : ' + $script:RattrapageMinutes + ' min. Configuration : ' + $script:ConfigPath) -Color ([System.Drawing.Color]::DarkBlue)
    if ($configError -ne '') { Write-PlanifLog -Text ('ERREUR configuration : ' + $configError) -Color ([System.Drawing.Color]::Firebrick) }
    foreach ($problem in $configProblems) { Write-PlanifLog -Text ('AVERTISSEMENT : ' + $problem) -Color ([System.Drawing.Color]::DarkGoldenrod) }
    foreach ($task in @($script:Tasks)) {
        Write-PlanifLog -Text ('  ' + $task.Nom + ' : ' + $task.JoursTexte + ' a ' + $task.HeuresTexte) -Color ([System.Drawing.Color]::DarkSlateGray)
    }
    # Menage des journaux de plus de 30 jours.
    try {
        if (Test-Path -LiteralPath $script:LogDir -PathType Container) {
            Get-ChildItem -LiteralPath $script:LogDir -Filter '*.log' -File |
                Where-Object { $_.LastWriteTime -lt (Get-Date).AddDays(-30) } |
                ForEach-Object { Remove-Item -LiteralPath $_.FullName -Force -ErrorAction SilentlyContinue }
        }
    }
    catch { }
    $script:LastScheduleCheck = Get-Date
    Test-PlanifSchedule
    Start-PlanifNextInQueue
    Update-PlanifList
    $timer.Start()
})

if ($Minimized) { $form.WindowState = 'Minimized' }
try {
    [System.Windows.Forms.Application]::Run($form)
}
finally {
    $timer.Dispose()
    $form.Dispose()
    try { $script:Mutex.ReleaseMutex() } catch { }
    $script:Mutex.Dispose()
}
