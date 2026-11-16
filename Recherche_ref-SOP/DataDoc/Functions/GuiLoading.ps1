#Requires -Version 5.1
<#
.SYNOPSIS
    Fenetre DataDoc immediate avec sablier pendant l'initialisation.
#>

function New-DataDocLoadingUi {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Title,
        [int]$Width = 900,
        [int]$Height = 560,
        [string]$IconPath = ''
    )

    Add-Type -AssemblyName System.Windows.Forms
    Add-Type -AssemblyName System.Drawing
    [System.Windows.Forms.Application]::EnableVisualStyles()

    $form = New-Object System.Windows.Forms.Form
    $form.Text = $Title
    $form.StartPosition = 'CenterScreen'
    $form.Size = New-Object System.Drawing.Size($Width, $Height)
    $form.MinimizeBox = $true
    $form.MaximizeBox = $true
    $form.UseWaitCursor = $true
    $form.Cursor = [System.Windows.Forms.Cursors]::WaitCursor

    if (-not [string]::IsNullOrWhiteSpace($IconPath) -and (Test-Path -LiteralPath $IconPath -PathType Leaf)) {
        Set-DataDocFormIcon -Form $form -IconPath $IconPath
    }

    $overlay = New-Object System.Windows.Forms.Panel
    $overlay.Dock = 'Fill'
    $overlay.BackColor = [System.Drawing.Color]::White
    $overlay.Cursor = [System.Windows.Forms.Cursors]::WaitCursor

    $label = New-Object System.Windows.Forms.Label
    $label.Dock = 'Fill'
    $label.TextAlign = [System.Drawing.ContentAlignment]::MiddleCenter
    $label.Font = New-Object System.Drawing.Font('Segoe UI', 12)
    $label.ForeColor = [System.Drawing.Color]::FromArgb(70, 70, 80)
    $label.Text = 'Chargement en cours...'
    $label.Cursor = [System.Windows.Forms.Cursors]::WaitCursor
    [void]$overlay.Controls.Add($label)
    [void]$form.Controls.Add($overlay)

    $ctx = [PSCustomObject]@{
        Form      = $form
        Overlay   = $overlay
        Label     = $label
        Ready     = $false
        Cancelled = $false
    }

    $form.Tag = $ctx
    $form.Add_FormClosing({
        $state = $this.Tag
        if ($null -ne $state -and $state.PSObject.Properties['Ready'] -and -not $state.Ready) {
            $state.Cancelled = $true
        }
    })

    return $ctx
}

function Test-DataDocLoadingUiOpen {
    param($Context)

    return ($null -ne $Context -and -not $Context.Form.IsDisposed -and -not $Context.Cancelled)
}

function Show-DataDocLoadingUi {
    param($Context)

    if (-not (Test-DataDocLoadingUiOpen -Context $Context)) {
        return
    }

    $Context.Form.Show()
    $Context.Form.Activate()
    $Context.Form.Refresh()
    [System.Windows.Forms.Application]::DoEvents()
}

function Update-DataDocLoadingUi {
    param(
        $Context,
        [string]$Text
    )

    if (-not (Test-DataDocLoadingUiOpen -Context $Context)) {
        return
    }

    if (-not [string]::IsNullOrWhiteSpace($Text)) {
        $Context.Label.Text = $Text
    }

    $Context.Form.UseWaitCursor = $true
    $Context.Form.Cursor = [System.Windows.Forms.Cursors]::WaitCursor
    $Context.Overlay.BringToFront()
    $Context.Overlay.Refresh()
    $Context.Form.Update()
    [System.Windows.Forms.Application]::DoEvents()
}

function Complete-DataDocLoadingUi {
    param($Context)

    if ($null -eq $Context -or $Context.Form.IsDisposed -or $Context.Cancelled) {
        return
    }

    $Context.Overlay.SendToBack()
    $Context.Overlay.Visible = $false
    $Context.Form.UseWaitCursor = $false
    $Context.Form.Cursor = [System.Windows.Forms.Cursors]::Default
    $Context.Ready = $true
}

function Close-DataDocLoadingUi {
    param($Context)

    if ($null -eq $Context -or $Context.Form.IsDisposed) {
        return
    }

    $Context.Ready = $true
    $Context.Form.Close()
}

function Invoke-DataDocLoadingUiLoop {
    param($Context)

    if (-not (Test-DataDocLoadingUiOpen -Context $Context)) {
        return
    }

    [System.Windows.Forms.Application]::Run($Context.Form)
}

function Set-DataDocFormIcon {
    param(
        [Parameter(Mandatory = $true)]
        [System.Windows.Forms.Form]$Form,
        [string]$IconPath
    )

    if ([string]::IsNullOrWhiteSpace($IconPath) -or -not (Test-Path -LiteralPath $IconPath -PathType Leaf)) {
        return
    }

    try {
        # Conserve l'alpha 32 bits du .ico (ExtractAssociatedIcon l'aplatit souvent).
        $Form.Icon = New-Object System.Drawing.Icon($IconPath)
    }
    catch {
        $Form.Icon = [System.Drawing.Icon]::ExtractAssociatedIcon($IconPath)
    }
}

function Get-DataDocAppIconPath {
    param([string]$ScriptRoot)

    $candidates = @(
        (Join-Path $ScriptRoot 'nono bleu.ico')
        (Join-Path (Split-Path -Parent $ScriptRoot) 'nono bleu.ico')
        (Join-Path (Split-Path -Parent (Split-Path -Parent $ScriptRoot)) 'IHM_NONO\nono bleu.ico')
    )

    foreach ($candidate in $candidates) {
        if (-not [string]::IsNullOrWhiteSpace($candidate) -and (Test-Path -LiteralPath $candidate -PathType Leaf)) {
            return $candidate
        }
    }

    return $candidates[0]
}

function Initialize-DataDocLoadingUiFromScript {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Title,
        [int]$Width,
        [int]$Height,
        [string]$ScriptRoot
    )

    $iconPath = Get-DataDocAppIconPath -ScriptRoot (Split-Path -Parent $ScriptRoot)
    $ctx = New-DataDocLoadingUi -Title $Title -Width $Width -Height $Height -IconPath $iconPath
    Show-DataDocLoadingUi -Context $ctx
    return $ctx
}
