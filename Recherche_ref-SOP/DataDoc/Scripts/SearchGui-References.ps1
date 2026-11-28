<#
.SYNOPSIS
    Interface graphique de recherche de references

.DESCRIPTION
    Affiche une interface WinForms pour rechercher des références
    dans le fichier ZIP genere par le script d'extraction

.PARAMETER DataPath
    Chemin du fichier ZIP (base sans extension ou .zip)
    Par defaut: valeur de config ExtractXmlDataPath

.PARAMETER ConfigPath
    Chemin du fichier de configuration (config.ps1 ou config_L.ps1)

.EXAMPLE
    .\Scripts\SearchGui-References.ps1
    
    .\Scripts\SearchGui-References.ps1 -DataPath "D:\RefServeur"

    .\Scripts\SearchGui-References.ps1 -ConfigPath "..\Configs\config_L.ps1"
#>

param(
    [string]$DataPath = "",
    [string]$ConfigPath = ""
)

try {
    $Host.UI.RawUI.BackgroundColor = 'White'
    $Host.UI.RawUI.ForegroundColor = 'Black'
    Clear-Host
}
catch {
}

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
. (Join-Path -Path $PSScriptRoot -ChildPath "..\Functions\GuiLoading.ps1")

$LoadingUi = Initialize-DataDocLoadingUiFromScript `
    -Title ("Recherche SOP avec r" + [char]233 + "f" + [char]233 + "rence") `
    -Width 1360 `
    -Height 575 `
    -ScriptRoot $PSScriptRoot

try {
    Update-DataDocLoadingUi -Context $LoadingUi -Text 'Initialisation...'

    . (Join-Path -Path $PSScriptRoot -ChildPath "..\Functions\Resolve-ConfigPath.ps1")
    $ConfigPath = Resolve-DataDocConfigPath -ConfigPath $ConfigPath -ScriptRoot $PSScriptRoot
    . $ConfigPath

    if ([string]::IsNullOrEmpty($DataPath)) {
        $DataPath = $Config.ExtractXmlDataPath
    }

    if (-not (Test-DataDocLoadingUiOpen -Context $LoadingUi)) {
        return
    }

    Update-DataDocLoadingUi -Context $LoadingUi -Text 'Chargement des fonctions...'
    $FunctionsPath = Join-Path -Path $PSScriptRoot -ChildPath "..\Functions\Helper.ps1"
    . $FunctionsPath

    if (-not (Test-DataDocLoadingUiOpen -Context $LoadingUi)) {
        return
    }

    Show-SearchGui -DataPath $DataPath -LoadingUi $LoadingUi
}
catch {
    [System.Windows.Forms.MessageBox]::Show("$_", 'Erreur', [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error)
    Close-DataDocLoadingUi -Context $LoadingUi
}
