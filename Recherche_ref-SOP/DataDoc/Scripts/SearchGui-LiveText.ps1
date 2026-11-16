<#
.SYNOPSIS
    Interface graphique de recherche de texte a la volee

.DESCRIPTION
    Affiche une interface WinForms pour rechercher un texte libre directement
    dans les fichiers PPTX de l'arborescence (memes fichiers et meme configuration
    que le ramassage Drainer). Aucune base n'est generee : les fichiers sont
    parcourus a la volee et les resultats apparaissent au fur et a mesure.

.PARAMETER RootPath
    Chemin racine de l'arborescence a scruter.
    Par defaut: valeur de config ExtractionRootPath

.PARAMETER ConfigPath
    Chemin du fichier de configuration (config.ps1 ou config_L.ps1)

.EXAMPLE
    .\Scripts\SearchGui-LiveText.ps1

    .\Scripts\SearchGui-LiveText.ps1 -RootPath "D:\W\Iveco\serveur"

    .\Scripts\SearchGui-LiveText.ps1 -ConfigPath "..\Configs\config_L.ps1"
#>

param(
    [string]$RootPath = "",
    [array]$SubPathStructures = @(),
    [string]$ConfigPath = ""
)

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

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
. (Join-Path -Path $PSScriptRoot -ChildPath "..\Functions\GuiLoading.ps1")

$LoadingUi = Initialize-DataDocLoadingUiFromScript `
    -Title ("Recherche de texte a la vol" + [char]233 + "e") `
    -Width 1380 `
    -Height 600 `
    -ScriptRoot $PSScriptRoot

try {
    Update-DataDocLoadingUi -Context $LoadingUi -Text 'Initialisation...'

    . (Join-Path -Path $PSScriptRoot -ChildPath "..\Functions\Resolve-ConfigPath.ps1")
    $ConfigPath = Resolve-DataDocConfigPath -ConfigPath $ConfigPath -ScriptRoot $PSScriptRoot
    $Config = Import-DataDocConfig -Path $ConfigPath

    if ([string]::IsNullOrEmpty($RootPath)) {
        $RootPath = $Config.ExtractionRootPath
    }
    if (@($SubPathStructures).Count -eq 0) {
        $SubPathStructures = $Config.SubPathStructures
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

    Show-LiveTextSearchGui -RootPath $RootPath -SubPathStructures $SubPathStructures -LoadingUi $LoadingUi
}
catch {
    [System.Windows.Forms.MessageBox]::Show("$_", 'Erreur', [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error)
    Close-DataDocLoadingUi -Context $LoadingUi
}
