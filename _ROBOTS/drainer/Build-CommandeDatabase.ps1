#Requires -Version 5.1
<#
.SYNOPSIS
    Génère commandes-db.zip à partir des dossiers sources et le dépose dans Nono_bleu\_DATA.
#>
[CmdletBinding()]
param(
    [string]$RootFolder,
    [string]$RootFolderLarge,
    [string]$MethodeFolder,
    [string]$PilotagePath,
    [string]$CidPath,
    [string]$ExportClientPath,
    [string]$OutputPath,
    [switch]$Force
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$projectsRoot = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
$suiviLib = Join-Path $projectsRoot 'Commandes_Hautes\suivi-commandes\lib\CommandeCore.ps1'
if (-not (Test-Path -LiteralPath $suiviLib)) {
    throw "Bibliothèque introuvable : $suiviLib"
}
. $suiviLib

# Configuration Drainer (Nono_bleu\_CONFIG\commandes.ps1)
$configCommandes = Join-Path $projectsRoot '_CONFIG\commandes.ps1'
$configTable = Import-CommandeConfigFile -LiteralPath $configCommandes
if ($null -eq $configTable) {
    throw "Configuration commandes introuvable : $configCommandes"
}
$script:CommandeDefaults = Merge-CommandeDefaults -BuiltIn (Get-CommandeBuiltInDefaults) -Overlay ([pscustomobject]$configTable)

if ([string]::IsNullOrWhiteSpace($RootFolder)) {
    $RootFolder = $script:CommandeDefaults.RootFolder
}
if ([string]::IsNullOrWhiteSpace($RootFolderLarge)) {
    $RootFolderLarge = $script:CommandeDefaults.RootFolderLarge
}
if ([string]::IsNullOrWhiteSpace($MethodeFolder)) {
    $MethodeFolder = $script:CommandeDefaults.MethodeFolder
}
if ([string]::IsNullOrWhiteSpace($PilotagePath)) {
    $PilotagePath = $script:CommandeDefaults.PilotagePath
}
if ([string]::IsNullOrWhiteSpace($CidPath)) {
    $CidPath = $script:CommandeDefaults.CidPath
}
if ([string]::IsNullOrWhiteSpace($ExportClientPath)) {
    $ExportClientPath = $script:CommandeDefaults.ExportClientPath
}
if ([string]::IsNullOrWhiteSpace($OutputPath)) {
    $OutputPath = if (-not [string]::IsNullOrWhiteSpace($script:CommandeDefaults.ZipPath)) {
        $script:CommandeDefaults.ZipPath
    }
    else {
        Get-DefaultCommandeDataZipPath
    }
}

$resolvedRoot = (Resolve-Path -LiteralPath $RootFolder).Path
$zipPath = [System.IO.Path]::GetFullPath($OutputPath)

if ((Test-Path -LiteralPath $zipPath) -and -not $Force) {
    throw "La base existe déjà : $zipPath. Utilisez -Force pour régénérer."
}

$database = Invoke-CommandeDatabaseRegeneration -RootFolder $resolvedRoot -RootFolderLarge $RootFolderLarge `
    -ZipPath $zipPath -MethodeFolder $MethodeFolder -PilotagePath $PilotagePath -CidPath $CidPath -ExportClientPath $ExportClientPath

Write-Host "Commandes indexées : $($database.CommandeCount)" -ForegroundColor DarkCyan
Write-Host "Archive : $zipPath" -ForegroundColor DarkCyan

if (@($database.Warnings).Count -gt 0) {
    Write-Host 'Avertissements :'
    $database.Warnings | ForEach-Object { Write-Host "  $_" }
    exit 2
}

exit 0
