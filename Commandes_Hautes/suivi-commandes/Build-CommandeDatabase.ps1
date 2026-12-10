#Requires -Version 5.1
[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string]$RootFolder,

    [string]$RootFolderLarge,

    [string]$OutputPath,

    [string]$MethodeFolder,

    [string]$PilotagePath,
    [string]$CidPath,

    [string]$ExportClientPath,

    [switch]$Force
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

. "$PSScriptRoot\lib\CommandeCore.ps1"

$resolvedRoot = (Resolve-Path -LiteralPath $RootFolder).Path
$zipPath = if ([string]::IsNullOrWhiteSpace($OutputPath)) {
    Get-CommandeDatabaseZipPath -RootFolder $resolvedRoot
}
else {
    $OutputPath
}

if ((Test-Path -LiteralPath $zipPath) -and -not $Force) {
    throw "La base existe déjà : $zipPath. Utilisez -Force pour régénérer."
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

if ([string]::IsNullOrWhiteSpace($RootFolderLarge)) {
    $RootFolderLarge = $script:CommandeDefaults.RootFolderLarge
}

$database = Invoke-CommandeDatabaseRegeneration -RootFolder $resolvedRoot -RootFolderLarge $RootFolderLarge -ZipPath $zipPath -MethodeFolder $MethodeFolder -PilotagePath $PilotagePath -CidPath $CidPath -ExportClientPath $ExportClientPath
$database.Messages | ForEach-Object { Write-Host $_ }

Write-Host "Commandes indexées : $($database.CommandeCount)"
Write-Host "Archive : $zipPath"

if (@($database.Warnings).Count -gt 0) {
    Write-Host 'Avertissements :'
    $database.Warnings | ForEach-Object { Write-Host "  $_" }
    exit 2
}

exit 0
