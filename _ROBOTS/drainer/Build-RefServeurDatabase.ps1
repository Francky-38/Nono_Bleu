#Requires -Version 5.1
<#
.SYNOPSIS
    CLI de ramasse RefServeur (EG, NG ou Locale) pour le Drainer.

.EXAMPLE
    .\Build-RefServeurDatabase.ps1 -Profile EG -Force
    .\Build-RefServeurDatabase.ps1 -Profile NG -Force
    .\Build-RefServeurDatabase.ps1 -Profile Locale -Force
#>
[CmdletBinding()]
param(
    [ValidateSet('EG', 'NG', 'Locale', 'Globale')]
    [string]$Profile = 'EG',
    [string]$RootPath,
    [string]$OutputPath,
    [array]$SubPathStructures,
    [switch]$Force
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$core = Join-Path $PSScriptRoot 'lib\RefServeurCore.ps1'
$projectsRoot = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
$configName = switch ($Profile) {
    'Locale' { 'datadoc_L.ps1' }
    'NG'     { 'datadoc_NG.ps1' }
    default  { 'datadoc_EG.ps1' }
}
$configPath = Join-Path $projectsRoot "_CONFIG\$configName"

. $core
. $configPath | Out-Null

if ([string]::IsNullOrWhiteSpace($RootPath)) { $RootPath = $Config.ExtractionRootPath }
if ([string]::IsNullOrWhiteSpace($OutputPath)) { $OutputPath = $Config.ExtractXmlDataPath }
if ($null -eq $SubPathStructures) { $SubPathStructures = @($Config.SubPathStructures) }

$zipPath = if ([System.IO.Path]::GetExtension($OutputPath) -ieq '.zip') { $OutputPath } else { "$OutputPath.zip" }
if ((Test-Path -LiteralPath $zipPath) -and -not $Force) {
    throw "La base existe deja : $zipPath. Utilisez -Force pour regenerer."
}

$outDir = [System.IO.Path]::GetDirectoryName($OutputPath)
if ($outDir -and -not (Test-Path -LiteralPath $outDir)) {
    New-Item -ItemType Directory -Path $outDir -Force | Out-Null
}

Export-PptxReferencesFromTree -RootPath $RootPath -OutputFile $OutputPath `
    -SubPathStructures $SubPathStructures `
    -ReferenceRegexPattern $Config.ReferenceRegexPattern

Write-Host "Archive : $zipPath"
exit 0
