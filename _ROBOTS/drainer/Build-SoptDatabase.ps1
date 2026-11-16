#Requires -Version 5.1
<#
.SYNOPSIS
    CLI de ramasse SOPT pour le Drainer (references de slideMaster1.xml).

.EXAMPLE
    .\Build-SoptDatabase.ps1 -Force
    .\Build-SoptDatabase.ps1 -Source Folder -RootPath "\\ifrann01wbcp02v\Fichier\SOPT" -Force
    .\Build-SoptDatabase.ps1 -Source Csv -CsvPath "C:\Users\franc\Projects\__Test\ExportSOPT.csv" -Force
    .\Build-SoptDatabase.ps1 -Force -KeepEmptySops
#>
[CmdletBinding()]
param(
    [string]$RootPath,
    [string]$CsvPath,
    [ValidateSet('Folder', 'Csv')]
    [string]$Source,
    [string]$OutputPath,
    [switch]$Force,
    [switch]$KeepEmptySops
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$refCore = Join-Path $PSScriptRoot 'lib\RefServeurCore.ps1'
$soptCore = Join-Path $PSScriptRoot 'lib\SoptDrainerCore.ps1'
$projectsRoot = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
$configPath = Join-Path $projectsRoot '_CONFIG\sopt.ps1'

. $refCore
. $soptCore
. $configPath | Out-Null

if ([string]::IsNullOrWhiteSpace($RootPath)) { $RootPath = $Config.SoptRootPath }
if ([string]::IsNullOrWhiteSpace($CsvPath) -and $Config.ContainsKey('SoptCsvPath')) { $CsvPath = [string]$Config.SoptCsvPath }
if ([string]::IsNullOrWhiteSpace($OutputPath)) { $OutputPath = $Config.ExtractXmlDataPath }

$sourceMode = 'Folder'
if ($PSBoundParameters.ContainsKey('Source')) {
    $sourceMode = $Source
}
elseif ($PSBoundParameters.ContainsKey('CsvPath') -and -not $PSBoundParameters.ContainsKey('RootPath')) {
    $sourceMode = 'Csv'
}
elseif ($PSBoundParameters.ContainsKey('RootPath')) {
    $sourceMode = 'Folder'
}
elseif ($Config.ContainsKey('SoptSource') -and [string]$Config.SoptSource -eq 'Csv') {
    $sourceMode = 'Csv'
}

$keepEmpty = $false
if ($PSBoundParameters.ContainsKey('KeepEmptySops')) {
    $keepEmpty = [bool]$KeepEmptySops
}
elseif ($Config.ContainsKey('KeepEmptySops') -and $null -ne $Config.KeepEmptySops) {
    $keepEmpty = [bool]$Config.KeepEmptySops
}

$zipPath = if ([System.IO.Path]::GetExtension($OutputPath) -ieq '.zip') { $OutputPath } else { "$OutputPath.zip" }
if ((Test-Path -LiteralPath $zipPath) -and -not $Force) {
    throw "La base existe deja : $zipPath. Utilisez -Force pour regenerer."
}

$outDir = [System.IO.Path]::GetDirectoryName($OutputPath)
if ($outDir -and -not (Test-Path -LiteralPath $outDir)) {
    New-Item -ItemType Directory -Path $outDir -Force | Out-Null
}

if ($sourceMode -eq 'Csv') {
    Export-SoptReferencesFromCsv -CsvPath $CsvPath -OutputFile $OutputPath `
        -ReferenceRegexPattern $Config.ReferenceRegexPattern `
        -KeepEmptySops:$keepEmpty
}
else {
    Export-SoptFirstPageReferences -RootPath $RootPath -OutputFile $OutputPath `
        -ReferenceRegexPattern $Config.ReferenceRegexPattern `
        -KeepEmptySops:$keepEmpty
}

Write-Host "Archive : $zipPath"
exit 0
