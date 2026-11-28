#Requires -Version 5.1
<#
.SYNOPSIS
    Compare deux nomenclatures Excel V1/V2 et produit un fichier .xlsx basé sur la V2.

.DESCRIPTION
    V1 et V2 acceptent un ou deux fichiers chacun. S'il y a deux fichiers, leurs
    contenus sont concaténés (en-tête du premier conservé si -HasHeader) avant
    le reste du traitement (Clean-Fic éventuel, puis comparaison).
    Pipeline : conversion Excel -> CSV (OpenXML), traitements sur CSV, reconversion CSV -> Excel.
    N'utilise pas Excel COM.

.EXAMPLE
    .\Compare-Nomenclature.ps1 -V1Path "nomenclature_v1.xlsx" -V2Path "nomenclature_v2.xlsx" -OutputPath "resultat.xlsx"

.EXAMPLE
    .\Compare-Nomenclature.ps1 -V1Path "v1a.xlsx","v1b.xlsx" -V2Path "v2a.xlsx","v2b.xlsx" -OutputPath "resultat.xlsx" -CleanFic
#>
[CmdletBinding(SupportsShouldProcess = $true)]
param(
    [Parameter(Mandatory = $true)]
    [string[]]$V1Path,

    [Parameter(Mandatory = $true)]
    [string[]]$V2Path,

    [Parameter(Mandatory = $true)]
    [string]$OutputPath,

    [bool]$HasHeader = $true,

    [switch]$CleanFic,

    [switch]$V1Archive,

    [string]$OldMarketPath = '',

    [string]$NewMarketPath = '',

    [string]$ConstitPath = '',

    [string]$EvolPlanModelPath = ''
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

. "$PSScriptRoot\lib\NomenclatureCompareCore.ps1"

if ($PSCmdlet.ShouldProcess($OutputPath, 'Comparer les nomenclatures V1 et V2')) {
    $result = Invoke-NomenclatureCompare -V1Path $V1Path -V2Path $V2Path -OutputPath $OutputPath `
        -HasHeader $HasHeader -PreviewOnly:$WhatIfPreference -CleanFic:$CleanFic -V1Archive:$V1Archive `
        -OldMarketPath $OldMarketPath -NewMarketPath $NewMarketPath -ConstitPath $ConstitPath `
        -EvolPlanModelPath $EvolPlanModelPath

    foreach ($warning in $result.Warnings) {
        Write-Warning $warning
    }

    foreach ($message in $result.Messages) {
        Write-Host $message
    }
}
