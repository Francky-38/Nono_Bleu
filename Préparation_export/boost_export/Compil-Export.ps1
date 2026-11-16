#Requires -Version 5.1
<#
.SYNOPSIS
    Fusionne un ou deux exports V1, applique Clean-Fic, remplit la colonne 20 (col1_col2) et dépose le chemin SOP en colonne 21.

.DESCRIPTION
    V1 accepte un ou deux fichiers (concaténation, en-tête du premier si -HasHeader).
    SOP est optionnel (0 à 2 fichiers). S'il est fourni, jointure sur la colonne 5 (V1)
    et les colonnes configurées dans _CONFIG\compil.ps1 (index / valeur SOP).
    Sans fichier SOP, le traitement continue : colonne 21 non alimentée par jointure Excel.
    La valeur SOP =LIEN_HYPERTEXTE("chemin";"libelle") est réduite au chemin entre guillemets.
    Sans correspondance, la colonne 21 reste vide (sauf complément SOPT.zip).
#>
[CmdletBinding(SupportsShouldProcess = $true)]
param(
    [Parameter(Mandatory = $true)]
    [string[]]$V1Path,

    [AllowEmptyCollection()]
    [AllowNull()]
    [string[]]$SopPath,

    [Parameter(Mandatory = $true)]
    [string]$OutputPath,

    [bool]$HasHeader = $true,

    [switch]$CleanFic,

    [switch]$SoptComplement
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

. "$PSScriptRoot\lib\CompilExportCore.ps1"

if ($PSCmdlet.ShouldProcess($OutputPath, 'Compiler V1 + SOP')) {
    $result = Invoke-CompilExport -V1Path $V1Path -SopPath $SopPath -OutputPath $OutputPath `
        -HasHeader $HasHeader -PreviewOnly:$WhatIfPreference -CleanFic:$CleanFic -SoptComplement:$SoptComplement

    foreach ($warning in $result.Warnings) {
        Write-Warning $warning
    }

    foreach ($message in $result.Messages) {
        Write-Host $message
    }
}
