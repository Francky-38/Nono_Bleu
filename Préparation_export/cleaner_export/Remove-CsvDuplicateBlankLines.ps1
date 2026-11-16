#Requires -Version 5.1
<#
.SYNOPSIS
    Supprime les lignes dupliquées d'un fichier Excel (.xlsx) dont la 20e colonne est vide.

.DESCRIPTION
    Lorsque plusieurs lignes partagent les mêmes valeurs dans les 19 premières colonnes
    mais diffèrent sur la 20e, la ligne avec la 20e colonne vide est supprimée.
    Pipeline : conversion Excel -> CSV (OpenXML), nettoyage rapide sur CSV, reconversion CSV -> Excel.
    N'utilise pas Excel COM.

.PARAMETER InputPath
    Chemin du fichier Excel source (.xlsx).

.PARAMETER OutputPath
    Chemin du fichier Excel de sortie. Par défaut, remplace le fichier source
    (une sauvegarde .bak est créée).

.PARAMETER HasHeader
    Indique que la première ligne est une ligne d'en-tête (conservée telle quelle).

.EXAMPLE
    .\Remove-CsvDuplicateBlankLines.ps1 -InputPath "C:\data\export.xlsx"

.EXAMPLE
    .\Remove-CsvDuplicateBlankLines.ps1 -InputPath "export.xlsx" -OutputPath "export_clean.xlsx" -WhatIf
#>
[CmdletBinding(SupportsShouldProcess = $true)]
param(
    [Parameter(Mandatory = $true, Position = 0)]
    [ValidateScript({ Test-Path -LiteralPath $_ -PathType Leaf })]
    [string]$InputPath,

    [Parameter(Position = 1)]
    [string]$OutputPath,

    [bool]$HasHeader = $true
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

. "$PSScriptRoot\lib\CsvDedupCore.ps1"

if ($PSCmdlet.ShouldProcess($InputPath, 'Analyser et nettoyer le fichier Excel')) {
    $result = Invoke-CsvDuplicateCleanup -InputPath $InputPath -OutputPath $OutputPath `
        -HasHeader $HasHeader -PreviewOnly:$WhatIfPreference

    foreach ($warning in $result.Warnings) {
        Write-Warning $warning
    }

    foreach ($message in $result.Messages) {
        Write-Host $message
    }
}
