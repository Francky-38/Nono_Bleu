#Requires -Version 5.1
<#
.SYNOPSIS
    Remasterise tous les PPTX des sous-dossiers à partir de MAQUETTE.pptx.

.DESCRIPTION
    Le dossier racine doit contenir MAQUETTE.pptx.
    Chaque fichier .pptx trouvé dans les sous-dossiers est recompilé sur place :
    toutes ses pages sont importées dans la maquette, puis le fichier original est remplacé.
    Si le deuxième mot du nom commence par FT, le modèle utilisé est MAQUETTE_GX-FT-.pptx.

.EXAMPLE
    .\Compile-PptxFolder.ps1 -RootFolder "C:\Presentations\Projet"
#>
[CmdletBinding(SupportsShouldProcess = $true)]
param(
    [Parameter(Mandatory = $true)]
    [ValidateScript({ Test-Path -LiteralPath $_ -PathType Container })]
    [string]$RootFolder,

    [switch]$StopOnFirstError
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

. "$PSScriptRoot\lib\PptxCore.ps1"

if ($PSCmdlet.ShouldProcess($RootFolder, 'Remasteriser les PPTX du dossier')) {
    $result = Invoke-PptxFolderBatchRemaster -RootFolder $RootFolder -StopOnFirstError:$StopOnFirstError

    foreach ($message in $result.Messages) {
        Write-Host $message
    }

    if ($result.FailedCount -gt 0) {
        exit 1
    }
}
