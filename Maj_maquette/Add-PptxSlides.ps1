#Requires -Version 5.1
<#
.SYNOPSIS
    Duplique la dernière slide d'un fichier PPTX sans utiliser PowerPoint.

.EXAMPLE
    .\Add-PptxSlides.ps1 -InputPath "modele.pptx" -OutputPath "modele_etendu.pptx" -AdditionalSlides 10
#>
[CmdletBinding(SupportsShouldProcess = $true)]
param(
    [Parameter(Mandatory = $true)]
    [ValidateScript({ Test-Path -LiteralPath $_ -PathType Leaf })]
    [string]$InputPath,

    [Parameter(Mandatory = $true)]
    [string]$OutputPath,

    [Parameter(Mandatory = $true)]
    [ValidateRange(1, 100000)]
    [int]$AdditionalSlides
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

. "$PSScriptRoot\lib\PptxCore.ps1"

if ($PSCmdlet.ShouldProcess($OutputPath, "Ajouter $AdditionalSlides slide(s)")) {
    $result = Invoke-PptxSlideDuplication -InputPath $InputPath -OutputPath $OutputPath -AdditionalSlides $AdditionalSlides

    foreach ($message in $result.Messages) {
        Write-Host $message
    }
}
