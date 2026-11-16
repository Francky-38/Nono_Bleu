#Requires -Version 5.1
<#
.SYNOPSIS
    Compile un PPTX à partir d'un modèle et de 4 fichiers sources.

.DESCRIPTION
    Produit un fichier de 4 slides basé sur le masque Masque_mdl du modèle :
    - slide 1 : page indiquée du fichier 1
    - slide 2 : page indiquée du fichier 2
    - slide 3 : page indiquée du fichier 3
    - slide 4 : page indiquée du fichier 4

.EXAMPLE
    .\Compile-PptxSlides.ps1 `
        -TemplatePath "modele.pptx" `
        -Source1Path "partie1.pptx" -Source1Page 1 `
        -Source2Path "partie2.pptx" -Source2Page 2 `
        -Source3Path "partie3.pptx" -Source3Page 3 `
        -Source4Path "partie4.pptx" -Source4Page 1 `
        -OutputPath "compile.pptx"
#>
[CmdletBinding(SupportsShouldProcess = $true)]
param(
    [Parameter(Mandatory = $true)]
    [ValidateScript({ Test-Path -LiteralPath $_ -PathType Leaf })]
    [string]$TemplatePath,

    [Parameter(Mandatory = $true)]
    [ValidateScript({ Test-Path -LiteralPath $_ -PathType Leaf })]
    [string]$Source1Path,

    [Parameter(Mandatory = $true)]
    [ValidateRange(1, 100000)]
    [int]$Source1Page,

    [Parameter(Mandatory = $true)]
    [ValidateScript({ Test-Path -LiteralPath $_ -PathType Leaf })]
    [string]$Source2Path,

    [Parameter(Mandatory = $true)]
    [ValidateRange(1, 100000)]
    [int]$Source2Page,

    [Parameter(Mandatory = $true)]
    [ValidateScript({ Test-Path -LiteralPath $_ -PathType Leaf })]
    [string]$Source3Path,

    [Parameter(Mandatory = $true)]
    [ValidateRange(1, 100000)]
    [int]$Source3Page,

    [Parameter(Mandatory = $true)]
    [ValidateScript({ Test-Path -LiteralPath $_ -PathType Leaf })]
    [string]$Source4Path,

    [Parameter(Mandatory = $true)]
    [ValidateRange(1, 100000)]
    [int]$Source4Page,

    [Parameter(Mandatory = $true)]
    [string]$OutputPath
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

. "$PSScriptRoot\lib\PptxCore.ps1"

$sources = @(
    [PSCustomObject]@{ Path = $Source1Path; Page = $Source1Page }
    [PSCustomObject]@{ Path = $Source2Path; Page = $Source2Page }
    [PSCustomObject]@{ Path = $Source3Path; Page = $Source3Page }
    [PSCustomObject]@{ Path = $Source4Path; Page = $Source4Page }
)

if ($PSCmdlet.ShouldProcess($OutputPath, 'Compiler le PPTX')) {
    $result = Invoke-PptxSlideCompilation -TemplatePath $TemplatePath -OutputPath $OutputPath -Sources $sources

    foreach ($message in $result.Messages) {
        Write-Host $message
    }
}
