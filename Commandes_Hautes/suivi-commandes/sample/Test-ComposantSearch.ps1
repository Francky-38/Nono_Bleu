#Requires -Version 5.1
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

. "$PSScriptRoot\..\lib\CommandeCore.ps1"

$rootFolder = $script:CommandeDefaultRootFolder
if (-not (Test-Path -LiteralPath $rootFolder -PathType Container)) {
    Write-Host "Skip: dossier exemple inaccessible ($rootFolder)"
    exit 0
}

$database = Build-CommandeDatabase -RootFolder $rootFolder

$byFlf = @(Find-CommandesByComposantCriteria -Database $database -Flf '5802493413' -Ft '')
if ($byFlf.Count -lt 1) {
    throw 'Expected at least one commande for FLF 5802493413'
}

$byMultipleFlf = @(Find-CommandesByComposantCriteria -Database $database -Flf '5802493413;5802863771' -Ft '')
if ($byMultipleFlf.Count -lt 1) {
    throw 'Expected commande containing both FLF values'
}

$byMissingFlf = @(Find-CommandesByComposantCriteria -Database $database -Flf '5802493413;9999999999' -Ft '')
if ($byMissingFlf.Count -gt 0) {
    throw 'Did not expect commande when one FLF is missing'
}

$byFt = @(Find-CommandesByComposantCriteria -Database $database -Flf '' -Ft 'C76875;C79010')
if ($byFt.Count -lt 1) {
    throw 'Expected commande containing both FT values'
}

$byBoth = @(Find-CommandesByComposantCriteria -Database $database -Flf '5802493413' -Ft 'C76875')
if ($byBoth.Count -lt 1) {
    throw 'Expected at least one commande for all FLF+FT criteria'
}

$text = Format-CommandeComposantSearchResultText -Results $byBoth -Flf '5802493413' -Ft 'C76875' -Database $database
if ($text -notlike '*FLF : 5802493413 - EBS DEFAULT DATASET*' -or $text -notlike '*FT : C76875 - EBS DEFAULT DATASET*') {
    throw 'Formatted composant search text missing criteria descriptions'
}
if ($text -like '*|*ICP*') {
    throw 'Formatted composant search text should list commandes only'
}

$commande = $byBoth[0].Commande
$vans = ConvertTo-CommandeStringList -Value $commande.VANs
if ($vans.Count -lt 1) {
    throw 'Expected at least one VAN on sample commande'
}
$expectedLine = "$($commande.NumeroCommande) / $($commande.PartNbr) / $($vans[0]) / $($commande.AffaireDossier)"
if ($text -notlike "*$expectedLine*") {
    throw 'Formatted composant search text missing first VAN on commande line'
}

Write-Host 'Composant search tests OK'
