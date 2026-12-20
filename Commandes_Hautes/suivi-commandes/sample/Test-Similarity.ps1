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
$source = Find-CommandeSingle -Database $database -Query '202600466SA'
if ($null -eq $source) {
    throw 'Expected sample commande 202600466SA'
}

$results = @(Find-CommandesBySimilarity -Database $database -Commande $source -MaxResults 2)
if ($results.Count -lt 1) {
    throw 'Expected at least one similar commande'
}

if ($results.Count -gt 2) {
    throw 'MaxResults should limit returned commandes'
}

foreach ($result in $results) {
    if (Test-CommandeSameNumero -Left $result.Commande -Right $source) {
        throw 'Source commande must be excluded from similarity results'
    }
}

$spacedSource = [PSCustomObject]@{
    NumeroCommande = ' 202600466sa '
    Commentaires   = @()
    CTs            = @()
    OPTs           = @()
}
$caseResults = @(Find-CommandesBySimilarity -Database $database -Commande $spacedSource -MaxResults 5)
foreach ($result in $caseResults) {
    if (Test-CommandeSameNumero -Left $result.Commande -Right $source) {
        throw 'Similarity must ignore case and spaces when excluding the source commande'
    }
}

if ($results.Count -gt 1 -and $results[0].Total -gt $results[1].Total) {
    throw 'Similarity results must be sorted from closest to farthest'
}

$selfComparison = Compare-Commandes -CommandeLeft $source -CommandeRight $source
$selfScore = Get-CommandeSimilarityScore -Comparison $selfComparison
if ($selfScore.Total -ne 0) {
    throw 'A commande compared to itself should have a zero similarity factor'
}

$text = Format-CommandeSimilarityResultText -Commande $source -Results $results
if ($text -notlike '*202600466SA*') {
    throw 'Similarity report missing source commande'
}
if ($text -like '*RBG2L004000*') {
    throw 'Similarity report should not include VP'
}
$sourceModeleForDisplay = Get-CommandeTextProperty -Commande $source -Name 'Modele'
if (-not [string]::IsNullOrWhiteSpace($sourceModeleForDisplay) -and $text -notlike "*$sourceModeleForDisplay*") {
    throw 'Similarity report missing modele'
}
if ($text -notlike '*Facteur*' -or $text -notlike '*commentaires*' -or $text -notlike '*OPT*') {
    throw 'Similarity report missing factor line'
}
if ($text -notmatch 'commentaires \d+\+\d+=\d+ \+ CT \d+\+\d+=\d+ \+ OPT \d+\+\d+=\d+') {
    throw 'Similarity factor line should detail left+right counts'
}
if ($text -like '*--- FLF ---*') {
    throw 'OPT-CT similarity report should not include FLF differences'
}
if ($text -notlike '*--- Commentaires ---*' -or $text -notlike '*--- CT ---*' -or $text -notlike '*--- OPT ---*') {
    throw 'OPT-CT similarity report should include Commentaires, CT and OPT sections'
}

$flfResults = @(Find-CommandesBySimilarity -Database $database -Commande $source -MaxResults 2 -Mode 'FLF')
$flfText = Format-CommandeSimilarityResultText -Commande $source -Results $flfResults -Mode 'FLF'
if ($flfText -notlike '*--- FLF ---*') {
    throw 'FLF similarity report should include FLF section'
}
if ($flfText -like '*--- Commentaires ---*' -or $flfText -like '*--- CT ---*' -or $flfText -like '*--- OPT ---*') {
    throw 'FLF similarity report should not include Commentaires/CT/OPT sections'
}

if ($text -notlike '*Résumé des comparaisons*' -or $text -notmatch '(?m)^TABLEH\t.*Rang.*Commande.*Commentaires.*CT.*OPT.*Facteur') {
    throw 'OPT-CT similarity report should start with a summary table'
}
if ($text.IndexOf('Résumé des comparaisons') -gt $text.IndexOf('=== 1.')) {
    throw 'Summary table should come before the detailed comparisons'
}
if (@([regex]::Matches($text, '(?m)^TABLE\t\d+\s+\|')).Count -ne $results.Count) {
    throw 'Summary table should have one row per compared commande'
}
if ($flfText -notmatch '(?m)^TABLEH\t.*FLF en plus/moins.*Quantités.*Facteur') {
    throw 'FLF similarity report should have its summary table'
}
Write-Host $text.Substring(0, [Math]::Min($text.Length, 1500))
$emptyText = Format-CommandeSimilarityResultText -Commande $source -Results @()
if ($emptyText -notlike '*aucune autre commande*') {
    throw 'Empty similarity report should mention no other commande'
}

$sourceModele = Get-CommandeTextProperty -Commande $source -Name 'Modele'
$miniSource = [PSCustomObject]@{
    NumeroCommande = '202601111SA'
    PartNbr        = 'RBG2L004000111'
    AffaireDossier = 'TEST MODELE A'
    Modele         = 'MODELE A'
    VANs           = @()
    Commentaires   = @()
    CTs            = @()
    OPTs           = @()
    Composants     = @()
}
$miniSame = [PSCustomObject]@{
    NumeroCommande = '202601222SA'
    PartNbr        = 'RBG2L004000222'
    AffaireDossier = 'TEST MODELE A2'
    Modele         = 'MODELE A'
    VANs           = @()
    Commentaires   = @()
    CTs            = @()
    OPTs           = @()
    Composants     = @()
}
$miniOther = [PSCustomObject]@{
    NumeroCommande = '202601333SA'
    PartNbr        = 'RBC2L001000333'
    AffaireDossier = 'TEST MODELE B'
    Modele         = 'MODELE B'
    VANs           = @()
    Commentaires   = @()
    CTs            = @()
    OPTs           = @()
    Composants     = @()
}
$miniDatabase = [PSCustomObject]@{
    Commandes = @($miniSource, $miniSame, $miniOther)
}
$allModels = @(Find-CommandesBySimilarity -Database $miniDatabase -Commande $miniSource -MaxResults 5)
if ($allModels.Count -ne 2) {
    throw "Expected 2 similars without modele filter, got $($allModels.Count)"
}
$sameModelOnly = @(Find-CommandesBySimilarity -Database $miniDatabase -Commande $miniSource -MaxResults 5 -SameModele)
if ($sameModelOnly.Count -ne 1 -or $sameModelOnly[0].Commande.NumeroCommande -ne '202601222SA') {
    throw 'Same-modele filter should keep only commandes with the same modele'
}
$sameModelText = Format-CommandeSimilarityResultText -Commande $miniSource -Results $sameModelOnly -SameModele
if ($sameModelText -notlike '*Filtre :*' -or $sameModelText -notlike '*MODELE A*') {
    throw 'Similarity report should mention same-modele filter'
}
if (-not [string]::IsNullOrWhiteSpace($sourceModele)) {
    $filteredSample = @(Find-CommandesBySimilarity -Database $database -Commande $source -MaxResults 5 -SameModele)
    foreach ($result in $filteredSample) {
        if (-not (Test-CommandeSameModele -Left $source -Right $result.Commande)) {
            throw "Same-modele result $($result.Commande.NumeroCommande) does not share modele $sourceModele"
        }
    }
}

$singleVanCommande = [PSCustomObject]@{
    NumeroCommande = '202699999SA'
    PartNbr        = 'RBG2L004000999'
    Modele         = 'MODELE TEST'
    AffaireDossier = 'TEST SINGLE VAN'
    VANs           = '12755379'
}
$singleVanLine = Format-CommandeIdentityLine -Commande $singleVanCommande
if ($singleVanLine -notlike '*12755379*') {
    throw 'Identity line should keep a single VAN without throwing on Count'
}
if ($singleVanLine -notlike '*MODELE TEST*' -or $singleVanLine -like '*RBG2L004000999*') {
    throw 'Identity line should show modele and hide VP'
}

$vanSource = [PSCustomObject]@{
    NumeroCommande = '202602000SA'
    PartNbr        = 'RBG2L004000200'
    AffaireDossier = 'TEST VAN REF'
    Modele         = 'MODELE VAN'
    VANs           = @('200')
    Commentaires   = @()
    CTs            = @()
    OPTs           = @()
    Composants     = @()
}
$vanSmaller = [PSCustomObject]@{
    NumeroCommande = '202602100SA'
    PartNbr        = 'RBG2L004000100'
    AffaireDossier = 'TEST VAN SMALL'
    Modele         = 'MODELE VAN'
    VANs           = @('100')
    Commentaires   = @()
    CTs            = @()
    OPTs           = @()
    Composants     = @()
}
$vanEqual = [PSCustomObject]@{
    NumeroCommande = '202602200SA'
    PartNbr        = 'RBG2L004000201'
    AffaireDossier = 'TEST VAN EQUAL'
    Modele         = 'MODELE VAN'
    VANs           = @('200')
    Commentaires   = @()
    CTs            = @()
    OPTs           = @()
    Composants     = @()
}
$vanLarger = [PSCustomObject]@{
    NumeroCommande = '202602300SA'
    PartNbr        = 'RBG2L004000300'
    AffaireDossier = 'TEST VAN LARGE'
    Modele         = 'MODELE VAN'
    VANs           = @('300')
    Commentaires   = @()
    CTs            = @()
    OPTs           = @()
    Composants     = @()
}
$vanMissing = [PSCustomObject]@{
    NumeroCommande = '202602400SA'
    PartNbr        = 'RBG2L004000400'
    AffaireDossier = 'TEST VAN NONE'
    Modele         = 'MODELE VAN'
    VANs           = @()
    Commentaires   = @()
    CTs            = @()
    OPTs           = @()
    Composants     = @()
}
$vanDatabase = [PSCustomObject]@{
    Commandes = @($vanSource, $vanSmaller, $vanEqual, $vanLarger, $vanMissing)
}
$smallerVanOnly = @(Find-CommandesBySimilarity -Database $vanDatabase -Commande $vanSource -MaxResults 5 -SmallerVan)
if ($smallerVanOnly.Count -ne 1 -or $smallerVanOnly[0].Commande.NumeroCommande -ne '202602100SA') {
    throw 'Smaller-VAN filter should keep only commandes whose first VAN is strictly smaller'
}
$smallerVanText = Format-CommandeSimilarityResultText -Commande $vanSource -Results $smallerVanOnly -SmallerVan
if ($smallerVanText -notlike '*Filtre VAN*' -or $smallerVanText -notlike '*200*') {
    throw 'Similarity report should mention smaller-VAN filter'
}
$emptySmallerVan = Format-CommandeSimilarityResultText -Commande $vanSource -Results @() -SmallerVan
if ($emptySmallerVan -notlike '*VAN plus petit*') {
    throw 'Empty smaller-VAN report should mention the VAN filter'
}

$traiteOui = [PSCustomObject]@{
    NumeroCommande = '202603100SA'
    PartNbr        = 'RBG2L004000310'
    AffaireDossier = 'TEST TRAITE OUI'
    Modele         = 'MODELE TRAITE'
    VANs           = @()
    Commentaires   = @()
    CTs            = @()
    OPTs           = @()
    Composants     = @()
}
Add-Member -InputObject $traiteOui -NotePropertyName ('Trait' + [char]233) -NotePropertyValue 'OUI' -Force
$traiteNon = [PSCustomObject]@{
    NumeroCommande = '202603200SA'
    PartNbr        = 'RBG2L004000320'
    AffaireDossier = 'TEST TRAITE NON'
    Modele         = 'MODELE TRAITE'
    VANs           = @()
    Commentaires   = @()
    CTs            = @()
    OPTs           = @()
    Composants     = @()
}
Add-Member -InputObject $traiteNon -NotePropertyName ('Trait' + [char]233) -NotePropertyValue 'NON' -Force
$traiteSource = [PSCustomObject]@{
    NumeroCommande = '202603000SA'
    PartNbr        = 'RBG2L004000300'
    AffaireDossier = 'TEST TRAITE REF'
    Modele         = 'MODELE TRAITE'
    VANs           = @()
    Commentaires   = @()
    CTs            = @()
    OPTs           = @()
    Composants     = @()
}
$traiteDatabase = [PSCustomObject]@{
    Commandes = @($traiteSource, $traiteOui, $traiteNon)
}
$traiteOnly = @(Find-CommandesBySimilarity -Database $traiteDatabase -Commande $traiteSource -MaxResults 5 -TraiteMethodes)
if ($traiteOnly.Count -ne 1 -or $traiteOnly[0].Commande.NumeroCommande -ne '202603100SA') {
    throw 'Traite Methodes filter should keep only commandes with Traite = OUI'
}
$traiteText = Format-CommandeSimilarityResultText -Commande $traiteSource -Results $traiteOnly -TraiteMethodes
if ($traiteText -notlike '*OUI*') {
    throw 'Similarity report should mention the Traite Methodes filter'
}

Write-Host 'Similarity tests OK'
