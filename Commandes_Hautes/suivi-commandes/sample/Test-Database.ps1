#Requires -Version 5.1
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

. "$PSScriptRoot\..\lib\CommandeCore.ps1"

$defaults = Get-CommandeDefaults
if ([string]::IsNullOrWhiteSpace($defaults.RootFolder)) {
    throw 'Defaults file should provide a RootFolder'
}
if ($defaults.CompareCommande1 -ne '202600466SA' -or $defaults.CompareCommande2 -ne '202600463SA') {
    throw 'Defaults file should provide compare commande numbers'
}

$rootFolder = $script:CommandeDefaultRootFolder
if (-not (Test-Path -LiteralPath $rootFolder -PathType Container)) {
    Write-Host "Skip: dossier exemple inaccessible ($rootFolder)"
    exit 0
}

$tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ('commandes-db-test-' + [Guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $tempRoot -Force | Out-Null
$zipPath = Join-Path $tempRoot 'commandes-db.zip'

try {
    $emptyIndexes = New-CommandeSearchIndexes -Commandes @()
    if ($null -eq $emptyIndexes.ByNumeroCommande) {
        throw 'Empty Commandes array should produce valid indexes'
    }

    $emptyRoot = Join-Path $tempRoot 'empty-source'
    New-Item -ItemType Directory -Path $emptyRoot -Force | Out-Null
    $emptyDb = Get-CommandeDatabaseForRoot -RootFolder $emptyRoot
    if ($emptyDb.CommandeCount -ne 0) {
        throw 'Expected empty database for folder without commandes'
    }

    $multiRoot = Join-Path $tempRoot 'multi-source'
    $multiAffaire = Join-Path $multiRoot 'DOSSIER MULTI 202501111SA-222SA'
    $multiCde = Join-Path $multiAffaire (Get-CommandeCdeFolderName)
    New-Item -ItemType Directory -Path $multiCde -Force | Out-Null
    foreach ($numero in @('202501111SA', '202501222SA')) {
        @(
            'Client : CLIENT MULTI'
            ''
            'VAN(s) :'
            '0011111111'
        ) | Set-Content -LiteralPath (Join-Path $multiCde ($numero + '_Definition.txt')) -Encoding UTF8
        @(
            ('PARTNBR : RBG2L00400' + $numero.Substring(6, 4))
            'COMPONENTE'
        ) | Set-Content -LiteralPath (Join-Path $multiCde ($numero + '_Fiche-de-constit.txt')) -Encoding UTF8
    }

    $multiPairs = @(Get-CommandeFilePairsFromRoot -RootFolder $multiRoot)
    if ($multiPairs.Count -ne 2) {
        throw "Expected 2 pairs in a shared Cde folder, got $($multiPairs.Count)"
    }

    $multiDb = Build-CommandeDatabase -RootFolder $multiRoot
    if ($multiDb.CommandeCount -ne 2) {
        throw "Expected 2 indexed commandes from one Cde folder, got $($multiDb.CommandeCount)"
    }
    foreach ($numero in @('202501111SA', '202501222SA')) {
        $found = Find-CommandeSingle -Database $multiDb -Query $numero
        if ($null -eq $found -or $found.NumeroCommande -ne $numero) {
            throw "Expected commande $numero from multi-pair Cde folder"
        }
    }
    if (@($multiDb.Messages | Where-Object { $_ -like '*Plusieurs commandes*' }).Count -lt 1) {
        throw 'Expected regeneration message for multiple commandes in one Cde folder'
    }

    $database = Build-CommandeDatabase -RootFolder $rootFolder
    if ($database.CommandeCount -lt 2) {
        throw "Expected at least 2 commandes, got $($database.CommandeCount)"
    }

    $alcisSecond = Find-CommandeSingle -Database $database -Query '202501644SA'
    if ($null -eq $alcisSecond) {
        throw 'Expected 202501644SA from the shared ALCIS Cde folder'
    }

    Export-CommandeDatabaseZip -Database $database -ZipPath $zipPath
    if (-not (Test-Path -LiteralPath $zipPath)) {
        throw 'Zip export failed'
    }

    $loaded = Import-CommandeDatabaseZip -ZipPath $zipPath
    if ($loaded.CommandeCount -ne $database.CommandeCount) {
        throw "Reload count mismatch: $($loaded.CommandeCount) vs $($database.CommandeCount)"
    }

    $byCommande = @(Find-Commandes -Database $loaded -Query '202501643SA')
    if ($byCommande.Count -ne 1) {
        throw "Expected 1 result for commande number, got $($byCommande.Count)"
    }

    $byPartNbr = @(Find-Commandes -Database $loaded -Query 'RBG2L004000146')
    if ($byPartNbr.Count -ne 1) {
        throw "Expected 1 result for VP, got $($byPartNbr.Count)"
    }

    if ($byCommande[0].NumeroCommande -ne $byPartNbr[0].NumeroCommande) {
        throw 'Commande/VP search mismatch'
    }

    $vans = ConvertTo-CommandeStringList -Value $byCommande[0].VANs
    if ($vans.Count -lt 1) {
        throw 'Expected at least one VAN on sample commande'
    }

    $byVan = @(Find-Commandes -Database $loaded -Query $vans[0])
    if ($byVan.Count -lt 1) {
        throw "Expected at least 1 result for VAN $($vans[0])"
    }

    $byVanFull = @(Find-Commandes -Database $loaded -Query ('00' + $vans[0]))
    if ($byVanFull.Count -lt 1) {
        throw "Expected search to accept 10-digit VAN with leading zeros"
    }

    $summary = Format-CommandeSearchSummary -Commande $byCommande[0]
    if ($summary -notmatch '202501643SA' -or $summary -notmatch 'RBG2L004000146') {
        throw 'Search summary missing expected values'
    }
    if ($summary -notlike '*VP : RBG2L004000146*' -or $summary -like '*PARTNBR*') {
        throw 'Search summary should label the value as VP'
    }
    if ($summary -notlike '*Affaire :*') {
        throw 'Search summary missing affaire'
    }

    if ([string]::IsNullOrWhiteSpace((Get-CommandeTextProperty -Commande $byCommande[0] -Name 'PathCommande'))) {
        throw 'Expected PathCommande on indexed commande'
    }
    if ($summary -notlike '*Path BE*' -or $summary -notlike '*Path méthodes*' -or $summary -like '*file://*') {
        throw 'Search summary should show Path BE and Path méthodes without file URI'
    }

    $detail = Format-CommandeDetailText -Commande $byCommande[0]
    if ($detail -like '*%20*') {
        throw 'Detail text should display spaces instead of %20'
    }
    if ($detail -notlike '*Path BE :*' -or $detail -notlike '*Path méthodes :*' -or $detail -like '*file://*') {
        throw 'Detail text should show Path BE and Path méthodes with readable path'
    }

    $sampleModele = Find-CommandeSingle -Database $database -Query '202501643SA'
    if ((Get-CommandeTextProperty -Commande $sampleModele -Name 'Modele') -ne 'URBANWAY 12M Gaz 3 ptes TER') {
        throw "Expected modele from VCB RBG2L004 for VP $($sampleModele.PartNbr)"
    }
    if ($summary -notlike '*Modèle : URBANWAY 12M Gaz 3 ptes TER*') {
        throw 'Search summary missing modele'
    }
    if ($detail -notlike '*Modèle : URBANWAY 12M Gaz 3 ptes TER*') {
        throw 'Detail text missing modele'
    }

    $methodeRoot = Join-Path $tempRoot 'methodes'
    $methodeMatch = Join-Path $methodeRoot 'DOSSIER TEST 202501643SA'
    New-Item -ItemType Directory -Path $methodeMatch -Force | Out-Null
    $withMethode = Build-CommandeDatabase -RootFolder $rootFolder -MethodeFolder $methodeRoot
    $matched = Find-CommandeSingle -Database $withMethode -Query '202501643SA'
    if ((Get-CommandeTextProperty -Commande $matched -Name 'PathMethode') -ne $methodeMatch) {
        throw 'Expected PathMethode to match folder ending with commande number'
    }
    $unmatched = Find-CommandeSingle -Database $withMethode -Query '202600463SA'
    if (-not [string]::IsNullOrWhiteSpace((Get-CommandeTextProperty -Commande $unmatched -Name 'PathMethode'))) {
        throw 'Expected empty PathMethode when no matching folder exists'
    }

    Write-Host "Database tests OK ($($loaded.CommandeCount) commandes)"
}
finally {
    if (Test-Path -LiteralPath $tempRoot) {
        Remove-Item -LiteralPath $tempRoot -Recurse -Force -ErrorAction SilentlyContinue
    }
}
