#Requires -Version 5.1
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

. "$PSScriptRoot\..\lib\CommandeCore.ps1"

$rootFolder = $script:CommandeDefaultRootFolder
if (-not (Test-Path -LiteralPath $rootFolder -PathType Container)) {
    Write-Host "Skip: dossier exemple inaccessible ($rootFolder)"
    exit 0
}

$pairs = @(Get-CommandeFilePairsFromRoot -RootFolder $rootFolder)
if ($pairs.Count -lt 2) {
    throw "Expected at least 2 command pairs, got $($pairs.Count)"
}

$expected = @{
    '202501643SA' = @{
        PartNbrPrefix = 'RBG2L004000146'
        MinVANs       = 4
        MinComponents = 100
    }
    '202600463SA' = @{
        PartNbrPrefix = 'RBG2L004000221'
        MinVANs       = 4
        MinComponents = 100
    }
}

foreach ($pair in $pairs) {
    if (-not $expected.ContainsKey($pair.NumeroCommande)) {
        continue
    }

    $expectation = $expected[$pair.NumeroCommande]
    if (-not $pair.HasFiche) {
        throw "Missing fiche for $($pair.NumeroCommande)"
    }

    $definition = Parse-CommandeDefinitionFile -Path $pair.DefinitionPath
    $fiche = Parse-CommandeFicheConstitFile -Path $pair.FichePath

    if ([string]::IsNullOrWhiteSpace($definition.Client)) {
        throw "Client missing for $($pair.NumeroCommande)"
    }

    if ($definition.VANs.Count -lt $expectation.MinVANs) {
        throw "Expected at least $($expectation.MinVANs) VANs for $($pair.NumeroCommande), got $($definition.VANs.Count)"
    }

    foreach ($van in @($definition.VANs)) {
        if ($van -match '^00') {
            throw "VAN should not keep leading zeros for $($pair.NumeroCommande): $van"
        }
        if ($van -notmatch '^\d{8}$') {
            throw "Expected 8-digit VAN for $($pair.NumeroCommande), got $van"
        }
    }

    if ($pair.NumeroCommande -eq '202501643SA' -and $definition.VANs[0] -ne '12599811') {
        throw "Expected first VAN 12599811 for $($pair.NumeroCommande), got $($definition.VANs[0])"
    }

    if ($fiche.PartNbr -ne $expectation.PartNbrPrefix) {
        throw "Expected VP $($expectation.PartNbrPrefix) for $($pair.NumeroCommande), got $($fiche.PartNbr)"
    }

    if ($fiche.Composants.Count -lt $expectation.MinComponents) {
        throw "Expected at least $($expectation.MinComponents) components for $($pair.NumeroCommande), got $($fiche.Composants.Count)"
    }

    if ($definition.CTs.Count -lt 1) {
        throw "Expected CT entries for $($pair.NumeroCommande)"
    }

    if ($definition.OPTs.Count -lt 1) {
        throw "Expected OPT entries for $($pair.NumeroCommande)"
    }

    Write-Host "OK parser: $($pair.NumeroCommande) - VANs=$($definition.VANs.Count), CTs=$($definition.CTs.Count), OPTs=$($definition.OPTs.Count), Composants=$($fiche.Composants.Count)"
}

Write-Host 'Parser tests OK'
