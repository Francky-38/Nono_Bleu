#Requires -Version 5.1
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

. "$PSScriptRoot\..\lib\CommandeCore.ps1"

$rootFolder = $script:CommandeDefaultRootFolder
if (-not (Test-Path -LiteralPath $rootFolder -PathType Container)) {
    Write-Host "Skip: dossier exemple inaccessible ($rootFolder)"
    exit 0
}

$defPath = Join-Path $rootFolder 'ALCIS TOULOUSE 12M ADAS 202501643SA\Cde Sap, Ctus\202501643SA_Definition.txt'
if (-not (Test-Path -LiteralPath $defPath)) {
    Write-Host "Skip: fichier definition exemple introuvable"
    exit 0
}

$lines = Read-CommandeFileLines -Path $defPath
$inComments = $false
$rawStarLines = 0
foreach ($line in $lines) {
    if ($line -match '^\s*Commentaires\s*:') {
        $inComments = $true
        continue
    }
    if ($inComments -and $line -match '^\s*CT\s*:') {
        break
    }
    if ($inComments -and $line.Trim().StartsWith('*')) {
        $rawStarLines++
    }
}

$parsed = Parse-CommandeDefinitionFile -Path $defPath
$database = Build-CommandeDatabase -RootFolder $rootFolder
$commande = Find-CommandeSingle -Database $database -Query '202501643SA'

if ($parsed.Commentaires.Count -lt 1) {
    throw 'Expected parsed commentaires'
}

if ($commande.Commentaires.Count -ne $parsed.Commentaires.Count) {
    throw "DB commentaires count mismatch: $($commande.Commentaires.Count) vs $($parsed.Commentaires.Count)"
}

foreach ($comment in @($parsed.Commentaires)) {
    $text = Get-CommandeCommentaireText -Commentaire $comment
    if (-not $text.StartsWith('*')) {
        throw "Commentaire should start with *: $text"
    }

    if ($null -eq $comment.Texte) {
        throw 'Commentaire should be stored with a Texte field'
    }
}

$paleEntries = @($commande.Commentaires | Where-Object { (Get-CommandeCommentaireText -Commentaire $_) -like '*PALE*' })
if ($paleEntries.Count -lt 1) {
    throw 'Expected multiline comment merged with PALE'
}

$paleText = Get-CommandeCommentaireText -Commentaire $paleEntries[0]
if ($paleText -notmatch 'ROUGE PALE') {
    throw "Multiline merge failed: $paleText"
}

$tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ('commentaires-test-' + [Guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $tempRoot -Force | Out-Null
$zipPath = Join-Path $tempRoot 'commandes-db.zip'

try {
    Export-CommandeDatabaseZip -Database $database -ZipPath $zipPath
    $loaded = Import-CommandeDatabaseZip -ZipPath $zipPath
    $reloaded = Find-CommandeSingle -Database $loaded -Query '202501643SA'

    if ($reloaded.Commentaires.Count -ne $commande.Commentaires.Count) {
        throw 'Commentaires lost after zip roundtrip'
    }

    $originalText = Get-CommandeCommentaireText -Commentaire $commande.Commentaires[0]
    $reloadedText = Get-CommandeCommentaireText -Commentaire $reloaded.Commentaires[0]
    if ($reloadedText -ne $originalText) {
        throw 'Commentaire content changed after zip roundtrip'
    }
}
finally {
    if (Test-Path -LiteralPath $tempRoot) {
        Remove-Item -LiteralPath $tempRoot -Recurse -Force -ErrorAction SilentlyContinue
    }
}

Write-Host "Commentaires OK: $($commande.Commentaires.Count) entries (raw * lines: $rawStarLines)"
