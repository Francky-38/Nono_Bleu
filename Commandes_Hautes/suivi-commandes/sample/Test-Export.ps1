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
if ($database.CommandeCount -lt 2) {
    throw "Expected at least 2 commandes for export, got $($database.CommandeCount)"
}

$resumeRows = @(Get-CommandeExportRows -Database $database -Mode 'Resume')
if ($resumeRows.Count -ne $database.CommandeCount) {
    throw "Resume export should have one row per commande: $($resumeRows.Count) vs $($database.CommandeCount)"
}

$sample = Find-CommandeSingle -Database $database -Query '202501643SA'
$sampleRow = @($resumeRows | Where-Object { $_.Commande -eq '202501643SA' })[0]
if ($null -eq $sampleRow) {
    throw 'Resume export missing 202501643SA'
}
if ($sampleRow.Affaire -ne $sample.AffaireDossier) {
    throw 'Resume export missing affaire'
}
if ($sampleRow.VP -ne $sample.PartNbr) {
    throw 'Resume export missing VP'
}
if ($sampleRow.VAN -ne (Get-CommandeFirstVan -Commande $sample)) {
    throw 'Resume export should keep only the first VAN'
}
if ($sampleRow.Modele -ne (Get-CommandeTextProperty -Commande $sample -Name 'Modele')) {
    throw 'Resume export missing modele'
}

$vanRows = @(Get-CommandeExportRows -Database $database -Mode 'ResumeVan')
$sampleVans = @(ConvertTo-CommandeStringList -Value $sample.VANs)
$sampleVanRows = @($vanRows | Where-Object { $_.Commande -eq '202501643SA' })
if ($sampleVanRows.Count -ne $sampleVans.Count) {
    throw "Resume+VAN should duplicate rows for each VAN: $($sampleVanRows.Count) vs $($sampleVans.Count)"
}
if ($vanRows.Count -le $resumeRows.Count) {
    throw 'Resume+VAN should produce more rows than resume when commandes have several VANs'
}

$csv = Format-CommandeExportCsv -Rows $resumeRows
if ($csv -notlike 'Commande;Affaire;VP;VAN;Modele*') {
    throw 'CSV header mismatch'
}
if ($csv -notlike '*202501643SA*') {
    throw 'CSV missing sample commande'
}

$quoted = ConvertTo-CommandeCsvField -Value 'A;B "C"'
if ($quoted -ne '"A;B ""C"""') {
    throw "CSV quoting failed: $quoted"
}

$tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ('commandes-export-test-' + [Guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $tempRoot -Force | Out-Null
try {
    $csvPath = Join-Path $tempRoot 'resume.csv'
    $export = Export-CommandeDatabaseCsv -Database $database -Path $csvPath -Mode 'Resume'
    if (-not (Test-Path -LiteralPath $csvPath)) {
        throw 'CSV file was not written'
    }
    if ($export.RowCount -ne $resumeRows.Count) {
        throw 'Export row count mismatch'
    }
}
finally {
    if (Test-Path -LiteralPath $tempRoot) {
        Remove-Item -LiteralPath $tempRoot -Recurse -Force -ErrorAction SilentlyContinue
    }
}

Write-Host "Export tests OK ($($resumeRows.Count) resume, $($vanRows.Count) resume+VAN)"
