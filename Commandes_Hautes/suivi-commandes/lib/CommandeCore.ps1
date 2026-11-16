#Requires -Version 5.1

Set-StrictMode -Version Latest

Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

$script:CommandeCdeFolderName = 'Cde Sap, Ctus'
$script:CommandeDefinitionSuffix = '_Definition.txt'
$script:CommandeFicheSuffix = '_Fiche-de-constit.txt'
$script:CommandeZipFileName = 'commandes-db.zip'
$script:CommandeDatabaseJsonName = 'commandes-db.json'
$script:CommandeManifestJsonName = 'manifest.json'
$script:CommandeDefaultsFileName = '_nono_bleu.ps1'
$script:CommandeModeleFileName = 'modele.json'
$script:CommandeAppIconFileName = 'nono bleu.ico'
$script:CommandeAppLogoFileName = 'nono bleu.png'

function Get-ProjectsRootPath {
    $dir = $PSScriptRoot
    for ($i = 0; $i -lt 8; $i++) {
        if ((Test-Path -LiteralPath (Join-Path $dir '_DATA') -PathType Container) -or
            (Test-Path -LiteralPath (Join-Path $dir '_CONFIG') -PathType Container)) {
            return $dir
        }

        $parent = Split-Path -Parent $dir
        if ([string]::IsNullOrWhiteSpace($parent) -or $parent -eq $dir) {
            break
        }
        $dir = $parent
    }

    return 'C:\Users\franc\Projects\Nono_bleu'
}

function Get-ProjectsConfigRootPath {
    return Join-Path (Get-ProjectsRootPath) '_CONFIG'
}

function Get-CommandeDefaultsPath {
    $configRoot = Get-ProjectsConfigRootPath
    $projectRoot = Split-Path -Parent $PSScriptRoot
    $candidates = @(
        (Join-Path $configRoot $script:CommandeDefaultsFileName)
        (Join-Path $projectRoot $script:CommandeDefaultsFileName)
        (Join-Path $PSScriptRoot $script:CommandeDefaultsFileName)
    )

    foreach ($candidate in $candidates) {
        if (Test-Path -LiteralPath $candidate -PathType Leaf) {
            return $candidate
        }
    }

    return $candidates[0]
}

function Get-CommandeBuiltInDefaults {
    return [PSCustomObject]@{
        RootFolder        = 'Z:\02_FEG\Programmation\IVECO\Commandes_Hautes\exemple\SUIVI MARCHE BUS'
        RootFolderLarge   = 'C:\Users\franc\Projects\Nono_bleu\Exemple Marche sur serveur\SUIVI RESEAUX'
        ZipPath           = (Join-Path 'C:\Users\franc\Projects\Nono_bleu\_DATA' 'commandes-db.zip')
        CompareCommande1  = '202600466SA'
        CompareCommande2  = '202600463SA'
        SimilarityCount   = 5
        SearchQuery       = ''
        SimilarityCommande = ''
        SimilaritySameModele = $false
        SimilaritySmallerVan = $true
        Flf               = ''
        Ft                = ''
        MethodeFolder     = ''
        PilotagePath      = ''
        ExportClientPath  = ''
    }
}

function Merge-CommandeDefaults {
    param(
        [Parameter(Mandatory = $true)]
        [object]$BuiltIn,
        [object]$Overlay
    )

    $merged = [PSCustomObject]@{
        RootFolder         = [string]$BuiltIn.RootFolder
        RootFolderLarge    = [string]$BuiltIn.RootFolderLarge
        ZipPath            = [string]$BuiltIn.ZipPath
        CompareCommande1   = [string]$BuiltIn.CompareCommande1
        CompareCommande2   = [string]$BuiltIn.CompareCommande2
        SimilarityCount    = [int]$BuiltIn.SimilarityCount
        SearchQuery        = [string]$BuiltIn.SearchQuery
        SimilarityCommande = [string]$BuiltIn.SimilarityCommande
        SimilaritySameModele = [bool]$BuiltIn.SimilaritySameModele
        SimilaritySmallerVan = [bool]$BuiltIn.SimilaritySmallerVan
        Flf                = [string]$BuiltIn.Flf
        Ft                 = [string]$BuiltIn.Ft
        MethodeFolder      = [string]$BuiltIn.MethodeFolder
        PilotagePath       = [string]$BuiltIn.PilotagePath
        ExportClientPath   = [string]$BuiltIn.ExportClientPath
    }

    if ($null -eq $Overlay) {
        return $merged
    }

    if ($null -ne $Overlay.PSObject.Properties['RootFolder'] -and -not [string]::IsNullOrWhiteSpace([string]$Overlay.RootFolder)) {
        $merged.RootFolder = [string]$Overlay.RootFolder
    }
    if ($null -ne $Overlay.PSObject.Properties['RootFolderLarge']) {
        $merged.RootFolderLarge = [string]$Overlay.RootFolderLarge
    }
    if ($null -ne $Overlay.PSObject.Properties['ZipPath']) {
        $merged.ZipPath = [string]$Overlay.ZipPath
    }
    if ($null -ne $Overlay.PSObject.Properties['CompareCommande1']) {
        $merged.CompareCommande1 = [string]$Overlay.CompareCommande1
    }
    if ($null -ne $Overlay.PSObject.Properties['CompareCommande2']) {
        $merged.CompareCommande2 = [string]$Overlay.CompareCommande2
    }
    if ($null -ne $Overlay.PSObject.Properties['SimilarityCount']) {
        $count = 0
        if ([int]::TryParse([string]$Overlay.SimilarityCount, [ref]$count) -and $count -ge 1) {
            $merged.SimilarityCount = $count
        }
    }
    if ($null -ne $Overlay.PSObject.Properties['SearchQuery']) {
        $merged.SearchQuery = [string]$Overlay.SearchQuery
    }
    if ($null -ne $Overlay.PSObject.Properties['SimilarityCommande']) {
        $merged.SimilarityCommande = [string]$Overlay.SimilarityCommande
    }
    if ($null -ne $Overlay.PSObject.Properties['SimilaritySameModele']) {
        $merged.SimilaritySameModele = [bool]$Overlay.SimilaritySameModele
    }
    if ($null -ne $Overlay.PSObject.Properties['SimilaritySmallerVan']) {
        $merged.SimilaritySmallerVan = [bool]$Overlay.SimilaritySmallerVan
    }
    if ($null -ne $Overlay.PSObject.Properties['Flf']) {
        $merged.Flf = [string]$Overlay.Flf
    }
    if ($null -ne $Overlay.PSObject.Properties['Ft']) {
        $merged.Ft = [string]$Overlay.Ft
    }
    if ($null -ne $Overlay.PSObject.Properties['MethodeFolder']) {
        $merged.MethodeFolder = [string]$Overlay.MethodeFolder
    }
    if ($null -ne $Overlay.PSObject.Properties['PilotagePath']) {
        $merged.PilotagePath = [string]$Overlay.PilotagePath
    }
    if ($null -ne $Overlay.PSObject.Properties['ExportClientPath']) {
        $merged.ExportClientPath = [string]$Overlay.ExportClientPath
    }

    return $merged
}

function Remove-CommandeJsonComments {
    param([string]$Json)

    if ([string]::IsNullOrWhiteSpace($Json)) {
        return $Json
    }

    $cleaned = New-Object System.Collections.Generic.List[string]
    foreach ($line in @($Json -split '\r?\n')) {
        $trimmedStart = $line.TrimStart()
        if ($trimmedStart.StartsWith('//')) {
            continue
        }

        $inString = $false
        $escaped = $false
        $keepLength = $line.Length
        for ($index = 0; $index -lt $line.Length; $index++) {
            $char = $line[$index]
            if ($escaped) {
                $escaped = $false
                continue
            }

            if ($char -eq '\' -and $inString) {
                $escaped = $true
                continue
            }

            if ($char -eq '"') {
                $inString = -not $inString
                continue
            }

            if (-not $inString -and $char -eq '/' -and ($index + 1) -lt $line.Length -and $line[$index + 1] -eq '/') {
                $keepLength = $index
                break
            }
        }

        $cleanedLine = $line.Substring(0, $keepLength).TrimEnd()
        if (-not [string]::IsNullOrWhiteSpace($cleanedLine)) {
            [void]$cleaned.Add($cleanedLine)
        }
    }

    return ($cleaned.ToArray() -join [Environment]::NewLine)
}

function Get-CommandeDefaults {
    $builtIn = Get-CommandeBuiltInDefaults
    $configRoot = Get-ProjectsConfigRootPath
    $commandesPath = Join-Path $configRoot 'commandes.ps1'
    $uiPath = Get-CommandeDefaultsPath

    $merged = $builtIn

    try {
        if (Test-Path -LiteralPath $commandesPath -PathType Leaf) {
            . $commandesPath | Out-Null
            $merged = Merge-CommandeDefaults -BuiltIn $merged -Overlay ([pscustomobject]$Config)
        }
    }
    catch {
        # garder $merged
    }

    try {
        if ((Test-Path -LiteralPath $uiPath -PathType Leaf) -and ($uiPath -ne $commandesPath)) {
            . $uiPath | Out-Null
            $merged = Merge-CommandeDefaults -BuiltIn $merged -Overlay ([pscustomobject]$Config)
        }
    }
    catch {
        # garder $merged
    }

    return $merged
}

$script:CommandeDefaults = Get-CommandeDefaults
$script:CommandeDefaultRootFolder = $script:CommandeDefaults.RootFolder

function Get-CommandeCdeFolderName {
    return $script:CommandeCdeFolderName
}

function ConvertTo-CommandeStringList {
    param($Value)

    if ($null -eq $Value) {
        return @()
    }

    $items = New-Object System.Collections.Generic.List[string]
    if ($Value -is [string]) {
        [void]$items.Add($Value)
        return @($items.ToArray())
    }

    foreach ($item in @($Value)) {
        if ($null -eq $item) {
            continue
        }

        [void]$items.Add([string]$item)
    }

    return @($items.ToArray())
}

function ConvertTo-CommandeVanNumber {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Value
    )

    $trimmed = $Value.Trim()
    if ($trimmed -match '^\d{10}$' -and $trimmed.StartsWith('00')) {
        return $trimmed.Substring(2)
    }

    return $trimmed
}

function Normalize-CommandeVanQuery {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Query
    )

    $trimmed = $Query.Trim()
    if ($trimmed -match '^\d{10}$') {
        return ConvertTo-CommandeVanNumber -Value $trimmed
    }

    return $trimmed
}

function Get-DefaultCommandeDataZipPath {
    return Join-Path (Get-ProjectsRootPath) '_DATA\commandes-db.zip'
}

function Get-CommandeExportsDirectory {
    $exportsDir = Join-Path (Get-ProjectsRootPath) '_DATA\EXPORTS'
    if (-not (Test-Path -LiteralPath $exportsDir -PathType Container)) {
        New-Item -ItemType Directory -Path $exportsDir -Force | Out-Null
    }
    return $exportsDir
}

function Get-CommandeDatabaseZipPath {
    param(
        [string]$RootFolder
    )

    if (-not [string]::IsNullOrWhiteSpace($RootFolder) -and (Test-Path -LiteralPath $RootFolder -PathType Container)) {
        return Join-Path $RootFolder $script:CommandeZipFileName
    }

    return Get-DefaultCommandeDataZipPath
}

function Read-CommandeFileText {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Path
    )

    if (-not (Test-Path -LiteralPath $Path)) {
        throw "Fichier introuvable : $Path"
    }

    $bytes = [System.IO.File]::ReadAllBytes($Path)
    $offset = 0

    if ($bytes.Length -ge 3 -and $bytes[0] -eq 0xEF -and $bytes[1] -eq 0xBB -and $bytes[2] -eq 0xBF) {
        $offset = 3
    }

    $payloadLength = $bytes.Length - $offset
    $utf8Strict = New-Object System.Text.UTF8Encoding $false, $true

    try {
        return $utf8Strict.GetString($bytes, $offset, $payloadLength)
    }
    catch {
        $windows1252 = [System.Text.Encoding]::GetEncoding(1252)
        return $windows1252.GetString($bytes, $offset, $payloadLength)
    }
}

function Read-CommandeFileLines {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Path
    )

    $text = Read-CommandeFileText -Path $Path
    return [string[]]@($text -split '\r?\n')
}

function Get-CommandeSectionName {
    param([string]$Line)

    if ($Line -match '^\s*VAN\(s\)\s*:\s*$') { return 'VANs' }
    if ($Line -match '^\s*Commentaires\s*:\s*$') { return 'Commentaires' }
    if ($Line -match '^\s*CT\s*:\s*$') { return 'CT' }
    if ($Line -match '^\s*OPT\s*:\s*$') { return 'OPT' }

    return $null
}

function Get-CommandeCommentaireText {
    param(
        [Parameter(Mandatory = $true)]
        $Commentaire
    )

    if ($null -eq $Commentaire) {
        return ''
    }

    if ($Commentaire -is [string]) {
        return $Commentaire.Trim()
    }

    if ($null -ne $Commentaire.Texte) {
        return [string]$Commentaire.Texte
    }

    return [string]$Commentaire
}

function ConvertTo-CommandeCommentaireList {
    param($Value)

    if ($null -eq $Value) {
        return @()
    }

    if ($Value -is [string]) {
        $text = $Value.Trim()
        if ([string]::IsNullOrWhiteSpace($text)) {
            return @()
        }

        return @([PSCustomObject]@{ Texte = $text })
    }

    $commentaires = New-Object System.Collections.Generic.List[object]
    foreach ($item in @($Value)) {
        $text = Get-CommandeCommentaireText -Commentaire $item
        if (-not [string]::IsNullOrWhiteSpace($text)) {
            [void]$commentaires.Add([PSCustomObject]@{ Texte = $text })
        }
    }

    return @($commentaires.ToArray())
}

function Parse-CommandeCommentaireSectionLines {
    param(
        [Parameter(Mandatory = $true)]
        [string[]]$Lines
    )

    $commentaires = New-Object System.Collections.Generic.List[object]
    $currentText = $null

    foreach ($line in $Lines) {
        $trimmed = $line.Trim()
        if ([string]::IsNullOrWhiteSpace($trimmed)) {
            continue
        }

        if ($trimmed.StartsWith('*')) {
            if ($null -ne $currentText) {
                [void]$commentaires.Add([PSCustomObject]@{ Texte = $currentText })
            }

            $currentText = $trimmed
            continue
        }

        if ($null -eq $currentText) {
            continue
        }

        $currentText = ($currentText + ' ' + $trimmed).Trim()
    }

    if ($null -ne $currentText) {
        [void]$commentaires.Add([PSCustomObject]@{ Texte = $currentText })
    }

    return @($commentaires.ToArray())
}

function Parse-CommandeDefinitionFile {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Path
    )

    $lines = Read-CommandeFileLines -Path $Path
    $client = ''
    if ($lines.Count -gt 0 -and $lines[0] -match '^\s*Client\s*:\s*(.+)\s*$') {
        $client = $Matches[1].Trim()
    }

    $vans = New-Object System.Collections.Generic.List[string]
    $commentaires = New-Object System.Collections.Generic.List[object]
    $commentaireLines = New-Object System.Collections.Generic.List[string]
    $cts = New-Object System.Collections.Generic.List[object]
    $opts = New-Object System.Collections.Generic.List[string]
    $currentSection = $null

    $finalizeCommentaires = {
        if ($commentaireLines.Count -gt 0) {
            foreach ($entry in (Parse-CommandeCommentaireSectionLines -Lines @($commentaireLines.ToArray()))) {
                [void]$commentaires.Add($entry)
            }
            [void]$commentaireLines.Clear()
        }
    }

    for ($index = 1; $index -lt $lines.Count; $index++) {
        $line = $lines[$index]
        $section = Get-CommandeSectionName -Line $line
        if ($null -ne $section) {
            if ($currentSection -eq 'Commentaires') {
                & $finalizeCommentaires
            }

            $currentSection = $section
            continue
        }

        if ($null -eq $currentSection) {
            continue
        }

        $trimmed = $line.Trim()
        if ([string]::IsNullOrWhiteSpace($trimmed)) {
            continue
        }

        switch ($currentSection) {
            'VANs' {
                if ($trimmed -match '^\d{10}$') {
                    [void]$vans.Add((ConvertTo-CommandeVanNumber -Value $trimmed))
                }
            }
            'Commentaires' {
                [void]$commentaireLines.Add($line)
            }
            'CT' {
                $pipeIndex = $trimmed.IndexOf('|')
                if ($pipeIndex -gt 0) {
                    [void]$cts.Add([PSCustomObject]@{
                        Code        = $trimmed.Substring(0, $pipeIndex).Trim()
                        Description = $trimmed.Substring($pipeIndex + 1).Trim()
                    })
                }
            }
            'OPT' {
                [void]$opts.Add($trimmed)
            }
        }
    }

    if ($currentSection -eq 'Commentaires') {
        & $finalizeCommentaires
    }

    return [PSCustomObject]@{
        Client       = $client
        VANs         = @($vans.ToArray())
        Commentaires = @($commentaires.ToArray())
        CTs          = @($cts.ToArray())
        OPTs         = @($opts.ToArray())
    }
}

function Parse-CommandeFicheConstitFile {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Path
    )

    $lines = Read-CommandeFileLines -Path $Path
    $partNbr = ''
    if ($lines.Count -gt 0 -and $lines[0] -match 'PARTNBR\s*:\s*(\S{14})') {
        $partNbr = $Matches[1].Trim()
    }
    elseif ($lines.Count -gt 0 -and $lines[0] -match 'PARTNBR\s*:\s*(.{14})') {
        $partNbr = $Matches[1].Trim()
    }

    $composants = New-Object System.Collections.Generic.List[object]
    $componentSectionStarted = $false
    $componentPattern = '^\s*(.+?)\s+(\d{10})\s+(C\d+)\s+(\S+)\s+([\d,\.]+)\s*$'

    foreach ($line in $lines) {
        if (-not $componentSectionStarted) {
            if ($line -match 'COMPONENTE') {
                $componentSectionStarted = $true
            }
            continue
        }

        if ($line -match '^\s*COMPONENTE') {
            continue
        }

        if ($line -match $componentPattern) {
            [void]$composants.Add([PSCustomObject]@{
                Designation = $Matches[1].Trim()
                FLF         = $Matches[2].Trim()
                FT          = $Matches[3].Trim()
                FLG         = $Matches[4].Trim()
                Quantite    = $Matches[5].Trim()
            })
        }
    }

    return [PSCustomObject]@{
        PartNbr    = $partNbr
        Composants = @($composants.ToArray())
    }
}

function Get-CommandeReferenceFromFileName {
    param(
        [Parameter(Mandatory = $true)]
        [string]$FileName,
        [Parameter(Mandatory = $true)]
        [string]$Suffix
    )

    if ([string]::IsNullOrWhiteSpace($FileName) -or $FileName.Length -le $Suffix.Length) {
        return $null
    }

    if (-not $FileName.EndsWith($Suffix, [System.StringComparison]::OrdinalIgnoreCase)) {
        return $null
    }

    $reference = $FileName.Substring(0, $FileName.Length - $Suffix.Length).Trim()
    if ([string]::IsNullOrWhiteSpace($reference)) {
        return $null
    }

    return $reference
}

function Write-CommandeRamasseLog {
    param(
        [string]$Text,
        [ConsoleColor]$ForegroundColor = [ConsoleColor]::DarkGray,
        [System.Collections.IList]$Messages
    )

    if ($null -ne $Messages) {
        [void]$Messages.Add($Text)
    }
    Write-Host $Text -ForegroundColor $ForegroundColor
}

function Get-CommandeFilePairsFromRoot {
    param(
        [Parameter(Mandatory = $true)]
        [string]$RootFolder
    )

    if (-not (Test-Path -LiteralPath $RootFolder -PathType Container)) {
        throw "Dossier introuvable : $RootFolder"
    }

    $resolvedRoot = (Resolve-Path -LiteralPath $RootFolder).Path
    $pairs = New-Object System.Collections.Generic.List[object]
    $cdeFolderName = Get-CommandeCdeFolderName
    $affaireDirectories = @(Get-ChildItem -LiteralPath $resolvedRoot -Directory -ErrorAction SilentlyContinue)
    Write-CommandeRamasseLog -Text "Scan racine : $resolvedRoot ($($affaireDirectories.Count) dossier(s))" -ForegroundColor DarkYellow

    $affaireIndex = 0
    foreach ($affaireDirectory in $affaireDirectories) {
        $affaireIndex++
        $cdeDirectory = Join-Path $affaireDirectory.FullName $cdeFolderName
        if (-not (Test-Path -LiteralPath $cdeDirectory -PathType Container)) {
            Write-CommandeRamasseLog -Text ("  [{0}/{1}] {2} : pas de dossier {3}" -f $affaireIndex, $affaireDirectories.Count, $affaireDirectory.Name, $cdeFolderName)
            continue
        }

        $found = @(Get-CommandeFilePairsInDirectory -DirectoryPath $cdeDirectory -AffaireDossier $affaireDirectory.Name -PathCommande $affaireDirectory.FullName)
        foreach ($pair in $found) {
            [void]$pairs.Add($pair)
        }
        Write-CommandeRamasseLog -Text ("  [{0}/{1}] {2} : {3} commande(s)" -f $affaireIndex, $affaireDirectories.Count, $affaireDirectory.Name, $found.Count)
    }

    Write-CommandeRamasseLog -Text ("Paires racine : {0}" -f $pairs.Count) -ForegroundColor DarkCyan
    return @($pairs | Sort-Object NumeroCommande)
}

function Get-CommandeFilePairsInDirectory {
    param(
        [Parameter(Mandatory = $true)]
        [string]$DirectoryPath,
        [Parameter(Mandatory = $true)]
        [string]$AffaireDossier,
        [Parameter(Mandatory = $true)]
        [string]$PathCommande
    )

    $pairs = New-Object System.Collections.Generic.List[object]
    $definitions = @{}
    $fiches = @{}

    foreach ($file in Get-ChildItem -LiteralPath $DirectoryPath -File -ErrorAction SilentlyContinue) {
        $definitionRef = Get-CommandeReferenceFromFileName -FileName $file.Name -Suffix $script:CommandeDefinitionSuffix
        if ($null -ne $definitionRef) {
            $definitions[$definitionRef.ToUpperInvariant()] = [PSCustomObject]@{
                NumeroCommande = $definitionRef
                Path           = $file.FullName
            }
            continue
        }

        $ficheRef = Get-CommandeReferenceFromFileName -FileName $file.Name -Suffix $script:CommandeFicheSuffix
        if ($null -ne $ficheRef) {
            $fiches[$ficheRef.ToUpperInvariant()] = $file.FullName
        }
    }

    foreach ($numeroKey in @($definitions.Keys | Sort-Object)) {
        $definition = $definitions[$numeroKey]
        $fichePath = $null
        if ($fiches.ContainsKey($numeroKey)) {
            $fichePath = [string]$fiches[$numeroKey]
        }
        else {
            $fichePath = Join-Path $DirectoryPath ($definition.NumeroCommande + $script:CommandeFicheSuffix)
        }

        [void]$pairs.Add([PSCustomObject]@{
            NumeroCommande = $definition.NumeroCommande
            DefinitionPath = $definition.Path
            FichePath      = $fichePath
            AffaireDossier = $AffaireDossier
            PathCommande   = $PathCommande
            HasFiche       = (Test-Path -LiteralPath $fichePath)
        })
    }

    return @($pairs.ToArray())
}

function Get-CommandeFilePairsFromRootLarge {
    param(
        [Parameter(Mandatory = $true)]
        [string]$RootFolder,
        [int]$MaxDepth = 5
    )

    if ([string]::IsNullOrWhiteSpace($RootFolder)) {
        return @()
    }

    if (-not (Test-Path -LiteralPath $RootFolder -PathType Container)) {
        return @()
    }

    $resolvedRoot = (Resolve-Path -LiteralPath $RootFolder).Path
    $pairs = New-Object System.Collections.Generic.List[object]
    $rootUri = New-Object System.Uri(($resolvedRoot.TrimEnd('\') + '\'))
    $queue = New-Object System.Collections.Generic.Queue[object]
    $queue.Enqueue([PSCustomObject]@{ Path = $resolvedRoot; Depth = 0 })
    Write-CommandeRamasseLog -Text ("Scan racine large : {0} (profondeur max {1})" -f $resolvedRoot, $MaxDepth) -ForegroundColor DarkYellow

    while ($queue.Count -gt 0) {
        $current = $queue.Dequeue()
        $directoryPath = [string]$current.Path
        $depth = [int]$current.Depth

        $relativePath = ''
        try {
            $dirUri = New-Object System.Uri(($directoryPath.TrimEnd('\') + '\'))
            $relativePath = [System.Uri]::UnescapeDataString($rootUri.MakeRelativeUri($dirUri).ToString()).TrimEnd('/').Replace('/', '\')
        }
        catch {
            $relativePath = Split-Path -Leaf $directoryPath
        }

        if ([string]::IsNullOrWhiteSpace($relativePath) -or $relativePath -eq '.') {
            $relativePath = Split-Path -Leaf $resolvedRoot
        }

        $foundHere = @(Get-CommandeFilePairsInDirectory -DirectoryPath $directoryPath -AffaireDossier $relativePath -PathCommande $directoryPath)
        if ($foundHere.Count -gt 0) {
            Write-CommandeRamasseLog -Text ("  [{0}] {1} : {2} commande(s)" -f $depth, $relativePath, $foundHere.Count)
        }
        foreach ($pair in $foundHere) {
            [void]$pairs.Add($pair)
        }

        if ($depth -ge $MaxDepth) {
            continue
        }

        foreach ($child in Get-ChildItem -LiteralPath $directoryPath -Directory -ErrorAction SilentlyContinue) {
            $queue.Enqueue([PSCustomObject]@{ Path = $child.FullName; Depth = ($depth + 1) })
        }
    }

    Write-CommandeRamasseLog -Text ("Paires racine large : {0}" -f $pairs.Count) -ForegroundColor DarkCyan
    return @($pairs | Sort-Object NumeroCommande)
}

function New-CommandeSearchIndexes {
    param(
        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [object[]]$Commandes
    )

    $byNumeroCommande = @{}
    $byPartNbr = @{}
    $byVan = @{}

    foreach ($commande in @($Commandes)) {
        $numeroKey = (Normalize-CommandeSearchQuery -Query ([string]$commande.NumeroCommande)).ToUpperInvariant()
        if (-not [string]::IsNullOrWhiteSpace($numeroKey)) {
            $byNumeroCommande[$numeroKey] = $commande
        }

        if (-not [string]::IsNullOrWhiteSpace($commande.PartNbr)) {
            $partKey = (Normalize-CommandeSearchQuery -Query ([string]$commande.PartNbr)).ToUpperInvariant()
            $byPartNbr[$partKey] = $commande
        }

        foreach ($van in (ConvertTo-CommandeStringList -Value $commande.VANs)) {
            if ([string]::IsNullOrWhiteSpace($van)) {
                continue
            }

            $vanKey = ConvertTo-CommandeVanNumber -Value $van
            if (-not $byVan.ContainsKey($vanKey)) {
                $byVan[$vanKey] = New-Object System.Collections.Generic.List[object]
            }
            [void]$byVan[$vanKey].Add($commande)
        }
    }

    return [PSCustomObject]@{
        ByNumeroCommande = $byNumeroCommande
        ByPartNbr        = $byPartNbr
        ByVAN            = $byVan
    }
}

function Get-CommandeTextProperty {
    param(
        [Parameter(Mandatory = $true)]
        [object]$Commande,
        [Parameter(Mandatory = $true)]
        [string]$Name
    )

    $property = $Commande.PSObject.Properties[$Name]
    if ($null -eq $property -or $null -eq $property.Value) {
        return ''
    }

    return [string]$property.Value
}

function ConvertTo-CommandeFileUri {
    param([string]$Path)

    if ([string]::IsNullOrWhiteSpace($Path)) {
        return ''
    }

    try {
        return ([System.Uri]$Path).AbsoluteUri
    }
    catch {
        return ''
    }
}

function Get-CommandeAppIconPath {
    $projectRoot = Split-Path -Parent $PSScriptRoot
    $candidates = @(
        (Join-Path $projectRoot $script:CommandeAppIconFileName)
        (Join-Path $PSScriptRoot $script:CommandeAppIconFileName)
    )

    foreach ($candidate in $candidates) {
        if (Test-Path -LiteralPath $candidate -PathType Leaf) {
            return $candidate
        }
    }

    return $candidates[0]
}

function Get-CommandeAppLogoPath {
    $projectRoot = Split-Path -Parent $PSScriptRoot
    $candidates = @(
        (Join-Path $projectRoot $script:CommandeAppLogoFileName)
        (Join-Path $PSScriptRoot $script:CommandeAppLogoFileName)
        (Get-CommandeAppIconPath)
    )

    foreach ($candidate in $candidates) {
        if (-not [string]::IsNullOrWhiteSpace($candidate) -and (Test-Path -LiteralPath $candidate -PathType Leaf)) {
            return $candidate
        }
    }

    return $candidates[0]
}

function Get-CommandeModeleFilePath {
    $projectRoot = Split-Path -Parent $PSScriptRoot
    $candidates = @(
        (Join-Path (Get-ProjectsRootPath) "_DATA\$script:CommandeModeleFileName")
        (Join-Path $projectRoot $script:CommandeModeleFileName)
        (Join-Path $PSScriptRoot $script:CommandeModeleFileName)
    )

    foreach ($candidate in $candidates) {
        if (Test-Path -LiteralPath $candidate -PathType Leaf) {
            return $candidate
        }
    }

    return $candidates[0]
}

function Get-CommandeModeleMap {
    $map = @{}
    $path = Get-CommandeModeleFilePath
    if (-not (Test-Path -LiteralPath $path -PathType Leaf)) {
        return $map
    }

    try {
        $json = [System.IO.File]::ReadAllText($path, (New-Object System.Text.UTF8Encoding $false))
        $payload = $json | ConvertFrom-Json
        foreach ($item in @($payload.Modeles)) {
            if ($null -eq $item) {
                continue
            }

            $vcb = [string]$item.Vcb
            if ([string]::IsNullOrWhiteSpace($vcb)) {
                continue
            }

            $key = $vcb.Trim().ToUpperInvariant()
            if (-not $map.ContainsKey($key)) {
                $map[$key] = [string]$item.Modele
            }
        }
    }
    catch {
        return @{}
    }

    return $map
}

function Resolve-CommandeModele {
    param(
        [string]$PartNbr,
        [hashtable]$ModeleMap
    )

    if ($null -eq $ModeleMap -or $ModeleMap.Count -eq 0) {
        return ''
    }

    if ([string]::IsNullOrWhiteSpace($PartNbr) -or $PartNbr.Length -lt 8) {
        return ''
    }

    $vcb = $PartNbr.Substring(0, 8).ToUpperInvariant()
    if ($ModeleMap.ContainsKey($vcb)) {
        return [string]$ModeleMap[$vcb]
    }

    return ''
}

function Get-CommandeMethodePathMap {
    param([string]$MethodeFolder)

    $map = @{}
    if ([string]::IsNullOrWhiteSpace($MethodeFolder) -or -not (Test-Path -LiteralPath $MethodeFolder -PathType Container)) {
        return $map
    }

    foreach ($directory in Get-ChildItem -LiteralPath $MethodeFolder -Directory -ErrorAction SilentlyContinue) {
        $name = [string]$directory.Name
        if ([string]::IsNullOrWhiteSpace($name)) {
            continue
        }

        $key = $name.ToUpperInvariant()
        if (-not $map.ContainsKey($key)) {
            $map[$key] = $directory.FullName
        }
    }

    return $map
}

function Resolve-CommandeMethodePath {
    param(
        [hashtable]$MethodeMap,
        [string]$NumeroCommande
    )

    if ($null -eq $MethodeMap -or $MethodeMap.Count -eq 0 -or [string]::IsNullOrWhiteSpace($NumeroCommande)) {
        return ''
    }

    $needle = $NumeroCommande.ToUpperInvariant()
    foreach ($folderName in $MethodeMap.Keys) {
        if ([string]$folderName -eq $needle -or ([string]$folderName).EndsWith($needle)) {
            return [string]$MethodeMap[$folderName]
        }
    }

    return ''
}

function Get-CommandeExcelColumnNumber {
    param([AllowNull()][string]$CellRef)

    $letters = ''
    foreach ($ch in ([string]$CellRef).ToCharArray()) {
        if (($ch -ge 'A' -and $ch -le 'Z') -or ($ch -ge 'a' -and $ch -le 'z')) {
            $letters += $ch
        }
        else {
            break
        }
    }
    if ([string]::IsNullOrWhiteSpace($letters)) {
        return 0
    }
    $number = 0
    foreach ($ch in $letters.ToUpperInvariant().ToCharArray()) {
        $number = ($number * 26) + ([int][char]$ch - 64)
    }
    return $number
}

function Read-CommandeZipXml {
    param(
        $Zip,
        [string]$EntryName
    )

    $entry = $Zip.GetEntry($EntryName)
    if ($null -eq $entry) {
        return $null
    }
    $doc = New-Object System.Xml.XmlDocument
    $reader = New-Object System.IO.StreamReader($entry.Open(), [System.Text.Encoding]::UTF8)
    try {
        $doc.LoadXml($reader.ReadToEnd())
    }
    finally {
        $reader.Dispose()
    }
    return $doc
}

function Get-CommandeSuiveurMap {
    param(
        [string]$PilotagePath,
        $Warnings,
        $Messages
    )

    $map = @{}
    if ([string]::IsNullOrWhiteSpace($PilotagePath)) {
        Write-CommandeRamasseLog -Text 'Fichier pilotage non indiqué : suiveur de marché laissé vide.' -ForegroundColor DarkYellow -Messages $Messages
        return $map
    }
    if (-not (Test-Path -LiteralPath $PilotagePath -PathType Leaf)) {
        $warning = "Fichier pilotage introuvable : $PilotagePath"
        if ($null -ne $Warnings) {
            [void]$Warnings.Add($warning)
        }
        Write-CommandeRamasseLog -Text "AVERTISSEMENT : $warning" -ForegroundColor DarkYellow -Messages $Messages
        return $map
    }

    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $temp = Join-Path ([System.IO.Path]::GetTempPath()) ('pilotage_' + [guid]::NewGuid().ToString('n') + [System.IO.Path]::GetExtension($PilotagePath))
    $inputStream = [System.IO.File]::Open($PilotagePath, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
    try {
        $outputStream = [System.IO.File]::Create($temp)
        try { $inputStream.CopyTo($outputStream) }
        finally { $outputStream.Dispose() }
    }
    finally {
        $inputStream.Dispose()
    }

    $zip = [System.IO.Compression.ZipFile]::OpenRead($temp)
    try {
        try {
        $workbook = Read-CommandeZipXml -Zip $zip -EntryName 'xl/workbook.xml'
        $rels = Read-CommandeZipXml -Zip $zip -EntryName 'xl/_rels/workbook.xml.rels'
        if ($null -eq $workbook -or $null -eq $rels) {
            throw 'Classeur pilotage illisible (workbook.xml).'
        }
        $ns = New-Object System.Xml.XmlNamespaceManager($workbook.NameTable)
        $ns.AddNamespace('m', 'http://schemas.openxmlformats.org/spreadsheetml/2006/main')
        $ns.AddNamespace('r', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships')
        $ns.AddNamespace('p', 'http://schemas.openxmlformats.org/package/2006/relationships')
        $sheet = $workbook.SelectSingleNode('//m:sheet[@name="Sheet1"]', $ns)
        if ($null -eq $sheet) {
            throw 'Feuille Sheet1 introuvable dans le fichier pilotage.'
        }
        $relId = $sheet.GetAttribute('id', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships')
        $rel = $rels.SelectSingleNode("//p:Relationship[@Id='$relId']", $ns)
        if ($null -eq $rel) {
            throw 'Feuille Sheet1 sans relation dans le classeur.'
        }
        $target = ([string]$rel.GetAttribute('Target')).Replace('\', '/').TrimStart('/')
        if (-not $target.StartsWith('xl/')) {
            $target = 'xl/' + $target
        }

        $shared = New-Object System.Collections.Generic.List[string]
        $sharedDoc = Read-CommandeZipXml -Zip $zip -EntryName 'xl/sharedStrings.xml'
        if ($null -ne $sharedDoc) {
            $sharedNs = New-Object System.Xml.XmlNamespaceManager($sharedDoc.NameTable)
            $sharedNs.AddNamespace('m', 'http://schemas.openxmlformats.org/spreadsheetml/2006/main')
            foreach ($item in $sharedDoc.SelectNodes('//m:si', $sharedNs)) {
                $parts = New-Object System.Collections.Generic.List[string]
                foreach ($textNode in $item.SelectNodes('.//m:t', $sharedNs)) {
                    [void]$parts.Add([string]$textNode.InnerText)
                }
                [void]$shared.Add(($parts.ToArray() -join ''))
            }
        }

        $sheetDoc = Read-CommandeZipXml -Zip $zip -EntryName $target
        if ($null -eq $sheetDoc) {
            throw "Feuille introuvable : $target"
        }
        $sheetNs = New-Object System.Xml.XmlNamespaceManager($sheetDoc.NameTable)
        $sheetNs.AddNamespace('m', 'http://schemas.openxmlformats.org/spreadsheetml/2006/main')
        foreach ($rowNode in $sheetDoc.SelectNodes('//m:sheetData/m:row', $sheetNs)) {
            $numero = ''
            $suiveur = ''
            foreach ($cell in $rowNode.SelectNodes('m:c', $sheetNs)) {
                $column = Get-CommandeExcelColumnNumber -CellRef ([string]$cell.GetAttribute('r'))
                if ($column -ne 10 -and $column -ne 16) {
                    continue
                }
                $type = [string]$cell.GetAttribute('t')
                $text = ''
                if ($type -eq 'inlineStr') {
                    $parts = New-Object System.Collections.Generic.List[string]
                    foreach ($textNode in $cell.SelectNodes('.//m:t', $sheetNs)) {
                        [void]$parts.Add([string]$textNode.InnerText)
                    }
                    $text = $parts.ToArray() -join ''
                }
                else {
                    $valueNode = $cell.SelectSingleNode('m:v', $sheetNs)
                    if ($null -ne $valueNode) {
                        $text = [string]$valueNode.InnerText
                    }
                    if ($type -eq 's') {
                        $index = 0
                        if ([int]::TryParse($text, [ref]$index) -and $index -ge 0 -and $index -lt $shared.Count) {
                            $text = [string]$shared[$index]
                        }
                        else {
                            $text = ''
                        }
                    }
                }
                $text = $text.Trim()
                if ($column -eq 10) {
                    $numero = $text
                }
                else {
                    $suiveur = $text
                }
            }
            if ([string]::IsNullOrWhiteSpace($numero) -or [string]::IsNullOrWhiteSpace($suiveur)) {
                continue
            }
            if ($numero -notmatch '\d') {
                continue
            }
            if (-not $map.ContainsKey($numero)) {
                $map[$numero] = $suiveur
            }
        }
        }
        catch {
            $warning = "Fichier pilotage illisible : $($_.Exception.Message)"
            if ($null -ne $Warnings) {
                [void]$Warnings.Add($warning)
            }
            Write-CommandeRamasseLog -Text "AVERTISSEMENT : $warning" -ForegroundColor DarkYellow -Messages $Messages
        }
    }
    finally {
        $zip.Dispose()
        Remove-Item -LiteralPath $temp -Force -ErrorAction SilentlyContinue
    }

    Write-CommandeRamasseLog -Text ("Pilotage : {0} suiveur(s) de marché ({1})" -f $map.Count, $PilotagePath) -ForegroundColor DarkCyan -Messages $Messages
    return $map
}

function ConvertTo-CommandeNumeroWithSa {
    param([AllowNull()][string]$Value)

    $text = ([string]$Value).Trim()
    if ([string]::IsNullOrWhiteSpace($text)) {
        return ''
    }
    if ($text.EndsWith('SA', [System.StringComparison]::OrdinalIgnoreCase)) {
        return $text.ToUpperInvariant()
    }
    return ($text + 'SA').ToUpperInvariant()
}

function Get-CommandeNumeroFromMethodeName {
    param([AllowNull()][string]$Name)

    $text = ([string]$Name).Trim()
    if ($text -match '(?i)(\d{9}SA)$') {
        return $Matches[1].ToUpperInvariant()
    }
    return ''
}

function Import-CommandeExportClientMap {
    param(
        [string]$Path,
        $Warnings,
        $Messages
    )

    $map = @{}
    if ([string]::IsNullOrWhiteSpace($Path)) {
        return $map
    }
    if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) {
        $warning = "Export clients introuvable : $Path"
        if ($null -ne $Warnings) {
            [void]$Warnings.Add($warning)
        }
        Write-CommandeRamasseLog -Text "AVERTISSEMENT : $warning" -ForegroundColor DarkYellow -Messages $Messages
        return $map
    }

    try {
        $lines = [System.IO.File]::ReadAllLines($Path, [System.Text.Encoding]::UTF8)
    }
    catch {
        $warning = "Export clients illisible : $($_.Exception.Message)"
        if ($null -ne $Warnings) {
            [void]$Warnings.Add($warning)
        }
        Write-CommandeRamasseLog -Text "AVERTISSEMENT : $warning" -ForegroundColor DarkYellow -Messages $Messages
        return $map
    }

    $headerSkipped = $false
    foreach ($line in $lines) {
        if ([string]::IsNullOrWhiteSpace($line)) {
            continue
        }
        $parts = $line.Split(';')
        if ($parts.Count -lt 8) {
            continue
        }
        $van = $parts[0].Trim().Trim('"')
        $client = $parts[2].Trim().Trim('"')
        $vp = $parts[5].Trim().Trim('"')
        $numero = ConvertTo-CommandeNumeroWithSa -Value ($parts[7].Trim().Trim('"'))
        if (-not $headerSkipped) {
            $headerSkipped = $true
            if ($van.Equals('VAN', [System.StringComparison]::OrdinalIgnoreCase)) {
                continue
            }
        }
        if ([string]::IsNullOrWhiteSpace($numero) -or $numero -notmatch '\d') {
            continue
        }

        if (-not $map.ContainsKey($numero)) {
            $map[$numero] = [PSCustomObject]@{
                Client  = $client
                PartNbr = $vp
                VANs    = (New-Object System.Collections.Generic.List[string])
            }
        }
        $entry = $map[$numero]
        if ([string]::IsNullOrWhiteSpace([string]$entry.Client) -and -not [string]::IsNullOrWhiteSpace($client)) {
            $entry.Client = $client
        }
        if ([string]::IsNullOrWhiteSpace([string]$entry.PartNbr) -and -not [string]::IsNullOrWhiteSpace($vp)) {
            $entry.PartNbr = $vp
        }
        if (-not [string]::IsNullOrWhiteSpace($van) -and -not $entry.VANs.Contains($van)) {
            [void]$entry.VANs.Add($van)
        }
    }

    Write-CommandeRamasseLog -Text ("Export clients : {0} commande(s) ({1})" -f $map.Count, $Path) -ForegroundColor DarkCyan -Messages $Messages
    return $map
}

function Add-CommandeMethodeComplements {
    param(
        $Commandes,
        [string]$MethodeFolder,
        [string]$ExportClientPath,
        $ModeleMap,
        $Warnings,
        $Messages
    )

    if ([string]::IsNullOrWhiteSpace($MethodeFolder) -or -not (Test-Path -LiteralPath $MethodeFolder -PathType Container)) {
        return
    }

    $known = @{}
    foreach ($commande in $Commandes) {
        $key = ([string]$commande.NumeroCommande).Trim().ToUpperInvariant()
        if (-not [string]::IsNullOrWhiteSpace($key)) {
            $known[$key] = $true
        }
    }

    $folders = New-Object System.Collections.Generic.List[object]
    $seenFolder = @{}
    foreach ($directory in (Get-ChildItem -LiteralPath $MethodeFolder -Directory -Recurse -ErrorAction SilentlyContinue)) {
        $numero = Get-CommandeNumeroFromMethodeName -Name $directory.Name
        if ([string]::IsNullOrWhiteSpace($numero) -or $seenFolder.ContainsKey($numero)) {
            continue
        }
        $seenFolder[$numero] = $true
        [void]$folders.Add([PSCustomObject]@{
            Numero = $numero
            Path   = $directory.FullName
        })
    }

    $missing = New-Object System.Collections.Generic.List[object]
    foreach ($folder in $folders) {
        if (-not $known.ContainsKey($folder.Numero)) {
            [void]$missing.Add($folder)
        }
    }

    if ($folders.Count -eq 0) {
        Write-CommandeRamasseLog -Text 'Méthodes : aucun dossier de commande (numéro en 9 chiffres suivi de SA).' -ForegroundColor DarkCyan -Messages $Messages
        return
    }
    if ($missing.Count -eq 0) {
        Write-CommandeRamasseLog -Text ("Méthodes : {0} commande(s), toutes déjà en base." -f $folders.Count) -ForegroundColor DarkCyan -Messages $Messages
        return
    }
    if ([string]::IsNullOrWhiteSpace($ExportClientPath) -or -not (Test-Path -LiteralPath $ExportClientPath -PathType Leaf)) {
        $warning = if ([string]::IsNullOrWhiteSpace($ExportClientPath)) {
            "Export clients non indiqué : {0} commande(s) méthodes absentes de la base." -f $missing.Count
        }
        else {
            "Export clients introuvable : $ExportClientPath ({0} commande(s) méthodes absentes de la base)." -f $missing.Count
        }
        if ($null -ne $Warnings) {
            [void]$Warnings.Add($warning)
        }
        Write-CommandeRamasseLog -Text "AVERTISSEMENT : $warning" -ForegroundColor DarkYellow -Messages $Messages
        return
    }

    $clientMap = Import-CommandeExportClientMap -Path $ExportClientPath -Warnings $Warnings -Messages $Messages
    $added = 0
    $withoutCsv = 0
    foreach ($folder in $missing) {
        if (-not $clientMap.ContainsKey($folder.Numero)) {
            $withoutCsv++
            $warning = ("Commande méthodes absente du CSV clients : {0}" -f $folder.Numero)
            if ($null -ne $Warnings) {
                [void]$Warnings.Add($warning)
            }
            Write-CommandeRamasseLog -Text "AVERTISSEMENT : $warning" -ForegroundColor DarkYellow -Messages $Messages
            continue
        }

        $source = $clientMap[$folder.Numero]
        $vans = @($source.VANs.ToArray())
        $modele = Resolve-CommandeModele -PartNbr ([string]$source.PartNbr) -ModeleMap $ModeleMap
        [void]$Commandes.Add([PSCustomObject]@{
            NumeroCommande = $folder.Numero
            AffaireDossier = ''
            PathCommande   = ''
            PathMethode    = $folder.Path
            SuiveurMarche  = ''
            Client         = [string]$source.Client
            PartNbr        = [string]$source.PartNbr
            Modele         = $modele
            VANs           = $vans
            Commentaires   = @()
            CTs            = @()
            OPTs           = @()
            Composants     = @()
        })
        $added++
        Write-CommandeRamasseLog -Text ("Ajout méthodes : {0} ({1} VAN, client {2})" -f $folder.Numero, @($vans).Count, $source.Client) -ForegroundColor DarkGreen -Messages $Messages
    }

    $already = $folders.Count - $missing.Count
    Write-CommandeRamasseLog -Text ("Méthodes : {0} dossier(s), {1} déjà en base, {2} ajoutée(s), {3} sans CSV." -f $folders.Count, $already, $added, $withoutCsv) -ForegroundColor DarkCyan -Messages $Messages
}

function Build-CommandeDatabase {
    param(
        [Parameter(Mandatory = $true)]
        [string]$RootFolder,
        [string]$RootFolderLarge,
        [string]$MethodeFolder,
        [string]$PilotagePath,
        [string]$ExportClientPath
    )

    $resolvedRoot = (Resolve-Path -LiteralPath $RootFolder).Path
    $messages = New-Object System.Collections.Generic.List[string]
    $warnings = New-Object System.Collections.Generic.List[string]
    $commandes = New-Object System.Collections.Generic.List[object]
    Write-CommandeRamasseLog -Text 'Ramassage commandes : recherche des paires Definition / Fiche...' -ForegroundColor DarkYellow -Messages $messages
    $pairList = New-Object System.Collections.Generic.List[object]
    foreach ($pair in @(Get-CommandeFilePairsFromRoot -RootFolder $resolvedRoot)) {
        [void]$pairList.Add($pair)
    }

    $resolvedRootLarge = ''
    if (-not [string]::IsNullOrWhiteSpace($RootFolderLarge)) {
        if (Test-Path -LiteralPath $RootFolderLarge -PathType Container) {
            $resolvedRootLarge = (Resolve-Path -LiteralPath $RootFolderLarge).Path
            $knownKeys = @{}
            foreach ($pair in $pairList) {
                $knownKeys[$pair.NumeroCommande.ToUpperInvariant()] = $true
            }

            $largePairs = @(Get-CommandeFilePairsFromRootLarge -RootFolder $resolvedRootLarge -MaxDepth 5)
            $addedLarge = 0
            foreach ($largePair in $largePairs) {
                $key = $largePair.NumeroCommande.ToUpperInvariant()
                if ($knownKeys.ContainsKey($key)) {
                    Write-CommandeRamasseLog -Text "INFO : $($largePair.NumeroCommande) déjà présente (dossier racine) — ignorée depuis racine large." -ForegroundColor DarkYellow -Messages $messages
                    continue
                }
                $knownKeys[$key] = $true
                [void]$pairList.Add($largePair)
                $addedLarge++
            }
            Write-CommandeRamasseLog -Text "Racine large : $($largePairs.Count) paire(s) trouvée(s), $addedLarge ajoutée(s) ($resolvedRootLarge, profondeur max 5)" -ForegroundColor DarkCyan -Messages $messages
        }
        else {
            [void]$warnings.Add("Dossier racine large introuvable : $RootFolderLarge")
            Write-CommandeRamasseLog -Text "AVERTISSEMENT : Dossier racine large introuvable : $RootFolderLarge" -ForegroundColor DarkYellow -Messages $messages
        }
    }

    $pairs = @($pairList.ToArray())
    $suiveurMap = Get-CommandeSuiveurMap -PilotagePath $PilotagePath -Warnings $warnings -Messages $messages
    $methodeMap = Get-CommandeMethodePathMap -MethodeFolder $MethodeFolder
    $modeleMap = Get-CommandeModeleMap
    $resolvedMethodeFolder = ''
    if (-not [string]::IsNullOrWhiteSpace($MethodeFolder) -and (Test-Path -LiteralPath $MethodeFolder -PathType Container)) {
        $resolvedMethodeFolder = (Resolve-Path -LiteralPath $MethodeFolder).Path
    }
    elseif (-not [string]::IsNullOrWhiteSpace($MethodeFolder)) {
        [void]$warnings.Add("Dossier méthodes introuvable : $MethodeFolder")
        Write-CommandeRamasseLog -Text "AVERTISSEMENT : Dossier méthodes introuvable : $MethodeFolder" -ForegroundColor DarkYellow -Messages $messages
    }

    if ($pairs.Count -eq 0) {
        [void]$warnings.Add("Aucun fichier *$script:CommandeDefinitionSuffix trouvé sous $resolvedRoot")
    }
    else {
        Write-CommandeRamasseLog -Text "Paires Definition/Fiche : $($pairs.Count) trouvée(s)" -ForegroundColor DarkCyan -Messages $messages
        foreach ($group in @($pairs | Group-Object AffaireDossier | Where-Object { $_.Count -gt 1 } | Sort-Object Name)) {
            $numeros = @($group.Group | ForEach-Object { $_.NumeroCommande }) -join ', '
            Write-CommandeRamasseLog -Text "Plusieurs commandes dans $($group.Name) : $numeros" -ForegroundColor DarkYellow -Messages $messages
        }
    }

    $methodeMatchCount = 0
    $modeleMatchCount = 0
    $suiveurMatchCount = 0
    $pairTotal = $pairs.Count
    $pairIndex = 0
    Write-CommandeRamasseLog -Text "Lecture des fichiers Definition / Fiche..." -ForegroundColor DarkYellow -Messages $messages
    foreach ($pair in $pairs) {
        $pairIndex++
        try {
            if (-not $pair.HasFiche) {
                $warning = "Fiche de constitution manquante pour $($pair.NumeroCommande) : $($pair.FichePath)"
                [void]$warnings.Add($warning)
                Write-CommandeRamasseLog -Text "AVERTISSEMENT : $warning" -ForegroundColor DarkYellow -Messages $messages
                continue
            }

            Write-CommandeRamasseLog -Text ("  [{0}/{1}] {2} ({3})" -f $pairIndex, $pairTotal, $pair.NumeroCommande, $pair.AffaireDossier)

            $definition = Parse-CommandeDefinitionFile -Path $pair.DefinitionPath
            $fiche = Parse-CommandeFicheConstitFile -Path $pair.FichePath
            $pathMethode = Resolve-CommandeMethodePath -MethodeMap $methodeMap -NumeroCommande $pair.NumeroCommande
            if (-not [string]::IsNullOrWhiteSpace($pathMethode)) {
                $methodeMatchCount++
            }

            $modele = Resolve-CommandeModele -PartNbr $fiche.PartNbr -ModeleMap $modeleMap
            if (-not [string]::IsNullOrWhiteSpace($modele)) {
                $modeleMatchCount++
            }

            $suiveur = ''
            if ($null -ne $suiveurMap -and $suiveurMap.ContainsKey([string]$pair.NumeroCommande)) {
                $suiveur = [string]$suiveurMap[[string]$pair.NumeroCommande]
            }
            if (-not [string]::IsNullOrWhiteSpace($suiveur)) {
                $suiveurMatchCount++
            }

            [void]$commandes.Add([PSCustomObject]@{
                NumeroCommande = $pair.NumeroCommande
                AffaireDossier = $pair.AffaireDossier
                PathCommande   = $pair.PathCommande
                PathMethode    = $pathMethode
                SuiveurMarche  = $suiveur
                Client         = $definition.Client
                PartNbr        = $fiche.PartNbr
                Modele         = $modele
                VANs           = @($definition.VANs)
                Commentaires   = @(ConvertTo-CommandeCommentaireList -Value $definition.Commentaires)
                CTs            = @($definition.CTs)
                OPTs           = @($definition.OPTs)
                Composants     = @($fiche.Composants)
            })

            Write-CommandeRamasseLog -Text "OK : $($pair.NumeroCommande) ($($pair.AffaireDossier))" -ForegroundColor DarkGreen -Messages $messages
        }
        catch {
            $errorMessage = "ERREUR : $($pair.NumeroCommande) - $($_.Exception.Message)"
            [void]$warnings.Add($errorMessage)
            Write-CommandeRamasseLog -Text $errorMessage -ForegroundColor Red -Messages $messages
        }
    }

    Add-CommandeMethodeComplements -Commandes $commandes -MethodeFolder $resolvedMethodeFolder -ExportClientPath $ExportClientPath -ModeleMap $modeleMap -Warnings $warnings -Messages $messages

    Write-CommandeRamasseLog -Text 'Creation des index...' -ForegroundColor DarkYellow -Messages $messages
    $commandeArray = @($commandes.ToArray())
    $indexes = New-CommandeSearchIndexes -Commandes $commandeArray

    if (-not [string]::IsNullOrWhiteSpace($resolvedMethodeFolder)) {
        $withoutMethode = $commandeArray.Count - $methodeMatchCount
        Write-CommandeRamasseLog -Text "Dossiers méthodes : $methodeMatchCount associé(s), $withoutMethode sans dossier ($resolvedMethodeFolder)" -ForegroundColor DarkCyan -Messages $messages
    }

    Write-CommandeRamasseLog -Text "Modèles : $modeleMatchCount associé(s) sur $($commandeArray.Count) commande(s)" -ForegroundColor DarkCyan -Messages $messages
    Write-CommandeRamasseLog -Text "Suiveurs de marché : $suiveurMatchCount commande(s) renseignée(s)" -ForegroundColor DarkCyan -Messages $messages

    return [PSCustomObject]@{
        RootFolder     = $resolvedRoot
        RootFolderLarge = $resolvedRootLarge
        MethodeFolder  = $resolvedMethodeFolder
        GeneratedAt    = (Get-Date).ToString('o')
        CommandeCount  = $commandeArray.Count
        Commandes      = $commandeArray
        Indexes        = $indexes
        Warnings       = @($warnings.ToArray())
        Messages       = @($messages.ToArray())
    }
}

function Export-CommandeDatabaseZip {
    param(
        [Parameter(Mandatory = $true)]
        [object]$Database,
        [Parameter(Mandatory = $true)]
        [string]$ZipPath
    )

    $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ('commandes-db-export-' + [Guid]::NewGuid().ToString('N'))
    New-Item -ItemType Directory -Path $tempRoot -Force | Out-Null
    Write-CommandeRamasseLog -Text ("Export ZIP : {0} commande(s) vers {1}" -f $Database.CommandeCount, $ZipPath) -ForegroundColor DarkYellow

    try {
        Write-CommandeRamasseLog -Text 'Serialisation JSON...' -ForegroundColor DarkGray
        $databasePayload = [PSCustomObject]@{
            RootFolder    = $Database.RootFolder
            MethodeFolder = $(if ($null -ne $Database.PSObject.Properties['MethodeFolder']) { $Database.MethodeFolder } else { '' })
            GeneratedAt   = $Database.GeneratedAt
            CommandeCount = $Database.CommandeCount
            Commandes     = @($Database.Commandes)
        }

        $manifestPayload = [PSCustomObject]@{
            RootFolder    = $Database.RootFolder
            GeneratedAt   = $Database.GeneratedAt
            CommandeCount = $Database.CommandeCount
            Warnings      = @($Database.Warnings)
        }

        $databaseJson = $databasePayload | ConvertTo-Json -Depth 12 -Compress:$false
        $manifestJson = $manifestPayload | ConvertTo-Json -Depth 6 -Compress:$false

        $databasePath = Join-Path $tempRoot $script:CommandeDatabaseJsonName
        $manifestPath = Join-Path $tempRoot $script:CommandeManifestJsonName

        [System.IO.File]::WriteAllText($databasePath, $databaseJson, (New-Object System.Text.UTF8Encoding $false))
        [System.IO.File]::WriteAllText($manifestPath, $manifestJson, (New-Object System.Text.UTF8Encoding $false))
        Write-CommandeRamasseLog -Text 'Compression de l''archive ZIP...' -ForegroundColor DarkGray

        $zipDirectory = Split-Path -Parent $ZipPath
        if (-not [string]::IsNullOrWhiteSpace($zipDirectory) -and -not (Test-Path -LiteralPath $zipDirectory)) {
            New-Item -ItemType Directory -Path $zipDirectory -Force | Out-Null
        }

        if (Test-Path -LiteralPath $ZipPath) {
            Remove-Item -LiteralPath $ZipPath -Force
        }

        [System.IO.Compression.ZipFile]::CreateFromDirectory($tempRoot, $ZipPath)
        Write-CommandeRamasseLog -Text "Archive écrite : $ZipPath" -ForegroundColor DarkCyan
    }
    finally {
        if (Test-Path -LiteralPath $tempRoot) {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force -ErrorAction SilentlyContinue
        }
    }
}

function Import-CommandeDatabaseZip {
    param(
        [Parameter(Mandatory = $true)]
        [string]$ZipPath
    )

    if (-not (Test-Path -LiteralPath $ZipPath)) {
        throw "Archive introuvable : $ZipPath"
    }

    $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ('commandes-db-import-' + [Guid]::NewGuid().ToString('N'))
    New-Item -ItemType Directory -Path $tempRoot -Force | Out-Null

    try {
        [System.IO.Compression.ZipFile]::ExtractToDirectory($ZipPath, $tempRoot)
        $databasePath = Join-Path $tempRoot $script:CommandeDatabaseJsonName
        if (-not (Test-Path -LiteralPath $databasePath)) {
            throw "Fichier $($script:CommandeDatabaseJsonName) introuvable dans l'archive."
        }

        $databaseJson = Read-CommandeFileText -Path $databasePath
        $databasePayload = $databaseJson | ConvertFrom-Json

        $commandes = if ($databasePayload.Commandes -is [System.Array]) {
            @($databasePayload.Commandes)
        }
        elseif ($null -ne $databasePayload.Commandes) {
            @($databasePayload.Commandes)
        }
        else {
            @()
        }

        foreach ($commande in $commandes) {
            $commande.Commentaires = @(ConvertTo-CommandeCommentaireList -Value $commande.Commentaires)
        }

        $indexes = New-CommandeSearchIndexes -Commandes $commandes

        $warnings = @()
        $manifestPath = Join-Path $tempRoot $script:CommandeManifestJsonName
        if (Test-Path -LiteralPath $manifestPath) {
            $manifestJson = Read-CommandeFileText -Path $manifestPath
            $manifestPayload = $manifestJson | ConvertFrom-Json
            if ($null -ne $manifestPayload.Warnings) {
                $warnings = @($manifestPayload.Warnings)
            }
        }

        $methodeFolder = ''
        if ($null -ne $databasePayload.PSObject.Properties['MethodeFolder']) {
            $methodeFolder = [string]$databasePayload.MethodeFolder
        }

        return [PSCustomObject]@{
            RootFolder     = [string]$databasePayload.RootFolder
            MethodeFolder  = $methodeFolder
            GeneratedAt    = [string]$databasePayload.GeneratedAt
            CommandeCount  = [int]$databasePayload.CommandeCount
            Commandes      = $commandes
            Indexes        = $indexes
            Warnings       = $warnings
            Messages       = @("Base chargée depuis $ZipPath ($([int]$databasePayload.CommandeCount) commande(s)).")
        }
    }
    finally {
        if (Test-Path -LiteralPath $tempRoot) {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force -ErrorAction SilentlyContinue
        }
    }
}

function Normalize-CommandeSearchQuery {
    param(
        [AllowNull()]
        [AllowEmptyString()]
        [string]$Query
    )

    if ([string]::IsNullOrWhiteSpace($Query)) {
        return ''
    }

    return $Query.Trim()
}

function Get-CommandeSearchMode {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Query
    )

    $normalized = Normalize-CommandeSearchQuery -Query $Query
    if ($normalized -match '^\d{8}$' -or $normalized -match '^\d{10}$') {
        return 'VAN'
    }

    if ($normalized -match '^[A-Za-z0-9]{14}$') {
        return 'PartNbr'
    }

    return 'NumeroCommande'
}

function Find-Commandes {
    param(
        [Parameter(Mandatory = $true)]
        [object]$Database,
        [Parameter(Mandatory = $true)]
        [string]$Query
    )

    if ($null -eq $Database -or $null -eq $Database.Indexes) {
        return @()
    }

    $normalized = Normalize-CommandeSearchQuery -Query $Query
    if ([string]::IsNullOrWhiteSpace($normalized)) {
        return @()
    }

    $mode = Get-CommandeSearchMode -Query $normalized
    $results = New-Object System.Collections.Generic.List[object]

    switch ($mode) {
        'VAN' {
            $vanKey = Normalize-CommandeVanQuery -Query $normalized
            if ($null -ne $Database.Indexes.ByVAN -and $Database.Indexes.ByVAN.ContainsKey($vanKey)) {
                $matches = $Database.Indexes.ByVAN[$vanKey]
                if ($matches -is [System.Collections.IEnumerable] -and -not ($matches -is [string])) {
                    foreach ($item in $matches) {
                        [void]$results.Add($item)
                    }
                }
                else {
                    [void]$results.Add($matches)
                }
            }
        }
        'PartNbr' {
            $key = $normalized.ToUpperInvariant()
            if ($Database.Indexes.ByPartNbr.ContainsKey($key)) {
                [void]$results.Add($Database.Indexes.ByPartNbr[$key])
            }
        }
        default {
            $key = $normalized.ToUpperInvariant()
            if ($Database.Indexes.ByNumeroCommande.ContainsKey($key)) {
                [void]$results.Add($Database.Indexes.ByNumeroCommande[$key])
            }
            elseif (-not $key.EndsWith('SA')) {
                $saKey = $key + 'SA'
                if ($Database.Indexes.ByNumeroCommande.ContainsKey($saKey)) {
                    [void]$results.Add($Database.Indexes.ByNumeroCommande[$saKey])
                }
            }
        }
    }

    return @($results.ToArray())
}

function Find-CommandeSingle {
    param(
        [Parameter(Mandatory = $true)]
        [object]$Database,
        [Parameter(Mandatory = $true)]
        [string]$Query
    )

    $results = @(Find-Commandes -Database $Database -Query $Query)
    if ($results.Count -eq 0) {
        return $null
    }

    return $results[0]
}

function Format-CommandeCtLine {
    param(
        [Parameter(Mandatory = $true)]
        [object]$Ct
    )

    return "$($Ct.Code)|$($Ct.Description)"
}

function Parse-CommandeCommentaire {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Commentaire
    )

    if ($Commentaire -match '^\*(\d+\s+-\s*\d+)\s+-\s*(.*)$') {
        return [PSCustomObject]@{
            Numero      = $Matches[1].Trim()
            Description = $Matches[2].Trim()
            Raw         = $Commentaire
        }
    }

    return [PSCustomObject]@{
        Numero      = $Commentaire.Trim()
        Description = ''
        Raw         = $Commentaire
    }
}

function ConvertTo-CommandeDiffItemList {
    param($Value)

    if ($null -eq $Value) {
        return @()
    }

    $queue = New-Object System.Collections.Generic.Queue[object]
    $queue.Enqueue($Value)

    $items = New-Object System.Collections.Generic.List[string]
    while ($queue.Count -gt 0) {
        $current = $queue.Dequeue()
        if ($null -eq $current) {
            continue
        }

        if ($current -is [string]) {
            [void]$items.Add($current)
            continue
        }

        if ($current -is [System.Collections.IEnumerable]) {
            foreach ($entry in $current) {
                $queue.Enqueue($entry)
            }
            continue
        }

        [void]$items.Add([string]$current)
    }

    return @($items.ToArray())
}

function Get-CommandeDiffItemCount {
    param($Value)

    return @(ConvertTo-CommandeDiffItemList -Value $Value).Count
}

function New-CommandeSideDiffResult {
    param(
        [string[]]$OnlyLeft,
        [string[]]$OnlyRight
    )

    return [PSCustomObject]@{
        OnlyLeft  = @($OnlyLeft)
        OnlyRight = @($OnlyRight)
    }
}

function Compare-CommandeCommentaireListDiff {
    param(
        [object[]]$Left,
        [object[]]$Right
    )

    $leftMap = @{}
    $rightMap = @{}

    foreach ($item in (ConvertTo-CommandeCommentaireList -Value $Left)) {
        $text = Get-CommandeCommentaireText -Commentaire $item
        $parsed = Parse-CommandeCommentaire -Commentaire $text
        if (-not $leftMap.ContainsKey($parsed.Numero)) {
            $leftMap[$parsed.Numero] = $parsed
        }
    }

    foreach ($item in (ConvertTo-CommandeCommentaireList -Value $Right)) {
        $text = Get-CommandeCommentaireText -Commentaire $item
        $parsed = Parse-CommandeCommentaire -Commentaire $text
        if (-not $rightMap.ContainsKey($parsed.Numero)) {
            $rightMap[$parsed.Numero] = $parsed
        }
    }

    $onlyLeft = New-Object System.Collections.Generic.List[string]
    $onlyRight = New-Object System.Collections.Generic.List[string]

    foreach ($numero in @($leftMap.Keys)) {
        if (-not $rightMap.ContainsKey($numero)) {
            [void]$onlyLeft.Add($leftMap[$numero].Raw)
            continue
        }

        if ($leftMap[$numero].Description -ne $rightMap[$numero].Description) {
            [void]$onlyLeft.Add($leftMap[$numero].Raw)
            [void]$onlyRight.Add($rightMap[$numero].Raw)
        }
    }

    foreach ($numero in @($rightMap.Keys)) {
        if (-not $leftMap.ContainsKey($numero)) {
            [void]$onlyRight.Add($rightMap[$numero].Raw)
        }
    }

    $sortCommentaireDiff = {
        param([string]$Line)
        return (Parse-CommandeCommentaire -Commentaire $Line).Numero
    }

    return New-CommandeSideDiffResult -OnlyLeft @($onlyLeft.ToArray() | Sort-Object { & $sortCommentaireDiff $_ }) -OnlyRight @($onlyRight.ToArray() | Sort-Object { & $sortCommentaireDiff $_ })
}

function Get-CommandeAvailablePairCount {
    param(
        [Parameter(Mandatory = $true)]
        [string]$RootFolder,
        [string]$RootFolderLarge
    )

    $count = 0
    if (Test-Path -LiteralPath $RootFolder -PathType Container) {
        $count += @((Get-CommandeFilePairsFromRoot -RootFolder $RootFolder) | Where-Object { $_.HasFiche }).Count
    }

    if (-not [string]::IsNullOrWhiteSpace($RootFolderLarge) -and (Test-Path -LiteralPath $RootFolderLarge -PathType Container)) {
        $known = @{}
        if (Test-Path -LiteralPath $RootFolder -PathType Container) {
            foreach ($pair in @(Get-CommandeFilePairsFromRoot -RootFolder $RootFolder)) {
                $known[$pair.NumeroCommande.ToUpperInvariant()] = $true
            }
        }
        foreach ($pair in @(Get-CommandeFilePairsFromRootLarge -RootFolder $RootFolderLarge -MaxDepth 5 | Where-Object { $_.HasFiche })) {
            $key = $pair.NumeroCommande.ToUpperInvariant()
            if (-not $known.ContainsKey($key)) {
                $count++
                $known[$key] = $true
            }
        }
    }

    return $count
}

function Compare-CommandeStringListDiff {
    param(
        [object[]]$Left,
        [object[]]$Right
    )

    $leftItems = @(ConvertTo-CommandeStringList -Value $Left)
    $rightItems = @(ConvertTo-CommandeStringList -Value $Right)
    $leftLookup = @{}
    $rightLookup = @{}

    foreach ($item in $leftItems) {
        $leftLookup[$item] = $true
    }

    foreach ($item in $rightItems) {
        $rightLookup[$item] = $true
    }

    $onlyLeft = New-Object System.Collections.Generic.List[string]
    $onlyRight = New-Object System.Collections.Generic.List[string]

    foreach ($item in $leftItems) {
        if (-not $rightLookup.ContainsKey($item)) {
            [void]$onlyLeft.Add($item)
        }
    }

    foreach ($item in $rightItems) {
        if (-not $leftLookup.ContainsKey($item)) {
            [void]$onlyRight.Add($item)
        }
    }

    return New-CommandeSideDiffResult -OnlyLeft @($onlyLeft.ToArray()) -OnlyRight @($onlyRight.ToArray())
}

function Compare-CommandeCtListDiff {
    param(
        [object[]]$Left,
        [object[]]$Right
    )

    $leftMap = @{}
    $rightMap = @{}

    foreach ($ct in @($Left)) {
        if (-not $leftMap.ContainsKey($ct.Code)) {
            $leftMap[$ct.Code] = $ct
        }
    }

    foreach ($ct in @($Right)) {
        if (-not $rightMap.ContainsKey($ct.Code)) {
            $rightMap[$ct.Code] = $ct
        }
    }

    $leftCodes = @{}
    $rightCodes = @{}
    foreach ($code in @($leftMap.Keys)) {
        $leftCodes[$code] = $true
    }
    foreach ($code in @($rightMap.Keys)) {
        $rightCodes[$code] = $true
    }

    $onlyLeft = New-Object System.Collections.Generic.List[string]
    $onlyRight = New-Object System.Collections.Generic.List[string]

    foreach ($code in @($leftMap.Keys)) {
        if (-not $rightCodes.ContainsKey($code)) {
            [void]$onlyLeft.Add((Format-CommandeCtLine -Ct $leftMap[$code]))
        }
    }

    foreach ($code in @($rightMap.Keys)) {
        if (-not $leftCodes.ContainsKey($code)) {
            [void]$onlyRight.Add((Format-CommandeCtLine -Ct $rightMap[$code]))
        }
    }

    return New-CommandeSideDiffResult -OnlyLeft @($onlyLeft.ToArray()) -OnlyRight @($onlyRight.ToArray())
}

function Format-CommandeFlfLine {
    param(
        [Parameter(Mandatory = $true)]
        [object]$Composant
    )

    $flf = [string]$Composant.FLF
    $designation = [string]$Composant.Designation
    $ft = [string]$Composant.FT
    $flg = [string]$Composant.FLG
    $quantite = [string]$Composant.Quantite

    $line = $flf
    if (-not [string]::IsNullOrWhiteSpace($designation)) {
        $line += " - $designation"
    }
    if (-not [string]::IsNullOrWhiteSpace($ft)) {
        $line += " | FT : $ft"
    }
    if (-not [string]::IsNullOrWhiteSpace($flg)) {
        $line += " | FLG : $flg"
    }
    if (-not [string]::IsNullOrWhiteSpace($quantite)) {
        $line += " | Qt" + [char]233 + " : $quantite"
    }

    return $line
}

function Test-CommandeFlfQuantitiesEqual {
    param(
        [string]$Left,
        [string]$Right
    )

    $leftTrimmed = if ($null -eq $Left) { '' } else { $Left.Trim() }
    $rightTrimmed = if ($null -eq $Right) { '' } else { $Right.Trim() }

    if ($leftTrimmed -eq $rightTrimmed) {
        return $true
    }

    $leftNumber = 0.0
    $rightNumber = 0.0
    $leftIsNumber = [double]::TryParse(
        $leftTrimmed,
        [System.Globalization.NumberStyles]::Any,
        [System.Globalization.CultureInfo]::InvariantCulture,
        [ref]$leftNumber)
    $rightIsNumber = [double]::TryParse(
        $rightTrimmed,
        [System.Globalization.NumberStyles]::Any,
        [System.Globalization.CultureInfo]::InvariantCulture,
        [ref]$rightNumber)

    if ($leftIsNumber -and $rightIsNumber) {
        return [Math]::Abs($leftNumber - $rightNumber) -lt 0.0000001
    }

    return $false
}

function Format-CommandeFlfQuantityDiffLine {
    param(
        [Parameter(Mandatory = $true)]
        [object]$LeftComposant,
        [Parameter(Mandatory = $true)]
        [object]$RightComposant
    )

    $flf = [string]$LeftComposant.FLF
    $designation = [string]$LeftComposant.Designation
    $leftQty = [string]$LeftComposant.Quantite
    $rightQty = [string]$RightComposant.Quantite

    $line = $flf
    if (-not [string]::IsNullOrWhiteSpace($designation)) {
        $line += " - $designation"
    }

    return ($line + ' | ' + [char]233 + "cart quantit" + [char]233 + " : $leftQty vs $rightQty")
}

function Compare-CommandeFlfListDiff {
    param(
        [object[]]$Left,
        [object[]]$Right
    )

    $leftMap = @{}
    $rightMap = @{}

    foreach ($composant in @($Left)) {
        $flf = [string]$composant.FLF
        if ([string]::IsNullOrWhiteSpace($flf) -or $leftMap.ContainsKey($flf)) {
            continue
        }

        $leftMap[$flf] = $composant
    }

    foreach ($composant in @($Right)) {
        $flf = [string]$composant.FLF
        if ([string]::IsNullOrWhiteSpace($flf) -or $rightMap.ContainsKey($flf)) {
            continue
        }

        $rightMap[$flf] = $composant
    }

    $onlyLeft = New-Object System.Collections.Generic.List[string]
    $onlyRight = New-Object System.Collections.Generic.List[string]
    $quantityDiffs = New-Object System.Collections.Generic.List[string]

    foreach ($flf in @($leftMap.Keys | Sort-Object)) {
        if (-not $rightMap.ContainsKey($flf)) {
            [void]$onlyLeft.Add((Format-CommandeFlfLine -Composant $leftMap[$flf]))
            continue
        }

        if (-not (Test-CommandeFlfQuantitiesEqual -Left ([string]$leftMap[$flf].Quantite) -Right ([string]$rightMap[$flf].Quantite))) {
            [void]$quantityDiffs.Add((Format-CommandeFlfQuantityDiffLine -LeftComposant $leftMap[$flf] -RightComposant $rightMap[$flf]))
        }
    }

    foreach ($flf in @($rightMap.Keys | Sort-Object)) {
        if (-not $leftMap.ContainsKey($flf)) {
            [void]$onlyRight.Add((Format-CommandeFlfLine -Composant $rightMap[$flf]))
        }
    }

    return [PSCustomObject]@{
        OnlyLeft       = @($onlyLeft.ToArray())
        OnlyRight      = @($onlyRight.ToArray())
        QuantityDiffs  = @($quantityDiffs.ToArray())
    }
}

function Compare-Commandes {
    param(
        [Parameter(Mandatory = $true)]
        [object]$CommandeLeft,
        [Parameter(Mandatory = $true)]
        [object]$CommandeRight
    )

    return [PSCustomObject]@{
        LeftHeader   = "$($CommandeLeft.NumeroCommande) / $($CommandeLeft.PartNbr)"
        RightHeader  = "$($CommandeRight.NumeroCommande) / $($CommandeRight.PartNbr)"
        Commentaires = Compare-CommandeCommentaireListDiff -Left $CommandeLeft.Commentaires -Right $CommandeRight.Commentaires
        CTs          = Compare-CommandeCtListDiff -Left $CommandeLeft.CTs -Right $CommandeRight.CTs
        OPTs         = Compare-CommandeStringListDiff -Left $CommandeLeft.OPTs -Right $CommandeRight.OPTs
        FLFs         = Compare-CommandeFlfListDiff -Left $CommandeLeft.Composants -Right $CommandeRight.Composants
    }
}

function Format-CommandeComparisonColumnText {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Header,
        [Parameter(Mandatory = $true)]
        [object]$CommentairesDiff,
        [Parameter(Mandatory = $true)]
        [object]$CtsDiff,
        [Parameter(Mandatory = $true)]
        [object]$OptsDiff,
        [Parameter(Mandatory = $true)]
        [object]$FlfsDiff,
        [Parameter(Mandatory = $true)]
        [ValidateSet('Left', 'Right')]
        [string]$Side,
        [Parameter(Mandatory = $true)]
        [string]$SideCommandeNumero,
        [bool]$IncludeCommandHeader = $true,
        [object]$Score,

        [ValidateSet('OPT-CT', 'FLF')]
        [string]$Mode = 'OPT-CT'
    )

    $lines = New-Object System.Collections.Generic.List[string]
    if ($IncludeCommandHeader) {
        [void]$lines.Add($Header)
        [void]$lines.Add('')
    }

    if ($null -ne $Score) {
        [void]$lines.Add((Format-CommandeSimilarityScoreLine -Score $Score))
        [void]$lines.Add('')
    }

    $flfSideItems = if ($Side -eq 'Left') {
        ConvertTo-CommandeDiffItemList -Value $FlfsDiff.OnlyLeft
    }
    else {
        ConvertTo-CommandeDiffItemList -Value $FlfsDiff.OnlyRight
    }
    $flfQuantityItems = @()
    if ($null -ne $FlfsDiff.PSObject.Properties['QuantityDiffs']) {
        $flfQuantityItems = @(ConvertTo-CommandeDiffItemList -Value $FlfsDiff.QuantityDiffs)
    }
    $flfItems = @($flfSideItems) + @($flfQuantityItems)

    $sideItems = @{
        Commentaires = if ($Side -eq 'Left') { ConvertTo-CommandeDiffItemList -Value $CommentairesDiff.OnlyLeft } else { ConvertTo-CommandeDiffItemList -Value $CommentairesDiff.OnlyRight }
        CT           = if ($Side -eq 'Left') { ConvertTo-CommandeDiffItemList -Value $CtsDiff.OnlyLeft } else { ConvertTo-CommandeDiffItemList -Value $CtsDiff.OnlyRight }
        OPT          = if ($Side -eq 'Left') { ConvertTo-CommandeDiffItemList -Value $OptsDiff.OnlyLeft } else { ConvertTo-CommandeDiffItemList -Value $OptsDiff.OnlyRight }
        FLF          = $flfItems
    }

    $sectionTitles = if ($Mode -eq 'FLF') {
        @('FLF')
    }
    else {
        @('Commentaires', 'CT', 'OPT')
    }

    foreach ($sectionTitle in $sectionTitles) {
        $items = @(ConvertTo-CommandeDiffItemList -Value $sideItems[$sectionTitle])
        $itemCount = $items.Count
        [void]$lines.Add("--- $sectionTitle (propres " + [char]224 + " $SideCommandeNumero : $itemCount " + [char]233 + "cart$(if ($itemCount -gt 1) { 's' } else { '' })) ---")
        if ($itemCount -eq 0) {
            [void]$lines.Add('(aucun ' + [char]233 + 'cart)')
        }
        else {
            foreach ($item in $items) {
                [void]$lines.Add($item)
            }
        }
        [void]$lines.Add('')
    }

    return ($lines.ToArray() -join [Environment]::NewLine).TrimEnd()
}

function Format-CommandeIdentityLine {
    param(
        [Parameter(Mandatory = $true)]
        [object]$Commande
    )

    $parts = New-Object System.Collections.Generic.List[string]
    [void]$parts.Add([string]$Commande.NumeroCommande)

    $modele = Get-CommandeTextProperty -Commande $Commande -Name 'Modele'
    if (-not [string]::IsNullOrWhiteSpace($modele)) {
        [void]$parts.Add($modele)
    }

    $vans = @(ConvertTo-CommandeStringList -Value $Commande.VANs)
    $firstVan = if ($vans.Count -gt 0) { $vans[0] } else { '' }
    if (-not [string]::IsNullOrWhiteSpace($firstVan)) {
        [void]$parts.Add($firstVan)
    }

    $affaire = Get-CommandeTextProperty -Commande $Commande -Name 'AffaireDossier'
    if (-not [string]::IsNullOrWhiteSpace($affaire)) {
        [void]$parts.Add($affaire)
    }

    return ($parts.ToArray() -join ' / ')
}

function Get-CommandeSimilarityScore {
    param(
        [Parameter(Mandatory = $true)]
        [object]$Comparison,

        [ValidateSet('OPT-CT', 'FLF')]
        [string]$Mode = 'OPT-CT'
    )

    $commentairesLeft = Get-CommandeDiffItemCount -Value $Comparison.Commentaires.OnlyLeft
    $commentairesRight = Get-CommandeDiffItemCount -Value $Comparison.Commentaires.OnlyRight
    $ctsLeft = Get-CommandeDiffItemCount -Value $Comparison.CTs.OnlyLeft
    $ctsRight = Get-CommandeDiffItemCount -Value $Comparison.CTs.OnlyRight
    $optsLeft = Get-CommandeDiffItemCount -Value $Comparison.OPTs.OnlyLeft
    $optsRight = Get-CommandeDiffItemCount -Value $Comparison.OPTs.OnlyRight
    $flfsLeft = Get-CommandeDiffItemCount -Value $Comparison.FLFs.OnlyLeft
    $flfsRight = Get-CommandeDiffItemCount -Value $Comparison.FLFs.OnlyRight
    $flfsQuantity = 0
    if ($null -ne $Comparison.FLFs.PSObject.Properties['QuantityDiffs']) {
        $flfsQuantity = Get-CommandeDiffItemCount -Value $Comparison.FLFs.QuantityDiffs
    }

    $commentaires = $commentairesLeft + $commentairesRight
    $cts = $ctsLeft + $ctsRight
    $opts = $optsLeft + $optsRight
    $flfsPresence = $flfsLeft + $flfsRight
    $total = if ($Mode -eq 'FLF') {
        $flfsPresence + $flfsQuantity
    }
    else {
        $commentaires + $cts + $opts
    }

    return [PSCustomObject]@{
        Mode              = $Mode
        CommentairesLeft  = $commentairesLeft
        CommentairesRight = $commentairesRight
        Commentaires      = $commentaires
        CtsLeft           = $ctsLeft
        CtsRight          = $ctsRight
        CTs               = $cts
        OptsLeft          = $optsLeft
        OptsRight         = $optsRight
        OPTs              = $opts
        FlfsLeft          = $flfsLeft
        FlfsRight         = $flfsRight
        FlfsPresence      = $flfsPresence
        FlfsQuantity      = $flfsQuantity
        FLFs              = $flfsPresence + $flfsQuantity
        Total             = $total
    }
}

function Format-CommandeScorePart {
    param(
        [int]$Left,
        [int]$Right
    )

    return "$Left+$Right=$($Left + $Right)"
}

function Format-CommandeSimilarityScoreLine {
    param(
        [Parameter(Mandatory = $true)]
        [object]$Score
    )

    $mode = 'OPT-CT'
    if ($null -ne $Score.PSObject.Properties['Mode'] -and -not [string]::IsNullOrWhiteSpace([string]$Score.Mode)) {
        $mode = [string]$Score.Mode
    }

    if ($mode -eq 'FLF') {
        $presence = Format-CommandeScorePart -Left $Score.FlfsLeft -Right $Score.FlfsRight
        return ("Facteur d'" + [char]233 + "carts : $($Score.Total)  (mode FLF : pr" + [char]233 + "sence $presence + quantit" + [char]233 + "s $($Score.FlfsQuantity))")
    }

    $commentaires = Format-CommandeScorePart -Left $Score.CommentairesLeft -Right $Score.CommentairesRight
    $cts = Format-CommandeScorePart -Left $Score.CtsLeft -Right $Score.CtsRight
    $opts = Format-CommandeScorePart -Left $Score.OptsLeft -Right $Score.OptsRight
    return ("Facteur d'" + [char]233 + "carts : $($Score.Total)  (mode OPT-CT : commentaires $commentaires + CT $cts + OPT $opts)")
}

function Test-CommandeSameNumero {
    param(
        [object]$Left,
        [object]$Right
    )

    if ($null -eq $Left -or $null -eq $Right) {
        return $false
    }

    $leftNumero = ([string]$Left.NumeroCommande).Trim().ToUpperInvariant()
    $rightNumero = ([string]$Right.NumeroCommande).Trim().ToUpperInvariant()
    if ([string]::IsNullOrWhiteSpace($leftNumero) -or [string]::IsNullOrWhiteSpace($rightNumero)) {
        return $false
    }

    return $leftNumero -eq $rightNumero
}

function Test-CommandeSameModele {
    param(
        [object]$Left,
        [object]$Right
    )

    if ($null -eq $Left -or $null -eq $Right) {
        return $false
    }

    $leftModele = (Get-CommandeTextProperty -Commande $Left -Name 'Modele').Trim().ToUpperInvariant()
    $rightModele = (Get-CommandeTextProperty -Commande $Right -Name 'Modele').Trim().ToUpperInvariant()
    if ([string]::IsNullOrWhiteSpace($leftModele) -or [string]::IsNullOrWhiteSpace($rightModele)) {
        return $false
    }

    return $leftModele -eq $rightModele
}

function Test-CommandeFirstVanSmallerThan {
    param(
        [Parameter(Mandatory = $true)]
        [object]$Candidate,
        [Parameter(Mandatory = $true)]
        [object]$Reference
    )

    $referenceVan = Get-CommandeFirstVan -Commande $Reference
    $candidateVan = Get-CommandeFirstVan -Commande $Candidate
    if ([string]::IsNullOrWhiteSpace($referenceVan) -or [string]::IsNullOrWhiteSpace($candidateVan)) {
        return $false
    }

    $referenceNorm = ConvertTo-CommandeVanNumber -Value $referenceVan
    $candidateNorm = ConvertTo-CommandeVanNumber -Value $candidateVan
    $referenceNumber = [int64]0
    $candidateNumber = [int64]0
    if ([int64]::TryParse($referenceNorm, [ref]$referenceNumber) -and [int64]::TryParse($candidateNorm, [ref]$candidateNumber)) {
        return $candidateNumber -lt $referenceNumber
    }

    return ([string]::Compare($candidateNorm, $referenceNorm, [StringComparison]::OrdinalIgnoreCase) -lt 0)
}

function Find-CommandesBySimilarity {
    param(
        [Parameter(Mandatory = $true)]
        [object]$Database,
        [Parameter(Mandatory = $true)]
        [object]$Commande,
        [int]$MaxResults = 5,
        [switch]$SameModele,
        [switch]$SmallerVan,

        [ValidateSet('OPT-CT', 'FLF')]
        [string]$Mode = 'OPT-CT'
    )

    if ($MaxResults -lt 1) {
        $MaxResults = 5
    }

    if ($null -eq $Database -or $null -eq $Database.Commandes) {
        return @()
    }

    $results = New-Object System.Collections.Generic.List[object]
    foreach ($candidate in @($Database.Commandes)) {
        if (Test-CommandeSameNumero -Left $Commande -Right $candidate) {
            continue
        }

        if ($SameModele -and -not (Test-CommandeSameModele -Left $Commande -Right $candidate)) {
            continue
        }

        if ($SmallerVan -and -not (Test-CommandeFirstVanSmallerThan -Candidate $candidate -Reference $Commande)) {
            continue
        }

        try {
            $comparison = Compare-Commandes -CommandeLeft $Commande -CommandeRight $candidate
            $score = Get-CommandeSimilarityScore -Comparison $comparison -Mode $Mode
            [void]$results.Add([PSCustomObject]@{
                Commande   = $candidate
                Comparison = $comparison
                Score      = $score
                Total      = [int]$score.Total
                Mode       = $Mode
            })
        }
        catch {
            continue
        }
    }

    return @($results | Sort-Object Total, { $_.Commande.NumeroCommande } | Select-Object -First $MaxResults)
}

function Get-CommandeSimilarityDiffSectionLines {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Title,
        [Parameter(Mandatory = $true)]
        [string]$SourceNumero,
        [Parameter(Mandatory = $true)]
        [string]$CandidateNumero,
        [object]$Diff,

        [string[]]$QuantityDiffs = @()
    )

    $sourceItems = @(ConvertTo-CommandeDiffItemList -Value $Diff.OnlyLeft)
    $candidateItems = @(ConvertTo-CommandeDiffItemList -Value $Diff.OnlyRight)
    $quantityItems = @(ConvertTo-CommandeDiffItemList -Value $QuantityDiffs)
    $sectionLines = New-Object System.Collections.Generic.List[string]
    [void]$sectionLines.Add("--- $Title ---")
    [void]$sectionLines.Add("Propres " + [char]224 + " ${SourceNumero} ($($sourceItems.Count)) :")
    if ($sourceItems.Count -eq 0) {
        [void]$sectionLines.Add('(aucun)')
    }
    else {
        foreach ($item in $sourceItems) {
            [void]$sectionLines.Add("  $item")
        }
    }

    [void]$sectionLines.Add("Propres " + [char]224 + " ${CandidateNumero} ($($candidateItems.Count)) :")
    if ($candidateItems.Count -eq 0) {
        [void]$sectionLines.Add('(aucun)')
    }
    else {
        foreach ($item in $candidateItems) {
            [void]$sectionLines.Add("  $item")
        }
    }

    if ($quantityItems.Count -gt 0) {
        [void]$sectionLines.Add(("Ecarts de quantit" + [char]233 + " ($($quantityItems.Count)) :"))
        foreach ($item in $quantityItems) {
            [void]$sectionLines.Add("  $item")
        }
    }

    return @($sectionLines.ToArray())
}

function Format-CommandeSimilarityResultText {
    param(
        [Parameter(Mandatory = $true)]
        [object]$Commande,
        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [object[]]$Results,
        [switch]$SameModele,
        [switch]$SmallerVan,

        [ValidateSet('OPT-CT', 'FLF')]
        [string]$Mode = 'OPT-CT'
    )

    $lines = New-Object System.Collections.Generic.List[string]
    $modele = Get-CommandeTextProperty -Commande $Commande -Name 'Modele'
    [void]$lines.Add("Commande de r" + [char]233 + "f" + [char]233 + "rence : $(Format-CommandeIdentityLine -Commande $Commande)")
    [void]$lines.Add("Mod" + [char]232 + "le : $modele")
    if ($SameModele) {
        if ([string]::IsNullOrWhiteSpace($modele)) {
            [void]$lines.Add('Filtre : m' + [char]234 + 'me mod' + [char]232 + 'le (aucun mod' + [char]232 + 'le associ' + [char]233 + ' ' + [char]224 + ' la commande de r' + [char]233 + 'f' + [char]233 + 'rence).')
        }
        else {
            [void]$lines.Add('Filtre : m' + [char]234 + 'me mod' + [char]232 + "le ($modele).")
        }
    }
    else {
        [void]$lines.Add('Filtre : tous les mod' + [char]232 + 'les.')
    }
    if ($SmallerVan) {
        $referenceVan = Get-CommandeFirstVan -Commande $Commande
        if ([string]::IsNullOrWhiteSpace($referenceVan)) {
            [void]$lines.Add('Filtre VAN : N' + [char]176 + ' VAN plus petit (la commande de r' + [char]233 + 'f' + [char]233 + 'rence n''a pas de premier VAN).')
        }
        else {
            [void]$lines.Add('Filtre VAN : premier VAN inf' + [char]233 + "rieur " + [char]224 + " $referenceVan.")
        }
    }

    if ($Mode -eq 'FLF') {
        [void]$lines.Add('Crit' + [char]232 + 're : mode FLF = FLF en plus/moins + quantit' + [char]233 + 's diff' + [char]233 + 'rentes. Plus le facteur est bas, plus la commande est proche.')
    }
    else {
        [void]$lines.Add('Crit' + [char]232 + 're : mode OPT-CT = commentaires + CT + OPT. Plus le facteur est bas, plus la commande est proche.')
    }
    [void]$lines.Add(' ')

    if ($Results.Count -eq 0) {
        $emptyParts = New-Object System.Collections.Generic.List[string]
        if ($SameModele) {
            [void]$emptyParts.Add('du m' + [char]234 + 'me mod' + [char]232 + 'le')
        }
        if ($SmallerVan) {
            [void]$emptyParts.Add('avec un N' + [char]176 + ' VAN plus petit')
        }
        if ($emptyParts.Count -gt 0) {
            [void]$lines.Add('(aucune autre commande ' + ($emptyParts -join ' et ') + ')')
        }
        else {
            [void]$lines.Add('(aucune autre commande dans la base)')
        }
        return ($lines.ToArray() -join [Environment]::NewLine).TrimEnd()
    }

    $rank = 1
    foreach ($result in @($Results)) {
        $candidate = $result.Commande
        $score = $result.Score
        $comparison = $result.Comparison
        [void]$lines.Add("=== $rank. $(Format-CommandeIdentityLine -Commande $candidate) ===")
        [void]$lines.Add((Format-CommandeSimilarityScoreLine -Score $score))
        [void]$lines.Add(' ')

        if ($Mode -eq 'FLF') {
            $quantityDiffs = @()
            if ($null -ne $comparison.FLFs.PSObject.Properties['QuantityDiffs']) {
                $quantityDiffs = @(ConvertTo-CommandeDiffItemList -Value $comparison.FLFs.QuantityDiffs)
            }
            foreach ($sectionLine in @(Get-CommandeSimilarityDiffSectionLines -Title 'FLF' -SourceNumero $Commande.NumeroCommande -CandidateNumero $candidate.NumeroCommande -Diff $comparison.FLFs -QuantityDiffs $quantityDiffs)) {
                [void]$lines.Add($sectionLine)
            }
            [void]$lines.Add(' ')
        }
        else {
            foreach ($sectionLine in @(Get-CommandeSimilarityDiffSectionLines -Title 'Commentaires' -SourceNumero $Commande.NumeroCommande -CandidateNumero $candidate.NumeroCommande -Diff $comparison.Commentaires)) {
                [void]$lines.Add($sectionLine)
            }
            [void]$lines.Add(' ')
            foreach ($sectionLine in @(Get-CommandeSimilarityDiffSectionLines -Title 'CT' -SourceNumero $Commande.NumeroCommande -CandidateNumero $candidate.NumeroCommande -Diff $comparison.CTs)) {
                [void]$lines.Add($sectionLine)
            }
            [void]$lines.Add(' ')
            foreach ($sectionLine in @(Get-CommandeSimilarityDiffSectionLines -Title 'OPT' -SourceNumero $Commande.NumeroCommande -CandidateNumero $candidate.NumeroCommande -Diff $comparison.OPTs)) {
                [void]$lines.Add($sectionLine)
            }
            [void]$lines.Add(' ')
        }

        $rank++
    }

    return ($lines.ToArray() -join [Environment]::NewLine).TrimEnd()
}

function Format-CommandePathLinkLines {
    param(
        [Parameter(Mandatory = $true)]
        [object]$Commande,
        [switch]$ShowPath
    )

    $pathCommande = Get-CommandeTextProperty -Commande $Commande -Name 'PathCommande'
    $pathMethode = Get-CommandeTextProperty -Commande $Commande -Name 'PathMethode'
    $lines = New-Object System.Collections.Generic.List[string]

    foreach ($entry in @(
            @{ Label = 'Path BE'; Path = $pathCommande }
            @{ Label = 'Path méthodes'; Path = $pathMethode }
        )) {
        if ([string]::IsNullOrWhiteSpace($entry.Path)) {
            [void]$lines.Add("$($entry.Label) : (aucun)")
            continue
        }

        $display = if ($ShowPath) { "$($entry.Label) : $($entry.Path)" } else { [string]$entry.Label }
        [void]$lines.Add("LINK`t$display`t$($entry.Path)")
    }

    return @($lines.ToArray())
}

function Format-CommandeSearchSummary {
    param(
        [Parameter(Mandatory = $true)]
        [object]$Commande
    )

    $vans = @(ConvertTo-CommandeStringList -Value $Commande.VANs)
    $vanHeader = "$($vans.Count) VAN :"
    $lines = New-Object System.Collections.Generic.List[string]
    [void]$lines.Add("Numéro de commande : $($Commande.NumeroCommande)")
    [void]$lines.Add("Affaire : $($Commande.AffaireDossier)")
    [void]$lines.Add("VP : $($Commande.PartNbr)")
    $modele = Get-CommandeTextProperty -Commande $Commande -Name 'Modele'
    [void]$lines.Add("Modèle : $modele")
    foreach ($pathLine in @(Format-CommandePathLinkLines -Commande $Commande)) {
        [void]$lines.Add($pathLine)
    }
    [void]$lines.Add($vanHeader)
    foreach ($van in $vans) {
        [void]$lines.Add($van)
    }

    return ($lines.ToArray() -join [Environment]::NewLine)
}

function Split-CommandeSearchCriteriaList {
    param(
        [string]$Value,
        [switch]$ToUpper
    )

    if ([string]::IsNullOrWhiteSpace($Value)) {
        return @()
    }

    $items = New-Object System.Collections.Generic.List[string]
    foreach ($part in ($Value -split ';')) {
        $trimmed = $part.Trim()
        if ([string]::IsNullOrWhiteSpace($trimmed)) {
            continue
        }

        if ($ToUpper) {
            [void]$items.Add($trimmed.ToUpperInvariant())
        }
        else {
            [void]$items.Add($trimmed)
        }
    }

    return @($items.ToArray())
}

function Test-CommandeContainsAllComposantCriteria {
    param(
        [Parameter(Mandatory = $true)]
        [object]$Commande,
        [string[]]$FlfList = @(),
        [string[]]$FtList = @()
    )

    $availableFlfs = @{}
    $availableFts = @{}
    foreach ($composant in @($Commande.Composants)) {
        $availableFlfs[[string]$composant.FLF] = $true
        $availableFts[[string]$composant.FT.ToUpperInvariant()] = $true
    }

    foreach ($flf in $FlfList) {
        if (-not $availableFlfs.ContainsKey($flf)) {
            return $false
        }
    }

    foreach ($ft in $FtList) {
        if (-not $availableFts.ContainsKey($ft)) {
            return $false
        }
    }

    return $true
}

function Find-CommandesByComposantCriteria {
    param(
        [Parameter(Mandatory = $true)]
        [object]$Database,
        [string]$Flf,
        [string]$Ft
    )

    if ($null -eq $Database -or $null -eq $Database.Commandes) {
        return @()
    }

    $flfList = @(Split-CommandeSearchCriteriaList -Value $Flf)
    $ftList = @(Split-CommandeSearchCriteriaList -Value $Ft -ToUpper)

    if ($flfList.Count -eq 0 -and $ftList.Count -eq 0) {
        return @()
    }

    $results = New-Object System.Collections.Generic.List[object]
    foreach ($commande in @($Database.Commandes)) {
        if (-not (Test-CommandeContainsAllComposantCriteria -Commande $commande -FlfList $flfList -FtList $ftList)) {
            continue
        }

        $matchingComposants = New-Object System.Collections.Generic.List[object]
        foreach ($composant in @($commande.Composants)) {
            $flfMatches = ($flfList.Count -eq 0) -or ($flfList -contains [string]$composant.FLF)
            $ftMatches = ($ftList.Count -eq 0) -or ($ftList -contains [string]$composant.FT.ToUpperInvariant())
            if ($flfMatches -or $ftMatches) {
                [void]$matchingComposants.Add($composant)
            }
        }

        [void]$results.Add([PSCustomObject]@{
            Commande   = $commande
            Composants = @($matchingComposants.ToArray())
        })
    }

    return @($results.ToArray() | Sort-Object { $_.Commande.NumeroCommande })
}

function Format-CommandeComposantLine {
    param(
        [Parameter(Mandatory = $true)]
        [object]$Composant
    )

    return "$($Composant.Designation) | $($Composant.FLF) | $($Composant.FT) | $($Composant.FLG) | $($Composant.Quantite)"
}

function Get-ComposantCriteriaDescriptionMaps {
    param(
        [object]$Database
    )

    $flfMap = @{}
    $ftMap = @{}

    if ($null -eq $Database -or $null -eq $Database.Commandes) {
        return [PSCustomObject]@{
            Flf = $flfMap
            Ft  = $ftMap
        }
    }

    foreach ($commande in @($Database.Commandes)) {
        foreach ($composant in @($commande.Composants)) {
            $flfKey = [string]$composant.FLF
            if (-not $flfMap.ContainsKey($flfKey)) {
                $flfMap[$flfKey] = [string]$composant.Designation
            }

            $ftKey = [string]$composant.FT.ToUpperInvariant()
            if (-not $ftMap.ContainsKey($ftKey)) {
                $ftMap[$ftKey] = [string]$composant.Designation
            }
        }
    }

    return [PSCustomObject]@{
        Flf = $flfMap
        Ft  = $ftMap
    }
}

function Format-CommandeComposantSearchResultText {
    param(
        [Parameter(Mandatory = $true)]
        [object[]]$Results,
        [string]$Flf,
        [string]$Ft,
        [object]$Database
    )

    $flfList = @(Split-CommandeSearchCriteriaList -Value $Flf)
    $ftList = @(Split-CommandeSearchCriteriaList -Value $Ft)
    $descriptionMaps = Get-ComposantCriteriaDescriptionMaps -Database $Database

    $lines = New-Object System.Collections.Generic.List[string]
    foreach ($flfValue in $flfList) {
        $line = "FLF : $flfValue"
        if ($descriptionMaps.Flf.ContainsKey($flfValue)) {
            $line += " - $($descriptionMaps.Flf[$flfValue])"
        }
        [void]$lines.Add($line)
    }
    foreach ($ftValue in $ftList) {
        $ftKey = $ftValue.ToUpperInvariant()
        $line = "FT : $ftValue"
        if ($descriptionMaps.Ft.ContainsKey($ftKey)) {
            $line += " - $($descriptionMaps.Ft[$ftKey])"
        }
        [void]$lines.Add($line)
    }
    if ($flfList.Count -gt 0 -or $ftList.Count -gt 0) {
        [void]$lines.Add('')
    }

    if ($Results.Count -eq 0) {
        [void]$lines.Add('(aucune commande)')
        return ($lines.ToArray() -join [Environment]::NewLine).TrimEnd()
    }

    foreach ($result in @($Results)) {
        $commande = $result.Commande
        $vans = @(ConvertTo-CommandeStringList -Value $commande.VANs)
        $firstVan = if ($vans.Count -gt 0) { $vans[0] } else { '' }
        if ([string]::IsNullOrWhiteSpace($firstVan)) {
            [void]$lines.Add("$($commande.NumeroCommande) / $($commande.PartNbr) / $($commande.AffaireDossier)")
        }
        else {
            [void]$lines.Add("$($commande.NumeroCommande) / $($commande.PartNbr) / $firstVan / $($commande.AffaireDossier)")
        }
    }

    return ($lines.ToArray() -join [Environment]::NewLine).TrimEnd()
}

function Format-CommandeDetailText {
    param(
        [Parameter(Mandatory = $true)]
        [object]$Commande
    )

    $lines = New-Object System.Collections.Generic.List[string]
    [void]$lines.Add("Numéro de commande : $($Commande.NumeroCommande)")
    [void]$lines.Add("Affaire : $($Commande.AffaireDossier)")
    [void]$lines.Add("Client : $($Commande.Client)")
    [void]$lines.Add("VP : $($Commande.PartNbr)")
    $modele = Get-CommandeTextProperty -Commande $Commande -Name 'Modele'
    [void]$lines.Add("Modèle : $modele")
    foreach ($pathLine in @(Format-CommandePathLinkLines -Commande $Commande -ShowPath)) {
        [void]$lines.Add($pathLine)
    }
    [void]$lines.Add('')

    $vans = @(ConvertTo-CommandeStringList -Value $Commande.VANs)
    [void]$lines.Add("--- VAN ($($vans.Count)) ---")
    if ($vans.Count -eq 0) {
        [void]$lines.Add('(aucun)')
    }
    else {
        foreach ($van in $vans) {
            [void]$lines.Add($van)
        }
    }
    [void]$lines.Add('')

    $commentaires = @(ConvertTo-CommandeCommentaireList -Value $Commande.Commentaires)
    [void]$lines.Add("--- Commentaires ($($commentaires.Count)) ---")
    if ($commentaires.Count -eq 0) {
        [void]$lines.Add('(aucun)')
    }
    else {
        foreach ($commentaire in $commentaires) {
            [void]$lines.Add((Get-CommandeCommentaireText -Commentaire $commentaire))
        }
    }
    [void]$lines.Add('')

    $cts = @($Commande.CTs)
    [void]$lines.Add("--- CT ($($cts.Count)) ---")
    if ($cts.Count -eq 0) {
        [void]$lines.Add('(aucun)')
    }
    else {
        foreach ($ct in $cts) {
            [void]$lines.Add((Format-CommandeCtLine -Ct $ct))
        }
    }
    [void]$lines.Add('')

    $opts = @(ConvertTo-CommandeStringList -Value $Commande.OPTs)
    [void]$lines.Add("--- OPT ($($opts.Count)) ---")
    if ($opts.Count -eq 0) {
        [void]$lines.Add('(aucun)')
    }
    else {
        foreach ($opt in $opts) {
            [void]$lines.Add($opt)
        }
    }
    [void]$lines.Add('')

    $composants = @($Commande.Composants)
    [void]$lines.Add("--- Composants ($($composants.Count)) ---")
    if ($composants.Count -eq 0) {
        [void]$lines.Add('(aucun)')
    }
    else {
        foreach ($composant in $composants) {
            [void]$lines.Add("$($composant.Designation) | $($composant.FLF) | $($composant.FT) | $($composant.FLG) | $($composant.Quantite)")
        }
    }

    return ($lines.ToArray() -join [Environment]::NewLine).TrimEnd()
}

function Invoke-CommandeDatabaseRegeneration {
    param(
        [Parameter(Mandatory = $true)]
        [string]$RootFolder,
        [string]$RootFolderLarge,
        [string]$ZipPath,
        [string]$MethodeFolder,
        [string]$PilotagePath,
        [string]$ExportClientPath
    )

    $resolvedRoot = (Resolve-Path -LiteralPath $RootFolder).Path
    $database = Build-CommandeDatabase -RootFolder $resolvedRoot -RootFolderLarge $RootFolderLarge -MethodeFolder $MethodeFolder -PilotagePath $PilotagePath -ExportClientPath $ExportClientPath
    if ([string]::IsNullOrWhiteSpace($ZipPath)) {
        $zipPath = Get-CommandeDatabaseZipPath -RootFolder $resolvedRoot
    }
    else {
        $zipPath = $ZipPath
    }
    Export-CommandeDatabaseZip -Database $database -ZipPath $zipPath

    $allMessages = New-Object System.Collections.Generic.List[string]
    foreach ($message in @($database.Messages)) {
        [void]$allMessages.Add($message)
    }
    [void]$allMessages.Add("Archive écrite : $zipPath")
    $database.Messages = @($allMessages.ToArray())

    return $database
}

function Get-CommandeDatabaseForRoot {
    param(
        [string]$RootFolder,
        [string]$ZipPath
    )

    if ([string]::IsNullOrWhiteSpace($ZipPath)) {
        if (-not [string]::IsNullOrWhiteSpace($RootFolder)) {
            $ZipPath = Get-CommandeDatabaseZipPath -RootFolder $RootFolder
        }
        else {
            $ZipPath = Get-DefaultCommandeDataZipPath
        }
    }

    if (Test-Path -LiteralPath $ZipPath) {
        return Import-CommandeDatabaseZip -ZipPath $ZipPath
    }

    $resolvedRoot = if (-not [string]::IsNullOrWhiteSpace($RootFolder) -and (Test-Path -LiteralPath $RootFolder -PathType Container)) {
        (Resolve-Path -LiteralPath $RootFolder).Path
    }
    else {
        ''
    }

    return [PSCustomObject]@{
        RootFolder    = $resolvedRoot
        GeneratedAt   = $null
        CommandeCount = 0
        Commandes     = @()
        Indexes       = (New-CommandeSearchIndexes -Commandes @())
        Warnings      = @()
        Messages      = @("Aucune base trouvée : $ZipPath. Lancez le robot Drainer (_ROBOTS\drainer) pour générer commandes-db.zip dans _DATA.")
    }
}

function ConvertTo-CommandeCsvField {
    param([string]$Value)

    $text = if ($null -eq $Value) { '' } else { [string]$Value }
    if ($text -match '[;"\r\n]') {
        return '"' + ($text.Replace('"', '""')) + '"'
    }

    return $text
}

function Get-CommandeFirstVan {
    param(
        [Parameter(Mandatory = $true)]
        [object]$Commande
    )

    $vans = @(ConvertTo-CommandeStringList -Value $Commande.VANs)
    if ($vans.Count -eq 0) {
        return ''
    }

    return [string]$vans[0]
}

function Get-CommandeExportRows {
    param(
        [Parameter(Mandatory = $true)]
        [object]$Database,
        [Parameter(Mandatory = $true)]
        [ValidateSet('Resume', 'ResumeVan')]
        [string]$Mode
    )

    $rows = New-Object System.Collections.Generic.List[object]
    foreach ($commande in @($Database.Commandes | Sort-Object NumeroCommande, AffaireDossier)) {
        $base = [PSCustomObject]@{
            Commande = [string]$commande.NumeroCommande
            Affaire  = Get-CommandeTextProperty -Commande $commande -Name 'AffaireDossier'
            VP       = [string]$commande.PartNbr
            VAN      = ''
            Modele   = Get-CommandeTextProperty -Commande $commande -Name 'Modele'
        }

        if ($Mode -eq 'Resume') {
            $base.VAN = Get-CommandeFirstVan -Commande $commande
            [void]$rows.Add($base)
            continue
        }

        $vans = @(ConvertTo-CommandeStringList -Value $commande.VANs)
        if ($vans.Count -eq 0) {
            [void]$rows.Add($base)
            continue
        }

        foreach ($van in $vans) {
            [void]$rows.Add([PSCustomObject]@{
                Commande = $base.Commande
                Affaire  = $base.Affaire
                VP       = $base.VP
                VAN      = [string]$van
                Modele   = $base.Modele
            })
        }
    }

    return @($rows.ToArray())
}

function Format-CommandeExportCsv {
    param(
        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [object[]]$Rows
    )

    $lines = New-Object System.Collections.Generic.List[string]
    [void]$lines.Add('Commande;Affaire;VP;VAN;Modele')
    foreach ($row in @($Rows)) {
        $fields = @(
            (ConvertTo-CommandeCsvField -Value $row.Commande)
            (ConvertTo-CommandeCsvField -Value $row.Affaire)
            (ConvertTo-CommandeCsvField -Value $row.VP)
            (ConvertTo-CommandeCsvField -Value $row.VAN)
            (ConvertTo-CommandeCsvField -Value $row.Modele)
        )
        [void]$lines.Add(($fields -join ';'))
    }

    return ($lines.ToArray() -join [Environment]::NewLine)
}

function Export-CommandeDatabaseCsv {
    param(
        [Parameter(Mandatory = $true)]
        [object]$Database,
        [Parameter(Mandatory = $true)]
        [string]$Path,
        [Parameter(Mandatory = $true)]
        [ValidateSet('Resume', 'ResumeVan')]
        [string]$Mode
    )

    $directory = Split-Path -Parent $Path
    if (-not [string]::IsNullOrWhiteSpace($directory) -and -not (Test-Path -LiteralPath $directory -PathType Container)) {
        New-Item -ItemType Directory -Path $directory -Force | Out-Null
    }

    $rows = @(Get-CommandeExportRows -Database $Database -Mode $Mode)
    $csv = Format-CommandeExportCsv -Rows $rows
    $encoding = New-Object System.Text.UTF8Encoding $true
    [System.IO.File]::WriteAllText($Path, $csv, $encoding)

    return [PSCustomObject]@{
        Path     = $Path
        Mode     = $Mode
        RowCount = $rows.Count
        Csv      = $csv
    }
}
