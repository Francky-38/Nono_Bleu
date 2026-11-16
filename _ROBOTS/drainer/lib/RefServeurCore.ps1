#Requires -Version 5.1
<#
.SYNOPSIS
    Extraction RefServeur (ramasse PPTX) pour le robot Drainer.
#>

Set-StrictMode -Version Latest

<#
.SYNOPSIS
    Construit les index de recherche en memoire a partir des entrees brutes (usage interne)

.DESCRIPTION
    Cree ReferenceIndex, AffaireIndex et PagesFlat pour la recherche rapide.
#>
function Build-SearchIndexes {
    param([Parameter(Mandatory=$true)] $AllEntries)

    $ReferenceIndex = @{}
    $AffaireIndex = @{}
    $PagesFlat = @()

    foreach ($Entry in $AllEntries) {
        $Affaire = $Entry.Affaire
        if (-not $AffaireIndex.ContainsKey($Affaire)) {
            $AffaireIndex[$Affaire] = @()
        }

        foreach ($Page in $Entry.Pages) {
            # Extraire les valeurs des rÃ©fÃ©rences pour stocker uniquement les strings
            $pageRefs = @($Page.References)
            $ReferenceValues = @($pageRefs | ForEach-Object { $_.Value })
            
            $PageKey = @{
                Affaire = $Entry.Affaire
                Poste = $Entry.Poste
                SOP = $Entry.SOP
                Path = $Entry.Path
                DateModification = $Entry.DateModification
                Auteur = $Entry.Auteur
                PageName = $Page.Name
                References = $ReferenceValues  # Stocker les valeurs uniquement pour la recherche
                ReferenceDetails = $Page.References  # Garder les dÃ©tails (Value+Type) pour les affichages
                PageNumber = if ($Page.Name -match 'slide(\d+)') { [int]$Matches[1] } else { 0 }
            }

            $PagesFlat += , $PageKey
            $AffaireIndex[$Affaire] += , $PageKey

            foreach ($RefDetail in $pageRefs) {
                $RefValue = $RefDetail.Value
                if (-not $ReferenceIndex.ContainsKey($RefValue)) {
                    $ReferenceIndex[$RefValue] = @()
                }
                $ReferenceIndex[$RefValue] += , $PageKey
            }
        }
    }

    return @{
        AllEntries = $AllEntries
        ReferenceIndex = $ReferenceIndex
        AffaireIndex = $AffaireIndex
        PagesFlat = $PagesFlat
    }
}

<#
.SYNOPSIS
    Extrait les rÃ©fÃ©rences de tous les fichiers PPTX dans une arborescence

.DESCRIPTION
    Parcourt rÃ©cursivement l'arborescence et cherche tous les fichiers PPTX
    dans les chemins: [Affaires]\01-Dossiers ligne EL-EG\LIGNE EG0\[PostesTravail]\*.pptx
    Traite chaque fichier et gÃ©nÃ¨re un unique fichier XML de sortie

.PARAMETER RootPath
    Chemin racine de dÃ©part (ex: D:\W\Iveco\serveur)

.PARAMETER OutputFile
    Chemin complet du fichier XML de sortie (optionnel)

.EXAMPLE
    Export-PptxReferencesFromTree -RootPath "D:\W\Iveco\serveur"
#>

function Export-PptxReferencesFromTree {
    param(
        [string]$RootPath = "D:\W\Iveco\serveur",
        [string]$OutputFile = "",
        [array]$SubPathStructures = @("01-Dossiers ligne EL-EG\LIGNE EG0"),
        [string]$ReferenceRegexPattern = '[THRS]?\d{5,10}'
    )

    # Enregistrer l'heure de dÃ©part
    $StartTime = Get-Date

    # VÃ©rifier que le chemin existe
    if (-not (Test-Path -Path $RootPath)) {
        Write-Host "Erreur: Le chemin '$RootPath' n'existe pas" -ForegroundColor Red
        return
    }

    # Normaliser SubPathStructures (peut Ãªtre null ou vide)
    $SubPathStructures = @($SubPathStructures | Where-Object { $null -ne $_ })
    if ($SubPathStructures.Count -eq 0) {
        $SubPathStructures = @("")
    }

    # DÃ©terminer le fichier de sortie (format CLIXML uniquement)
    if ([string]::IsNullOrEmpty($OutputFile)) {
        $OutputFile = Join-Path -Path $RootPath -ChildPath "References_Extraites.clixml"
    } else {
        # Assurer l'extension .clixml
        $OutputFile = [System.IO.Path]::ChangeExtension($OutputFile, "clixml")
    }

    $ZipOutputPath = [System.IO.Path]::ChangeExtension($OutputFile, "zip")
    Write-Host "`nRecherche des fichiers PPTX dans l'arborescence..." -ForegroundColor DarkYellow
    Write-Host "Chemin racine: $RootPath" -ForegroundColor DarkCyan
    Write-Host "Sous-chemins a scruter: $($SubPathStructures -join ', ')" -ForegroundColor DarkCyan
    Write-Host "Sortie (ZIP): $ZipOutputPath" -ForegroundColor DarkCyan

    # CrÃ©er le fichier XML de sortie principal
    $XmlOutput = New-Object System.Xml.XmlDocument
    $Root = $XmlOutput.CreateElement("References")
    $XmlOutput.AppendChild($Root) | Out-Null

    $TotalReferences = 0
    $TotalFiles = 0

    try {
        Write-Host "Recherche des dossiers Affaires (SA, SB)..." -ForegroundColor DarkYellow
        
        # Ã‰tape 1: Chercher les dossiers Affaires (terminant par SA ou SB)
        $AffairesFolders = @(Get-ChildItem -Path $RootPath -Directory -ErrorAction SilentlyContinue |
            Where-Object { $_.Name -match '(SA|SB)$' })
        
        if ($AffairesFolders.Count -eq 0) {
            Write-Host "Attention: Aucun dossier Affaire (SA/SB) trouve" -ForegroundColor DarkYellow
            return
        }
        
        Write-Host "  - $($AffairesFolders.Count) dossier(s) Affaire trouve(s)" -ForegroundColor DarkCyan
        Write-Host ""
        
        # Ã‰tape 2: Pour chaque Affaire, chercher dans chaque sous-chemin
        foreach ($AffaireFolder in $AffairesFolders) {
            Write-Host "Exploration Affaire: $($AffaireFolder.Name)" -ForegroundColor DarkCyan
            
            # ItÃ©rer sur chaque sous-chemin Ã  scruter
            foreach ($SubPath in $SubPathStructures) {
                # Construire le chemin vers les dossiers postes
                if ([string]::IsNullOrEmpty($SubPath)) {
                    # Si SubPath est vide, chercher directement dans le dossier d'affaires
                    $PostesPath = $AffaireFolder.FullName
                } else {
                    # Sinon, utiliser le chemin spÃ©cifiÃ©
                    $PostesPath = Join-Path -Path $AffaireFolder.FullName -ChildPath $SubPath
                }
                
                if (Test-Path -Path $PostesPath) {
                    # Ã‰tape 3: Chercher les dossiers de postes (1er niveau, pas rÃ©cursif)
                    $PostesFolders = @(Get-ChildItem -Path $PostesPath -Directory -ErrorAction SilentlyContinue)
                    
                    foreach ($PosteFolder in $PostesFolders) {
                        Write-Host "  Poste: $($PosteFolder.Name) [Structure: $SubPath]" -ForegroundColor DarkGray
                        
                        # Ã‰tape 4: Chercher les fichiers .pptx dans ce dossier (pas rÃ©cursif)
                        $FilesInPoste = @(Get-ChildItem -Path $PosteFolder.FullName -Filter "*.pptx" -ErrorAction SilentlyContinue)
                        
                        if ($FilesInPoste.Count -gt 0) {
                            Write-Host "      - $($FilesInPoste.Count) fichier(s) PPTX" -ForegroundColor DarkGray
                        
                        # Traiter chaque fichier PPTX directement
                        foreach ($PptxFile in $FilesInPoste) {
                            $TotalFiles++
                            Write-Host "      [$TotalFiles] Traitement: $($PptxFile.Name)" -ForegroundColor DarkGray

                            try {
                                # RÃ©cupÃ©rer le propriÃ©taire du fichier une seule fois
                                $Owner = ""
                                try {
                                    $Acl = Get-Acl -Path $PptxFile.FullName
                                    $Owner = $Acl.Owner
                                    # Extraire uniquement le nom d'utilisateur (aprÃ¨s le \)
                                    if ($Owner -match '\\(.+)$') {
                                        $Owner = $Matches[1]
                                    }
                                }
                                catch {
                                    $Owner = "Inconnu"
                                }

                                # Ouvrir l'archive PPTX sans l'extraire
                                Add-Type -AssemblyName System.IO.Compression.FileSystem
                                $ZipArchive = [System.IO.Compression.ZipFile]::OpenRead($PptxFile.FullName)
                                
                                try {
                                    # RÃ©cupÃ©rer les fichiers XML des slides directement depuis l'archive
                                    $SlidesEntries = @($ZipArchive.Entries | Where-Object { $_.FullName -like "ppt/slides/slide*.xml" })
                                    
                                    # Collecter tous les slides du fichier PPTX
                                    $AllSlidesData = @()
                                    
                                    foreach ($SlideEntry in $SlidesEntries) {
                                        try {
                                            # Lire le contenu XML directement depuis le stream sans passer par le disque
                                            $Stream = $SlideEntry.Open()
                                            $XmlContent = [System.Xml.XmlDocument]::new()
                                            $XmlContent.Load($Stream)
                                            $Stream.Close()
                                            
                                            # RÃ©cupÃ©rer tous les nÅ“uds <a:r> (run) avec gestion du namespace
                                            $NamespaceManager = New-Object System.Xml.XmlNamespaceManager($XmlContent.NameTable)
                                            $NamespaceManager.AddNamespace("a", "http://schemas.openxmlformats.org/drawingml/2006/main")
                                            $RunNodes = @($XmlContent.SelectNodes("//a:r", $NamespaceManager))
                                            
                                            # Collecter toutes les rÃ©fÃ©rences de ce slide avec leur type
                                            $SlideReferences = @()
                                            foreach ($RunNode in $RunNodes) {
                                                # RÃ©cupÃ©rer le texte du nÅ“ud <a:t>
                                                $TextNode = $RunNode.SelectSingleNode("a:t", $NamespaceManager)
                                                if (-not $TextNode) { continue }
                                                
                                                $Text = $TextNode.InnerText.Trim()
                                                
                                                # Chercher toutes les rÃ©fÃ©rences dans le texte (pattern depuis config)
                                                $References = [regex]::Matches($Text, $ReferenceRegexPattern)
                                                
                                                foreach ($RefMatch in $References) {
                                                    $Reference = $RefMatch.Value
                                                    
                                                    # DÃ©terminer le type de rÃ©fÃ©rence (S ou H)
                                                    $RefType = "H"  # DÃ©faut
                                                    $RunPrNode = $RunNode.SelectSingleNode("a:rPr", $NamespaceManager)
                                                    if ($RunPrNode) {
                                                        $SolidFillNode = $RunPrNode.SelectSingleNode("a:solidFill", $NamespaceManager)
                                                        if (-not $SolidFillNode) {
                                                            $RefType = "S"
                                                        } else {
                                                            $SrgbClrNode = $SolidFillNode.SelectSingleNode("a:srgbClr[@val='0000FF']", $NamespaceManager)
                                                            if ($SrgbClrNode) {
                                                                $RefType = "S"
                                                            }
                                                        }
                                                    }
                                                    
                                                    $SlideReferences += , @{
                                                        Value = $Reference
                                                        Type = $RefType
                                                    }
                                                }
                                            }
                                            
                                            # Ajouter les donnÃ©es du slide Ã  la collection si des rÃ©fÃ©rences ont Ã©tÃ© trouvÃ©es
                                            if ($SlideReferences.Count -gt 0) {
                                                $AllSlidesData += , @{
                                                    Name = $SlideEntry.Name
                                                    References = $SlideReferences
                                                }
                                                $TotalReferences += $SlideReferences.Count
                                            }
                                        }
                                        catch {
                                            Write-Host "      Erreur lors du traitement de $($SlideEntry.Name): $_" -ForegroundColor Red
                                        }
                                    }
                                    
                                    # Si des rÃ©fÃ©rences ont Ã©tÃ© trouvÃ©es dans ce fichier PPTX, crÃ©er une seule entrÃ©e
                                    if ($AllSlidesData.Count -gt 0) {
                                        $AffaireNom = $AffaireFolder.Name
                                        $PosteNom = $PosteFolder.Name
                                        
                                        $Entry = $XmlOutput.CreateElement("Entree")
                                        
                                        $PathElem = $XmlOutput.CreateElement("Path")
                                        $PathElem.InnerText = $PptxFile.FullName
                                        $Entry.AppendChild($PathElem) | Out-Null
                                        
                                        $AffaireElem = $XmlOutput.CreateElement("Affaire")
                                        $AffaireElem.InnerText = $AffaireNom
                                        $Entry.AppendChild($AffaireElem) | Out-Null
                                        
                                        $PosteElem = $XmlOutput.CreateElement("Poste")
                                        $PosteElem.InnerText = $PosteNom
                                        $Entry.AppendChild($PosteElem) | Out-Null
                                        
                                        $NameElem = $XmlOutput.CreateElement("SOP")
                                        $NameElem.InnerText = $PptxFile.Name
                                        $Entry.AppendChild($NameElem) | Out-Null
                                        
                                        $DateModElem = $XmlOutput.CreateElement("DateModification")
                                        $DateModElem.InnerText = $PptxFile.LastWriteTime.ToString("yyyy-MM-dd HH:mm:ss")
                                        $Entry.AppendChild($DateModElem) | Out-Null
                                        
                                        $OwnerElem = $XmlOutput.CreateElement("Auteur")
                                        $OwnerElem.InnerText = $Owner
                                        $Entry.AppendChild($OwnerElem) | Out-Null
                                        
                                        # CrÃ©er la balise <Pages> contenant tous les slides de ce fichier
                                        $PagesElem = $XmlOutput.CreateElement("Pages")
                                        foreach ($SlideData in $AllSlidesData) {
                                            $PageElem = $XmlOutput.CreateElement("Page")
                                            
                                            $PageNameElem = $XmlOutput.CreateElement("Name")
                                            $PageNameElem.InnerText = $SlideData.Name
                                            $PageElem.AppendChild($PageNameElem) | Out-Null
                                            
                                            # CrÃ©er la balise <References> pour ce slide
                                            $ReferencesElem = $XmlOutput.CreateElement("References")
                                            foreach ($Ref in $SlideData.References) {
                                                $RefElem = $XmlOutput.CreateElement("Reference")
                                                $RefElem.InnerText = $Ref.Value
                                                $RefElem.SetAttribute("Type", $Ref.Type)
                                                $ReferencesElem.AppendChild($RefElem) | Out-Null
                                            }
                                            $PageElem.AppendChild($ReferencesElem) | Out-Null
                                            
                                            $PagesElem.AppendChild($PageElem) | Out-Null
                                        }
                                        $Entry.AppendChild($PagesElem) | Out-Null
                                        
                                        $Root.AppendChild($Entry) | Out-Null
                                    }
                                }
                                finally {
                                    # Fermer l'archive
                                    if ($ZipArchive) { $ZipArchive.Dispose() }
                                }
                            }
                            catch {
                                Write-Host "    Erreur lors du traitement de $($PptxFile.Name): $_" -ForegroundColor Red
                            }
                        }
                    }
                }
            } else {
                    $PathDisplay = if ([string]::IsNullOrEmpty($SubPath)) { "le dossier d'affaires" } else { "'$SubPath'" }
                    Write-Host "    Attention: Chemin $PathDisplay non trouve" -ForegroundColor DarkYellow
                }
            }
        }
        
        if ($TotalFiles -eq 0) {
            Write-Host "Attention: Aucun fichier PPTX trouve" -ForegroundColor DarkYellow
            return
        }
        
        Write-Host ""
        
        # Convertir les donnÃ©es XML en PowerShell Objects
        Write-Host "Conversion en format CLIXML PowerShell..." -ForegroundColor DarkYellow
        $AllEntries = @($XmlOutput.SelectNodes("//Entree") | ForEach-Object {
            $Entry = $_
            $Pages = @()
            $PagesNode = $Entry.SelectSingleNode("Pages")
            if ($PagesNode) {
                $Pages = @($PagesNode.SelectNodes("Page") | ForEach-Object {
                    $PageNode = $_
                    $References = @()
                    $ReferencesNode = $PageNode.SelectSingleNode("References")
                    if ($ReferencesNode) {
                        $References = @($ReferencesNode.SelectNodes("Reference") | ForEach-Object {
                            @{
                                Value = $_.InnerText
                                Type = $_.GetAttribute("Type")
                            }
                        })
                    }
                    [PSCustomObject]@{
                        Name = $PageNode.SelectSingleNode("Name").InnerText
                        References = $References
                    }
                })
            }
            
            [PSCustomObject]@{
                Path = $Entry.SelectSingleNode("Path").InnerText
                Affaire = $Entry.SelectSingleNode("Affaire").InnerText
                Poste = $Entry.SelectSingleNode("Poste").InnerText
                SOP = $Entry.SelectSingleNode("SOP").InnerText
                DateModification = $Entry.SelectSingleNode("DateModification").InnerText
                Auteur = $Entry.SelectSingleNode("Auteur").InnerText
                Pages = $Pages
            }
        })

        # CrÃ©er les index en mÃ©moire et sauvegarder une base prÃ©-indexÃ©e
        # (le temps de crÃ©ation des index est absorbÃ© ici, en tÃ¢che de fond)
        Write-Host "Creation des index et sauvegarde base pre-indexee..." -ForegroundColor DarkYellow
        $SearchIndex = Build-SearchIndexes -AllEntries $AllEntries
        $SearchIndex.IndexVersion = 1  # Marqueur pour New-SearchIndex (format pre-indexe)
        $SearchIndex | Export-Clixml -Path $OutputFile -Force
        Write-Host "  - Fichier CLIXML sauvegarde: $OutputFile" -ForegroundColor DarkCyan
        $FileSizeClixml = (Get-Item $OutputFile).Length / 1MB
        Write-Host "  - Taille CLIXML: $([math]::Round($FileSizeClixml, 2)) MB" -ForegroundColor DarkCyan

        # Compresser le .clixml en ZIP et supprimer le fichier non compressÃ©
        Add-Type -AssemblyName System.IO.Compression.FileSystem
        $ZipPath = [System.IO.Path]::ChangeExtension($OutputFile, "zip")
        $ClixmlName = [System.IO.Path]::GetFileName($OutputFile)
        if (Test-Path $ZipPath) { Remove-Item $ZipPath -Force }
        $ZipArchive = [System.IO.Compression.ZipFile]::Open($ZipPath, [System.IO.Compression.ZipArchiveMode]::Create)
        try {
            [System.IO.Compression.ZipFileExtensions]::CreateEntryFromFile($ZipArchive, $OutputFile, $ClixmlName, [System.IO.Compression.CompressionLevel]::Optimal) | Out-Null
        }
        finally {
            $ZipArchive.Dispose()
        }
        Remove-Item $OutputFile -Force
        $OutputPath = $ZipPath
        $FileSizeZip = (Get-Item $ZipPath).Length / 1MB
        Write-Host "  - Fichier ZIP cree: $ZipPath" -ForegroundColor DarkCyan
        Write-Host "  - Taille ZIP: $([math]::Round($FileSizeZip, 2)) MB" -ForegroundColor DarkCyan
        
        Write-Host ""
        
        # Calculer le temps Ã©coulÃ©
        $EndTime = Get-Date
        $Duration = $EndTime - $StartTime
        
        Write-Host "OK - Traitement termine!" -ForegroundColor Green
        Write-Host "  - Fichiers PPTX traites: $TotalFiles" -ForegroundColor DarkCyan
        Write-Host "  - Nombre total de references extraites: $TotalReferences" -ForegroundColor DarkCyan
        Write-Host "  - Fichier de sortie: $OutputPath" -ForegroundColor DarkCyan
        Write-Host "  - Duree de traitement: $($Duration.Hours)h $($Duration.Minutes)m $($Duration.Seconds)s" -ForegroundColor DarkCyan
    }
    catch {
        Write-Host "Erreur lors du traitement: $_" -ForegroundColor Red
    }
    finally {
        # Aucun nettoyage nÃ©cessaire (lecture directe sans extraction)
    }
}

function Resolve-RefServeurZipPath {
    param([string]$OutputPath)

    if ([string]::IsNullOrWhiteSpace($OutputPath)) {
        return ''
    }
    if ([System.IO.Path]::GetExtension($OutputPath) -ieq '.zip') {
        return $OutputPath
    }
    return ($OutputPath + '.zip')
}

function Get-RefServeurExportsDirectory {
    param([string]$ZipPath)

    $resolvedZip = Resolve-RefServeurZipPath -OutputPath $ZipPath
    $zipDir = [System.IO.Path]::GetDirectoryName($resolvedZip)
    if ([string]::IsNullOrWhiteSpace($zipDir)) {
        return ''
    }
    $exportsDir = Join-Path $zipDir 'EXPORTS'
    if (-not (Test-Path -LiteralPath $exportsDir -PathType Container)) {
        New-Item -ItemType Directory -Path $exportsDir -Force | Out-Null
    }
    return $exportsDir
}

function ConvertTo-RefServeurCsvField {
    param([string]$Value)

    if ($null -eq $Value) {
        return ''
    }
    $text = [string]$Value
    if ($text -match '[;"\r\n]') {
        return '"' + ($text.Replace('"', '""')) + '"'
    }
    return $text
}

function Import-RefServeurIndexFromZip {
    param(
        [Parameter(Mandatory = $true)]
        [string]$ZipPath
    )

    Add-Type -AssemblyName System.IO.Compression
    Add-Type -AssemblyName System.IO.Compression.FileSystem

    if (-not (Test-Path -LiteralPath $ZipPath -PathType Leaf)) {
        throw "Base ZIP introuvable : $ZipPath"
    }

    $archive = [System.IO.Compression.ZipFile]::OpenRead($ZipPath)
    $tempPath = Join-Path ([System.IO.Path]::GetTempPath()) ('refserveur-auteurs-' + [Guid]::NewGuid().ToString('N') + '.clixml')
    try {
        $entry = @($archive.Entries | Where-Object { $_.Name -like '*.clixml' }) | Select-Object -First 1
        if ($null -eq $entry) {
            throw "Aucun fichier .clixml dans l'archive : $ZipPath"
        }

        Write-Host ("Lecture {0} ({1})" -f $entry.Name, $ZipPath) -ForegroundColor DarkGray
        $inputStream = $entry.Open()
        try {
            $outputStream = [System.IO.File]::Create($tempPath)
            try {
                $inputStream.CopyTo($outputStream)
            }
            finally {
                $outputStream.Dispose()
            }
        }
        finally {
            $inputStream.Dispose()
        }

        return (Import-Clixml -LiteralPath $tempPath)
    }
    finally {
        $archive.Dispose()
        if (Test-Path -LiteralPath $tempPath -PathType Leaf) {
            Remove-Item -LiteralPath $tempPath -Force -ErrorAction SilentlyContinue
        }
    }
}

function Export-RefServeurAuthorsCsv {
    param(
        [Parameter(Mandatory = $true)]
        [string]$ZipPath,

        [string]$CsvPath = ''
    )

    $resolvedZip = Resolve-RefServeurZipPath -OutputPath $ZipPath
    if ([string]::IsNullOrWhiteSpace($resolvedZip)) {
        throw 'Chemin ZIP RefServeur vide.'
    }
    if (-not (Test-Path -LiteralPath $resolvedZip -PathType Leaf)) {
        throw "Base ZIP introuvable : $resolvedZip"
    }
    if ([string]::IsNullOrWhiteSpace($CsvPath)) {
        $dir = Get-RefServeurExportsDirectory -ZipPath $resolvedZip
        $base = [System.IO.Path]::GetFileNameWithoutExtension($resolvedZip)
        $CsvPath = Join-Path $dir ($base + '_Auteurs.csv')
    }

    Write-Host ("Export auteurs a partir de {0}" -f $resolvedZip) -ForegroundColor DarkYellow
    $index = Import-RefServeurIndexFromZip -ZipPath $resolvedZip
    $entries = @()
    if ($index -is [hashtable] -and $index.ContainsKey('AllEntries')) {
        $entries = @($index.AllEntries)
    }

    $authors = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)
    foreach ($entry in $entries) {
        if ($null -eq $entry -or $null -eq $entry.PSObject.Properties['Auteur']) {
            continue
        }
        $name = ([string]$entry.Auteur).Trim()
        if ($name -ne '') {
            [void]$authors.Add($name)
        }
    }

    $sorted = @($authors) | Sort-Object
    $lines = New-Object System.Collections.Generic.List[string]
    [void]$lines.Add('Auteur')
    foreach ($author in $sorted) {
        [void]$lines.Add((ConvertTo-RefServeurCsvField -Value $author))
    }

    $outDir = [System.IO.Path]::GetDirectoryName($CsvPath)
    if ($outDir -and -not (Test-Path -LiteralPath $outDir)) {
        New-Item -ItemType Directory -Path $outDir -Force | Out-Null
    }

    $utf8Bom = New-Object System.Text.UTF8Encoding $true
    [System.IO.File]::WriteAllLines($CsvPath, @($lines.ToArray()), $utf8Bom)
    $authorCount = @($sorted).Count
    Write-Host ("CSV ecrit : {0}" -f $CsvPath) -ForegroundColor DarkCyan
    Write-Host ("  - Auteurs : {0}" -f $authorCount) -ForegroundColor DarkCyan
    return $CsvPath
}