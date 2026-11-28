# ===== SCRIPT DE COLLECTE DES LIENS ENTRE AFFAIRES =====
# Projet LinkMarches
# Objectif : Cartographier les liens entre affaires dans l'arborescence serveur

param(
    [string]$RootPath = "",
    [string]$OutputDir = "",
    [bool]$Verbose = $true,
    [bool]$LoadConfig = $true
)

# Charger la configuration si elle n'est pas déjà chargée
if ($LoadConfig -and -not (Test-Path variable:global:CONFIG_Encoding)) {
    # Déterminer le dossier où se trouve ce script
    $scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
    $configPath = Join-Path $scriptDir "config.ps1"
    if (Test-Path $configPath) {
        & $configPath | Out-Null
    }
}

# Si OutputDir est vide, utiliser celui de la config
if ([string]::IsNullOrEmpty($OutputDir) -and (Test-Path variable:global:CONFIG_OutputDir)) {
    $OutputDir = $global:CONFIG_OutputDir
}

# Utiliser les valeurs de la configuration
$ConfigEncoding = if (Test-Path variable:global:CONFIG_Encoding) { $global:CONFIG_Encoding } else { "UTF-8" }
$ConfigDelimiter = if (Test-Path variable:global:CONFIG_Delimiter) { $global:CONFIG_Delimiter } else { ";" }
$logFile = if (Test-Path variable:global:CONFIG_LogFile) { $global:CONFIG_LogFile } else { "execution.log" }

# ===== FUNCTIONS =====

function Write-Log {
    param([string]$Message, [string]$Level = "INFO")
    
    $timestamp = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
    $logMessage = "[$timestamp] [$Level] $Message"
    
    if ($Verbose) { Write-Host $logMessage }
    Add-Content -Path $logFile -Value $logMessage -ErrorAction SilentlyContinue
}

function Initialize-Project {
    param([string]$OutputPath)
    
    Write-Log "Initialisation du projet..."
    
    if (-not (Test-Path $OutputPath)) {
        New-Item -ItemType Directory -Path $OutputPath -Force | Out-Null
        Write-Log "Dossier output créé : $OutputPath"
    }
    
    # Créer le dossier logs (relatif à l'app)
    $logsDir = Split-Path -Parent $logFile
    if (-not (Test-Path $logsDir)) {
        New-Item -ItemType Directory -Path $logsDir -Force | Out-Null
    }
}

function Test-ValidAffaire {
    param([string]$FolderName)
    
    # Cherche une référence de 9 chiffres commençant par 20
    return $FolderName -match '20\d{7}'
}

function Get-AllAffaires {
    param([string]$RootPath)
    
    Write-Log "Récupération de la liste des affaires..."
    
    try {
        $rootDir = New-Object System.IO.DirectoryInfo($RootPath)
        
        if (-not $rootDir.Exists) {
            Write-Log "Le chemin racine n'existe pas : $RootPath" "ERROR"
            return @()
        }
        
        # Chercher tous les dossiers contenant une référence 20XXXXXXX (récursif)
        $script:affaires = [System.Collections.ArrayList]@()
        
        function Get-FoldersRecursive {
            param([System.IO.DirectoryInfo]$dir)
            
            try {
                $subdirs = $dir.GetDirectories()
                foreach ($subdir in $subdirs) {
                    if (Test-ValidAffaire -FolderName $subdir.Name) {
                        [void]$script:affaires.Add($subdir)
                    }
                    Get-FoldersRecursive $subdir
                }
            }
            catch {
                Write-Log "Impossible d'accéder à $($dir.FullName) : $_" "WARNING"
            }
        }
        
        Get-FoldersRecursive $rootDir
        
        Write-Log "Affaires trouvées : $($script:affaires.Count)"
        
        foreach ($affaire in ($script:affaires | Sort-Object Name)) {
            Write-Log "  - $($affaire.Name)"
        }
        
        return @($script:affaires)
    }
    catch {
        Write-Log "Erreur lors de la récupération des affaires : $_" "ERROR"
        return @()
    }
}

function Get-LinkTargetPath {
    param([string]$LnkPath)
    
    try {
        $shell = New-Object -ComObject WScript.Shell
        $shortcut = $shell.CreateShortCut($LnkPath)
        
        $targetPath = $shortcut.TargetPath
        
        # Vérifier que le chemin n'est pas vide
        if ([string]::IsNullOrWhiteSpace($targetPath)) {
            Write-Log "Raccourci vide (pas de cible) : $LnkPath" "WARNING"
            return $null
        }
        
        return $targetPath
    }
    catch {
        Write-Log "Impossible de lire le raccourci $LnkPath : $_" "WARNING"
        return $null
    }
}

function Test-LinkTarget {
    param([string]$TargetPath)
    
    # Vérifie si le chemin cible existe (utilise multiple méthodes pour robustesse)
    # Importante : doit être STRICT sur l'existence exacte du fichier
    
    try {
        # Méthode 1 : Test-Path avec LiteralPath (précis, gère caractères spéciaux)
        if (Test-Path -LiteralPath $TargetPath -ErrorAction SilentlyContinue) {
            return $true
        }
        
        # Méthode 2 : FileInfo .NET (pour chemins longs)
        $file = New-Object System.IO.FileInfo($TargetPath)
        if ($file.Exists) { 
            return $true 
        }
        
        # Méthode 3 : DirectoryInfo .NET (pour dossiers)
        $dir = New-Object System.IO.DirectoryInfo($TargetPath)
        if ($dir.Exists) { 
            return $true 
        }
        
        # Méthode 4 : Chercher des fichiers similaires (extension différente)
        $parentDir = Split-Path -Parent $TargetPath
        $fileName = Split-Path -Leaf $TargetPath
        
        if ($parentDir -and (Test-Path -LiteralPath $parentDir -PathType Container -ErrorAction SilentlyContinue)) {
            # Le parent existe, chercher le fichier sans tenir compte de l'extension
            $fileWithoutExt = [System.IO.Path]::GetFileNameWithoutExtension($fileName)
            $similarFiles = Get-ChildItem -Path $parentDir -Filter "$fileWithoutExt*" -ErrorAction SilentlyContinue
            
            if ($similarFiles.Count -gt 0) {
                # Fichier similar trouvé mais avec extension différente
                Write-Log "    Attention : fichier similar trouvé (extension différente)" "WARNING"
                Write-Log "      Cherché : $TargetPath" "WARNING"
                Write-Log "      Trouvé : $($similarFiles[0].FullName)" "WARNING"
                return $false  # Considérer comme BROKEN (extension exacte manquante)
            }
            
            # Parent existe mais pas le fichier
            return $false
        }
        
        # Parent n'existe pas → lien rompu
        return $false
    }
    catch {
        # En cas d'erreur système : être prudent et retourner false
        # plutôt que d'assumer que c'est valide
        Write-Log "    Erreur lors de la vérification du chemin $TargetPath : $_" "WARNING"
        return $false
    }
}

function Get-AffaireNumber {
    param([string]$Path)
    
    # Cherche le pattern 20\d{7} (9 chiffres commençant par 20)
    if ($Path -match '20\d{7}') {
        return $matches[0]
    }
    return $null
}

function Get-LinkClassification {
    param(
        [string]$TargetPath,
        [hashtable]$AffairesDict
    )
    
    # Retourne : @{ Type = "BROKEN|EXTERNAL|AFFAIRE"; Value = "numéro ou nom" }
    
    # Vérifier si le lien existe
    if (-not (Test-LinkTarget -TargetPath $TargetPath)) {
        return @{ Type = "BROKEN"; Value = "__LIENS_ROMPUS" }
    }
    
    # Chercher un numéro d'affaire dans le chemin
    $affaireNumber = Get-AffaireNumber -Path $TargetPath
    
    if ($null -ne $affaireNumber) {
        # Chercher si une affaire avec ce numéro existe
        foreach ($affaireName in $AffairesDict.Keys) {
            if ($affaireName -match $affaireNumber) {
                return @{ Type = "AFFAIRE"; Value = $affaireName }
            }
        }
        # Numéro trouvé mais affaire non enregistrée
        # On retourne l'identifiant pour créer une nouvelle entrée
        return @{ Type = "AFFAIRE_UNKNOWN"; Value = "AFFAIRE_$affaireNumber" }
    }
    
    # Pas de numéro d'affaire trouvé = lien extérieur
    return @{ Type = "EXTERNAL"; Value = "__LIENS_EXTERIEURS" }
}

function Find-LinksInAffaire {
    param(
        [string]$AffairePath,
        [string]$AffaireName,
        [hashtable]$AffairesDict
    )
    
    $linksFound = [System.Collections.ArrayList]@()
    
    try {
        $affaireDir = New-Object System.IO.DirectoryInfo($AffairePath)
        
        if (-not $affaireDir.Exists) {
            Write-Log "Le dossier de l'affaire n'existe pas : $AffairePath" "WARNING"
            return @()
        }
        
        # Chercher tous les fichiers .lnk (récursif avec gestion .NET)
        $script:shortcuts = [System.Collections.ArrayList]@()
        
        function Get-FilesRecursive {
            param([System.IO.DirectoryInfo]$dir)
            try {
                $files = $dir.GetFiles("*.lnk")
                foreach ($file in $files) {
                    [void]$script:shortcuts.Add($file)
                }
                $subdirs = $dir.GetDirectories()
                foreach ($subdir in $subdirs) {
                    Get-FilesRecursive $subdir
                }
            }
            catch {
                Write-Log "    Impossible d'accéder à $($dir.FullName) : $_" "WARNING"
            }
        }
        
        Get-FilesRecursive $affaireDir
        
        Write-Log "  Raccourcis trouvés dans $AffaireName : $($script:shortcuts.Count)"
        
        foreach ($shortcut in $script:shortcuts) {
            $targetPath = Get-LinkTargetPath -LnkPath $shortcut.FullName
            
            if ($null -ne $targetPath) {
                # Classifier le lien
                $classification = Get-LinkClassification -TargetPath $targetPath -AffairesDict $AffairesDict
                
                $linkInfo = @{
                    Address       = $shortcut.FullName
                    LinkedPath    = $targetPath
                    TargetAffaire = $classification.Value
                    Type          = $classification.Type
                }
                [void]$linksFound.Add($linkInfo)
                
                # Log différencié selon le type
                switch ($classification.Type) {
                    "BROKEN"        { Write-Log "    LIEN ROMPU : $AffaireName -> $($classification.Value)" "WARNING" }
                    "EXTERNAL"      { Write-Log "    Lien extérieur : $AffaireName -> EXTERNE" }
                    "AFFAIRE"       { Write-Log "    Lien trouvé : $AffaireName -> $($classification.Value)" }
                    "AFFAIRE_UNKNOWN" { Write-Log "    Lien vers affaire non enregistrée : $AffaireName -> $($classification.Value)" }
                }
            }
        }
    }
    catch {
        Write-Log "Erreur lors du scan de $AffaireName : $_" "ERROR"
    }
    
    return @($linksFound)
}

function New-LinkDatabase {
    param(
        [array]$Affaires
    )
    
    Write-Log "Construction de la base de liens..."
    
    # Structure : @{
    #     "Affaire1" = @{
    #         "__LIENS_ROMPUS" = @(...),
    #         "__LIENS_EXTERIEURS" = @(...),
    #         "Affaire2" = @(...),
    #         "Affaire3" = @(...),
    #         ...
    #     }
    # }
    
    $database = @{}
    $affairesDict = @{}  # Dictionnaire pour lookup rapide
    $allTargetAffaires = @{}  # Tracking de toutes les affaires cibles trouvées
    
    # Créer le dictionnaire des affaires
    foreach ($affaire in $Affaires) {
        $affaireName = $affaire.Name
        $database[$affaireName] = @{}
        $affairesDict[$affaireName] = $affaire.FullName
    }
    
    # Scanner chaque affaire
    foreach ($affaire in $Affaires) {
        $affaireName = $affaire.Name
        Write-Log "Scan de l'affaire : $affaireName"
        
        $linksFound = Find-LinksInAffaire -AffairePath $affaire.FullName -AffaireName $affaireName -AffairesDict $affairesDict
        
        # Grouper par affaire cible (deuxième dimension)
        foreach ($link in $linksFound) {
            $targetAffaire = $link.TargetAffaire
            
            # Créer l'entrée si elle n'existe pas
            if (-not $database[$affaireName].ContainsKey($targetAffaire)) {
                $database[$affaireName][$targetAffaire] = @()
            }
            
            # Ajouter le lien
            $database[$affaireName][$targetAffaire] += @{
                Address    = $link.Address
                LinkedPath = $link.LinkedPath
                Type       = $link.Type
            }
            
            # Tracker les affaires cibles (pour les utiliser dans RecapLink)
            if ($targetAffaire -notmatch '^__' -and $link.Type -eq "AFFAIRE") {
                $allTargetAffaires[$targetAffaire] = $true
            }
            elseif ($targetAffaire -notmatch '^__' -and $link.Type -eq "AFFAIRE_UNKNOWN") {
                $allTargetAffaires[$targetAffaire] = $true
            }
        }
    }
    
    # Ajouter les réserves spéciales en premier dans chaque affaire
    # (ces réserves existent même si aucun lien ne les utilise)
    foreach ($affaireName in $database.Keys) {
        $db = $database[$affaireName]
        
        # Initialiser les deux réserves s'ils ne sont pas déjà présents
        if (-not $db.ContainsKey("__LIENS_ROMPUS")) {
            $db["__LIENS_ROMPUS"] = @()
        }
        if (-not $db.ContainsKey("__LIENS_EXTERIEURS")) {
            $db["__LIENS_EXTERIEURS"] = @()
        }
    }
    
    return @{
        Database           = $database
        AllTargetAffaires  = $allTargetAffaires.Keys | Sort-Object
        AllSourceAffaires  = $Affaires.Name | Sort-Object
    }
}

function Export-RecapLink {
    param(
        [hashtable]$DatabaseInfo,
        [string]$OutputPath
    )
    
    Write-Log "Génération de RecapLink.csv..."
    
    # Matrice : affaires en lignes, deuxième dimension en colonnes
    # Deuxième dimension : __LIENS_ROMPUS, __LIENS_EXTERIEURS, puis affaires dynamiques
    
    $database = $DatabaseInfo.Database
    $sourceAffaires = $DatabaseInfo.AllSourceAffaires
    
    # Lister tous les targets potentiels
    $allTargetsRaw = @()
    $allTargetsRaw += "__LIENS_ROMPUS"
    $allTargetsRaw += "__LIENS_EXTERIEURS"
    $allTargetsRaw += @($DatabaseInfo.AllTargetAffaires | Where-Object { $_ -notmatch '^__' })
    
    foreach ($affaire in $sourceAffaires) {
        if ($affaire -notin $allTargetsRaw) {
            $allTargetsRaw += $affaire
        }
    }
    
    # Ne conserver que les colonnes avec au moins un lien (somme > 0)
    $allTargets = @()
    foreach ($target in $allTargetsRaw) {
        $total = 0
        foreach ($source in $sourceAffaires) {
            if ($database[$source].ContainsKey($target)) {
                $total += $database[$source][$target].Count
            }
        }
        if ($total -gt 0) {
            $allTargets += $target
        }
    }
    
    $csv = @()
    
    # En-têtes
    $header = @("") + $allTargets
    $csv += ($header -join ";")
    
    # Lignes
    foreach ($affaireX in $sourceAffaires) {
        $row = @($affaireX)
        
        foreach ($affaireY in $allTargets) {
            if ($affaireX -eq $affaireY) {
                # Pas de self-link
                $row += "0"
            }
            else {
                $count = if ($database[$affaireX].ContainsKey($affaireY)) {
                    $database[$affaireX][$affaireY].Count
                }
                else {
                    0
                }
                $row += $count
            }
        }
        
        $csv += ($row -join ";")
    }
    
    $outputFile = Join-Path $OutputPath "RecapLink.csv"
    Set-Content -Path $outputFile -Value $csv -Encoding $ConfigEncoding
    Write-Log "RecapLink.csv créé : $outputFile (Encodage: $ConfigEncoding, Délimiteur: $ConfigDelimiter)"
}

function Export-ListeLink {
    param(
        [hashtable]$DatabaseInfo,
        [string]$OutputPath
    )
    
    Write-Log "Génération de ListeLink.csv..."
    
    $database = $DatabaseInfo.Database
    $sourceAffaires = $DatabaseInfo.AllSourceAffaires
    
    # Lister tous les targets potentiels puis filtrer (colonnes avec au moins un lien)
    $allTargetsRaw = @()
    $allTargetsRaw += "__LIENS_ROMPUS"
    $allTargetsRaw += "__LIENS_EXTERIEURS"
    $allTargetsRaw += @($DatabaseInfo.AllTargetAffaires | Where-Object { $_ -notmatch '^__' })
    
    foreach ($affaire in $sourceAffaires) {
        if ($affaire -notin $allTargetsRaw) {
            $allTargetsRaw += $affaire
        }
    }
    
    $allTargets = @()
    foreach ($target in $allTargetsRaw) {
        $total = 0
        foreach ($source in $sourceAffaires) {
            if ($database[$source].ContainsKey($target)) {
                $total += $database[$source][$target].Count
            }
        }
        if ($total -gt 0) {
            $allTargets += $target
        }
    }
    
    $csv = @()
    $header = "X;Y;Affaire_X;Affaire_Y;Type_Lien;Adresse_Lien;Chemin_Fichier_Lié"
    $csv += $header
    
    $x = 0
    
    foreach ($affaireX in $sourceAffaires) {
        $y = 0
        
        foreach ($affaireY in $allTargets) {
            if ($database[$affaireX].ContainsKey($affaireY)) {
                foreach ($link in $database[$affaireX][$affaireY]) {
                    $type = $link.Type
                    $row = @(
                        $x,
                        $y,
                        $affaireX,
                        $affaireY,
                        $type,
                        $link.Address,
                        $link.LinkedPath
                    )
                    $csv += ($row -join ";")
                }
            }
            
            $y++
        }
        
        $x++
    }
    
    $outputFile = Join-Path $OutputPath "ListeLink.csv"
    Set-Content -Path $outputFile -Value $csv -Encoding $ConfigEncoding
    Write-Log "ListeLink.csv créé : $outputFile"
}

# ===== MAIN =====

$startTime = Get-Date

Write-Log "===== DÉMARRAGE DU SCRIPT ====="
Write-Log "Chemin racine : $RootPath"
Write-Log "Dossier output : $OutputDir"

try {
    # 1. Initialisation
    Initialize-Project -OutputPath $OutputDir
    
    # 2. Récupération des affaires
    $affaires = Get-AllAffaires -RootPath $RootPath
    
    if ($affaires.Count -eq 0) {
        Write-Log "Aucune affaire trouvée. Arrêt du script." "WARNING"
        exit
    }
    
    # 3. Construction de la base de données
    $databaseInfo = New-LinkDatabase -Affaires $affaires
    
    # 4. Export des fichiers CSV
    Export-RecapLink -DatabaseInfo $databaseInfo -OutputPath $OutputDir
    Export-ListeLink -DatabaseInfo $databaseInfo -OutputPath $OutputDir
    
    # 5. Résumé
    $duration = (Get-Date) - $startTime
    Write-Log "===== SCRIPT TERMINÉ AVEC SUCCÈS ====="
    Write-Log "Durée d'exécution : $($duration.TotalSeconds) secondes"
    Write-Log "Affaires source : $($databaseInfo.AllSourceAffaires.Count)"
    Write-Log "Affaires cible : $($databaseInfo.AllTargetAffaires.Count)"
}
catch {
    Write-Log "ERREUR CRITIQUE : $_" "ERROR"
    exit 1
}
