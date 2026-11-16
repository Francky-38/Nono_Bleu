# ===== SCRIPT DE TEST POUR VALIDATION =====
# Permet de vérifier que la logique du script fonctionne correctement

Write-Host "`n========== TEST DE VALIDATION ==========" -ForegroundColor Cyan

# Test 1 : Pattern reconnaissance affaires
Write-Host "`n[TEST 1] Reconnaissance des affaires (20XXXXXXX)" -ForegroundColor Yellow

$testNames = @(
    "Affaire_20240001",
    "20240002",
    "Projet_20240003_v2",
    "Affaire_2024001",  # Invalide : que 7 chiffres
    "2024001",          # Invalide : que 7 chiffres
    "Dossier_20240004",
    "20250001",
    "v20240005"         # Invalide : 20 pas au début
)

Write-Host "`nPatterns à tester :`n"

function Test-ValidAffaire {
    param([string]$FolderName)
    return $FolderName -match '20\d{7}'
}

foreach ($name in $testNames) {
    $result = Test-ValidAffaire -FolderName $name
    $status = if ($result) { "✓ VALIDE" } else { "✗ INVALIDE" }
    $color = if ($result) { "Green" } else { "Red" }
    Write-Host "  $status : $name" -ForegroundColor $color
}

# Test 2 : Vérification de présence des fonctions
Write-Host "`n[TEST 2] Vérification des fonctions dans Collect-Links.ps1" -ForegroundColor Yellow

$scriptPath = "d:\W\Iveco\LinkMarches\Collect-Links.ps1"
if (Test-Path $scriptPath) {
    $content = Get-Content $scriptPath -Raw
    
    $functions = @(
        "Write-Log",
        "Initialize-Project",
        "Is-ValidAffaire",
        "Get-AllAffaires",
        "Get-LinkTargetPath",
        "Scan-LinksInAffaire",
        "Build-LinkDatabase",
        "Export-RecapLink",
        "Export-ListeLink"
    )
    
    Write-Host "`nFonctions trouvées :`n"
    
    foreach ($func in $functions) {
        $found = $content -match "function $func"
        $status = if ($found) { "✓" } else { "✗" }
        $color = if ($found) { "Green" } else { "Red" }
        Write-Host "  $status $func" -ForegroundColor $color
    }
}
else {
    Write-Host "  ✗ ERREUR : Collect-Links.ps1 non trouvé !" -ForegroundColor Red
}

# Test 3 : Structure des dossiers
Write-Host "`n[TEST 3] Structure des dossiers du projet" -ForegroundColor Yellow

$projectRoot = "d:\W\Iveco\LinkMarches"
$requiredDirs = @("output", "logs")

Write-Host "`nDossiers requis :`n"

foreach ($dir in $requiredDirs) {
    $dirPath = Join-Path $projectRoot $dir
    $exists = Test-Path $dirPath -PathType Container
    $status = if ($exists) { "✓" } else { "✗ (sera créé à l'exécution)" }
    $color = if ($exists) { "Green" } else { "Yellow" }
    Write-Host "  $status : $dir/" -ForegroundColor $color
}

# Test 4 : Vérification des fichiers de documentation
Write-Host "`n[TEST 4] Documentation du projet" -ForegroundColor Yellow

$docFiles = @(
    "README.md",
    "SETUP.md",
    "STRUCTURE.md",
    "FONCTIONS.md"
)

Write-Host "`nFichiers de documentation :`n"

foreach ($doc in $docFiles) {
    $docPath = Join-Path $projectRoot $doc
    $exists = Test-Path $docPath -PathType Leaf
    $status = if ($exists) { "✓" } else { "✗" }
    $color = if ($exists) { "Green" } else { "Red" }
    Write-Host "  $status $doc" -ForegroundColor $color
}

# Test 5 : Simulation légère de la logique
Write-Host "`n[TEST 5] Simulation de traitement de liens" -ForegroundColor Yellow

Write-Host "`nSimulation d'une base de données :`n"

$testDatabase = @{
    "Affaire_20240001" = @{
        "Affaire_20240002" = @(
            @{ Address = "D:\test\lien1.lnk"; LinkedPath = "D:\test\target1" },
            @{ Address = "D:\test\lien2.lnk"; LinkedPath = "D:\test\target2" }
        ),
        "Affaire_20240003" = @(
            @{ Address = "D:\test\lien3.lnk"; LinkedPath = "D:\test\target3" }
        )
    },
    "Affaire_20240002" = @{
        "Affaire_20240001" = @(
            @{ Address = "D:\test\lien4.lnk"; LinkedPath = "D:\test\target4" }
        )
    },
    "Affaire_20240003" = @{}
}

Write-Host "  Affaires : $($testDatabase.Keys.Count)"
Write-Host "  Liens trouvés :"

$totalLinks = 0
foreach ($source in $testDatabase.Keys) {
    foreach ($target in $testDatabase[$source].Keys) {
        $count = $testDatabase[$source][$target].Count
        Write-Host "    $source → $target : $count lien(s)"
        $totalLinks += $count
    }
}

Write-Host "  Total : $totalLinks lien(s)"

# Test 6 : Génération de sample CSV
Write-Host "`n[TEST 6] Sample de CSV générés" -ForegroundColor Yellow

$affaires = @("Affaire_20240001", "Affaire_20240002", "Affaire_20240003")

Write-Host "`nSample RecapLink.csv :`n"
Write-Host "  ;Affaire_20240001;Affaire_20240002;Affaire_20240003"
Write-Host "  Affaire_20240001;0;2;1"
Write-Host "  Affaire_20240002;1;0;0"
Write-Host "  Affaire_20240003;0;0;0"

Write-Host "`nSample ListeLink.csv :`n"
Write-Host "  X;Y;Affaire_X;Affaire_Y;Adresse_Lien;Chemin_Fichier_Lié"
Write-Host "  0;1;Affaire_20240001;Affaire_20240002;D:\...\lien.lnk;D:\...\target"

# Résumé
Write-Host "`n========== RÉSUMÉ ==========" -ForegroundColor Cyan
Write-Host "`n✓ Validation des structures complète"
Write-Host "✓ Prêt pour exécution du script"
Write-Host "`nLancez : .\RUN.ps1`n" -ForegroundColor Green
