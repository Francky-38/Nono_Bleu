# ===== SCRIPT DE LANCEMENT =====
# Lance le collecteur de liens avec la configuration du fichier config.ps1
# Cette application est portable - elle peut être déplacée n'importe où

param(
    [string]$RootPath = "",           # Si vide, utilise config.ps1
    [string]$OutputDir = "",          # Si vide, utilise config.ps1
    [bool]$Verbose = $true,
    [bool]$UseConfig = $true          # Utiliser config.ps1 par défaut
)

# Déterminer le dossier où se trouve ce script (RUN.ps1)
$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path

# Charger le fichier de configuration depuis le même dossier
Write-Host "`n[INFO] Chargement de la configuration..." -ForegroundColor Cyan
$configPath = Join-Path $scriptDir "config.ps1"
if (Test-Path $configPath) {
    & $configPath
} else {
    Write-Host "[ERREUR] Fichier config.ps1 non trouvé à : $configPath" -ForegroundColor Red
    exit 1
}

# Utiliser les valeurs de config si les paramètres ne sont pas fournis
if ($UseConfig -or [string]::IsNullOrEmpty($RootPath)) {
    $RootPath = $global:CONFIG_RootPath
}
if ($UseConfig -or [string]::IsNullOrEmpty($OutputDir)) {
    $OutputDir = $global:CONFIG_OutputDir
}

# Vérifier que le chemin racine existe
if (-not (Test-Path $RootPath)) {
    Write-Host "ERREUR : Le chemin racine n'existe pas : $RootPath" -ForegroundColor Red
    exit 1
}

# Afficher les paramètres utilisés
Write-Host "`n========== PARAMÈTRES ==========" -ForegroundColor Cyan
Write-Host "Chemin racine    : $RootPath"
Write-Host "Dossier output   : $OutputDir"
Write-Host "Mode verbose     : $Verbose"
Write-Host "Encodage         : $($global:CONFIG_Encoding)"
Write-Host "Délimiteur       : $($global:CONFIG_Delimiter)"
Write-Host "================================`n" -ForegroundColor Cyan

# Lancer le script principal (depuis le même dossier)
$collectScriptPath = Join-Path $scriptDir "Collect-Links.ps1"
if (-not (Test-Path $collectScriptPath)) {
    Write-Host "[ERREUR] Script Collect-Links.ps1 non trouvé à : $collectScriptPath" -ForegroundColor Red
    exit 1
}
& $collectScriptPath -RootPath $RootPath -OutputDir $OutputDir -Verbose $Verbose

Write-Host "`n[OK] Exécution terminée" -ForegroundColor Green
Write-Host "Consultez les fichiers de sortie dans : $OutputDir`n"
