# ===== CONFIGURATION DU PROJET LINKMARCHES =====
# Ce fichier est chargé automatiquement par RUN.ps1 et Collect-Links.ps1
# Modifiez les valeurs selon votre environnement
# Les chemins OUTPUT et LOG sont relatifs au dossier de l'application

# Déterminer le dossier racine de l'application
# (dossier où se trouvent RUN.ps1 et config.ps1)
$global:CONFIG_AppDir = Split-Path -Parent $MyInvocation.MyCommand.Path

# Chemins (adapter pour votre serveur)
$global:CONFIG_RootPath = "X:\PUBLIC\FAB\AIDE_BUS"  # À adapter : chemin du serveur Iveco

# Chemins relatifs au dossier de l'application (portables)
$global:CONFIG_OutputDir = Join-Path $global:CONFIG_AppDir "output"
$global:CONFIG_LogFile = Join-Path $global:CONFIG_AppDir "logs\execution.log"

# Fichiers de sortie
$global:CONFIG_CsvRecap = "RecapLink.csv"
$global:CONFIG_CsvDetail = "ListeLink.csv"

# Options de scan
$global:CONFIG_IncludeExtensions = @("*.lnk")  # Adapter si besoin d'autres extensions
$global:CONFIG_RecurseSubfolders = $true       # Exploration complète de l'arborescence

# Format de sortie
$global:CONFIG_Encoding = "UTF8"              # Encodage des fichiers CSV (valeurs : UTF8, UTF7, ASCII, Unicode, Default, etc.)
$global:CONFIG_Delimiter = ";"                 # Délimiteur des colonnes CSV

Write-Host "[CONFIG] Configuration chargée depuis config.ps1" -ForegroundColor Green
Write-Host "[CONFIG] Dossier application : $($global:CONFIG_AppDir)" -ForegroundColor Green
Write-Host "[CONFIG] Output : $($global:CONFIG_OutputDir)" -ForegroundColor Green
Write-Host "[CONFIG] Logs : $($global:CONFIG_LogFile)" -ForegroundColor Green
