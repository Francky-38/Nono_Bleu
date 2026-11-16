#Requires -Version 5.1
<#
.SYNOPSIS
Script de compilation de presentation PowerPoint

.DESCRIPTION
Ce script compile une nouvelle presentation PowerPoint en assemblant
des slides issus de plusieurs fichiers sources selon une table descriptive.

.AUTHOR
Franck Ginhoux
#>

param(
    [string]$ConfigPath = ""
)

# ==================== INITIALISATION ====================
# Charger les fichiers de configuration et de fonctions

# Determiner le repertoire racine du projet
if ($PSScriptRoot) {
    $ScriptRoot = Split-Path -Path $PSScriptRoot -Parent
} else {
    $CurrentDir = Get-Location
    $TestPath = $CurrentDir
    $Found = $false
    for ($i = 0; $i -lt 5; $i++) {
        if (Test-Path (Join-Path $TestPath "Functions\Helper.ps1")) {
            $ScriptRoot = $TestPath
            $Found = $true
            break
        }
        $TestPath = Split-Path -Parent $TestPath
    }
    
    if (-not $Found) {
        Write-Error "Impossible de trouver le repertoire du projet DataDoc"
        exit 1
    }
}

# Changer le repertoire de travail vers la racine du projet
Set-Location $ScriptRoot

. (Join-Path $ScriptRoot "Functions\Resolve-ConfigPath.ps1")
$ConfigPath = Resolve-DataDocConfigPath -ConfigPath $ConfigPath -ScriptRoot (Join-Path $ScriptRoot "Scripts")
. $ConfigPath | Out-Null
$HelperPath = Join-Path $ScriptRoot "Functions\Helper.ps1"

Write-Host "Repertoire racine: $ScriptRoot" -ForegroundColor DarkGray
Write-Host "Config: $ConfigPath" -ForegroundColor DarkGray
Write-Host "Helper: $HelperPath" -ForegroundColor DarkGray

if (-not (Test-Path $HelperPath)) {
    Write-Error "Fichier Helper non trouve : $HelperPath"
    exit 1
}

# Sourcer les fonctions (config deja chargee)
. $HelperPath

# ==================== CONFIGURATION ====================

# ParamÃ¨tres de la prÃ©sentation Ã  compiler
$ModelePath = "D:\W\Iveco\PowerShell\Modele.pptx"
$OutputFileName = "Test_compil_01.pptx"
$OutputPath = "D:\W\Iveco"

# Table descriptive des pages Ã  compiler
# Chaque Ã©lÃ©ment contient :
# - Source : Chemin du fichier PPTX source
# - PageSource : NumÃ©ro de la page Ã  copier (1-indexed)
$Pages = @(
    @{
        Source = "D:\W\Iveco\serveur\Affaires 2024000150SA\01-Dossiers ligne EL-EG\LIGNE EG0\Poste1\SOP P1 1.pptx"
        PageSource = 2
    },
    @{
        Source = "D:\W\Iveco\serveur\Affaires 2024000150SA\01-Dossiers ligne EL-EG\LIGNE EG0\Poste1\SOP P1 2.pptx"
        PageSource = 3
    },
    @{
        Source = "D:\W\Iveco\serveur\Affaires 2024000150SA\01-Dossiers ligne EL-EG\LIGNE EG0\Poste1\SOP P1 1.pptx"
        PageSource = 1
    }
)

# ==================== EXECUTION ====================

Write-Host "======================================================" -ForegroundColor DarkCyan
Write-Host "Compilation de Presentation PowerPoint" -ForegroundColor DarkCyan
Write-Host "======================================================" -ForegroundColor DarkCyan
Write-Host ""

# Appeler la fonction de compilation
New-CompiledPresentation -ModelePath $ModelePath `
                         -OutputFileName $OutputFileName `
                         -OutputPath $OutputPath `
                         -Pages $Pages

Write-Host ""
Write-Host "Compilation terminee !" -ForegroundColor Green
