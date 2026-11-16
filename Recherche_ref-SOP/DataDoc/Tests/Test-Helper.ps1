<#
.SYNOPSIS
    Tests des fonctions du projet

.DESCRIPTION
    Exemples de tests pour valider les fonctions

.EXAMPLE
    .\Tests\Test-Helper.ps1
#>

# Charger les fonctions Ã  tester
. ../Functions/Helper.ps1

Write-Host "`nâ•”â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•—" -ForegroundColor DarkYellow
Write-Host "â•‘          Tests - Projet Iveco         â•‘" -ForegroundColor DarkYellow
Write-Host "â•šâ•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•`n" -ForegroundColor DarkYellow

# Test 1: Get-WelcomeMessage
Write-Host "Test 1: Get-WelcomeMessage" -ForegroundColor DarkCyan
try {
    Get-WelcomeMessage -Message "Test message"
    Write-Host "âœ“ Test 1 rÃ©ussi`n" -ForegroundColor Green
} catch {
    Write-Host "âœ— Test 1 Ã©chouÃ©: $_`n" -ForegroundColor Red
}

# Test 2: Get-SystemInfo
Write-Host "Test 2: Get-SystemInfo" -ForegroundColor DarkCyan
try {
    Get-SystemInfo
    Write-Host "âœ“ Test 2 rÃ©ussi`n" -ForegroundColor Green
} catch {
    Write-Host "âœ— Test 2 Ã©chouÃ©: $_`n" -ForegroundColor Red
}

Write-Host "â•”â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•—" -ForegroundColor DarkYellow
Write-Host "â•‘      Tous les tests sont terminÃ©s      â•‘" -ForegroundColor DarkYellow
Write-Host "â•šâ•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•`n" -ForegroundColor DarkYellow
