@echo off
chcp 65001 >nul
title suivi-commandes
color F0
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0Show-CommandeDatabaseGui.ps1"
