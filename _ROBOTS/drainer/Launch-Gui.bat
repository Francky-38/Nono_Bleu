@echo off
chcp 65001 >nul
title Drainer - ramassage des donnees
color F0
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0Show-DrainerGui.ps1"
