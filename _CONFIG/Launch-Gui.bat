@echo off
chcp 65001 >nul
title Configuration Nono_bleu - profil station
color F0
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0Show-ConfigProfileGui.ps1"
