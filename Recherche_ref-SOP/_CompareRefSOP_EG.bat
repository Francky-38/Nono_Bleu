@echo off
color F0
PowerShell -ExecutionPolicy Bypass -File "%~dp0DataDoc\Scripts\Compare-ReferencesExcel.ps1" -ConfigPath "%~dp0..\_CONFIG\datadoc_EG.ps1"
pause
