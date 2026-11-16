@echo off
start "" powershell.exe -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File "%~dp0DataDoc\Scripts\SearchGui-LiveText.ps1" -ConfigPath "%~dp0..\_CONFIG\datadoc_NG.ps1"
