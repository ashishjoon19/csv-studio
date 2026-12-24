@echo off
title Local Automated CSV-to-Excel Watcher (OFFLINE)
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0scripts\Watch-CsvFolder.ps1"
pause
