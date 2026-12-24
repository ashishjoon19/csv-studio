@echo off
title Local CSV to Excel Converter (Drop & Convert)
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0scripts\Convert-CsvToXlsx.ps1" -PauseOnExit %*
