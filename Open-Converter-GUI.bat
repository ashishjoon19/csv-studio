@echo off
title Local CSV to Excel Converter
start "" powershell.exe -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -STA -File "%~dp0scripts\CsvConverter.Gui.ps1"
