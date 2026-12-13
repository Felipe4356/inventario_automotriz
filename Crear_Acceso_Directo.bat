@echo off
title Crear Acceso Directo con Icono en el Escritorio
cd /d "%~dp0"
powershell -NoProfile -ExecutionPolicy Bypass -Command "$WshShell = New-Object -ComObject WScript.Shell; $Desktop = [Environment]::GetFolderPath('Desktop'); $Shortcut = $WshShell.CreateShortcut(\"$Desktop\Inventario Automotriz.lnk\"); $Shortcut.TargetPath = \"%~dp0Inventario Automotriz.vbs\"; $Shortcut.WorkingDirectory = \"%~dp0\"; $Shortcut.IconLocation = \"%~dp0icon.ico, 0\"; $Shortcut.Description = \"Sistema de Inventario Automotriz\"; $Shortcut.Save(); Write-Host 'Acceso directo con icono creado con exito en tu Escritorio!';"
pause
