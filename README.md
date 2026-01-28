# Script-de-Recuperaci-n-Autom-tica-H-brido-para-CMD-Y-POWERSHELL-
Este script permite recuperar archivos específicos moviéndolos al Escritorio. Funciona ejecutándolo desde CMD o PowerShell sin errores de sintaxis, ya que usa un contenedor Batch para llamar a PowerShell.


Este es el Codigo que utilizamos para el archivo

@echo off
:: ---------------------------------------------------------
:: SCRIPT DE RECUPERACIÓN DE PAPELERA (Híbrido Batch/PS)
:: ---------------------------------------------------------

:: 1. CONFIGURACIÓN: Define qué buscar (nombre o parte del hash)
set "ARCHIVO_A_BUSCAR=00af93"

echo [*] Escaneando la papelera en busca de: "%ARCHIVO_A_BUSCAR%"...

:: 2. LÓGICA (PowerShell embebido):
::    - Crea objeto Shell.Application
::    - Accede al Namespace 0xa (Papelera)
::    - Filtra por nombre y mueve al Escritorio
powershell -Command "$Nombre='%ARCHIVO_A_BUSCAR%'; $Shell=New-Object -ComObject Shell.Application; $Papelera=$Shell.NameSpace(0xa); $Item=$Papelera.Items()|Where-Object{$_.Name -like '*' + $Nombre + '*'}|Select-Object -First 1; if($Item){ $Escritorio=$Shell.NameSpace([System.Environment]::GetFolderPath('Desktop')); $Escritorio.MoveHere($Item); Write-Host '[+] EXITO: Archivo recuperado en el Escritorio.' -ForegroundColor Green } else { Write-Host '[-] ERROR: Archivo no encontrado.' -ForegroundColor Red }"

echo.
pause
