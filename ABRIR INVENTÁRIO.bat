@echo off
cls
title Abrindo o inventario
echo.
echo   Abrindo o inventario...
set "PROGRAMA=%~dp0data\Inventario.ps1"
rem O programa abre sem janela preta, e esta aqui se fecha quando ele aparece na tela.
powershell.exe -NoProfile -Command "$p = Start-Process powershell.exe -WindowStyle Hidden -PassThru -ArgumentList ('-NoProfile -STA -ExecutionPolicy RemoteSigned -File ' + [char]34 + $env:PROGRAMA + [char]34); $null = $p.Handle; while (-not $p.HasExited -and $p.MainWindowHandle -eq 0) { Start-Sleep -Milliseconds 100; $p.Refresh() }; if ($p.HasExited -and $p.ExitCode) { exit 1 }"
if not errorlevel 1 exit /b
rem Nao abriu: tenta de novo nesta janela, para o erro aparecer.
powershell.exe -NoProfile -STA -ExecutionPolicy RemoteSigned -File "%PROGRAMA%"
if %errorlevel% neq 0 pause
