@echo off
title Detector de Repeticiones para Word (.docx)
cd /d "%~dp0.."

where node >nul 2>nul
if %errorlevel% neq 0 (
  echo No se encontro Node.js instalado en el equipo.
  echo Por favor instala Node.js desde https://nodejs.org/ e intentalo de nuevo.
  pause
  exit /b 1
)

if not exist "node_modules" (
  echo Instalando dependencias por primera vez...
  call npm.cmd install
  if %errorlevel% neq 0 (
    echo Hubo un problema al instalar las dependencias.
    pause
    exit /b 1
  )
)

echo Iniciando la aplicacion web local...
start "" "http://localhost:5173"
call npm.cmd run dev
pause
