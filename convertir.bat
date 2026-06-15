@echo off
cd /d "%~dp0"
title generar-docx — Conversor Ryndem

:: ── Verificar Python ──────────────────────────────────────────
python --version >nul 2>&1
if errorlevel 1 (
    echo.
    echo  [ERROR] Python no encontrado.
    echo  Instala Python 3.10+ desde https://python.org
    echo  y asegurate de marcar "Add Python to PATH" durante la instalacion.
    echo.
    pause
    exit /b 1
)

:: ── Verificar python-docx ─────────────────────────────────────
python -c "import docx" >nul 2>&1
if errorlevel 1 (
    echo.
    echo  [ERROR] Falta la libreria python-docx.
    echo  Ejecuta en una terminal:
    echo.
    echo    pip install python-docx
    echo.
    pause
    exit /b 1
)

:: ── Verificar plantilla ───────────────────────────────────────
if not exist "Plantillas en Drive\Plantilla_Ryndem.docx" (
    echo.
    echo  [ERROR] No se encontro la plantilla.
    echo  Esperada en: %~dp0Plantillas en Drive\Plantilla_Ryndem.docx
    echo.
    echo  Descargala desde Google Drive y coloca el .docx en esa carpeta.
    echo.
    pause
    exit /b 1
)

:: ── Ejecutar ──────────────────────────────────────────────────
python convertir.py %*
if errorlevel 1 (
    echo.
    echo  [ERROR] El conversor termino con un error ^(codigo %errorlevel%^).
    pause
)
