#!/usr/bin/env pwsh
# ================================================================
#  generar-docx — Menu Principal
#  Lanzador interactivo para el conversor Ryndem  .md -> .docx
# ================================================================

#Requires -Version 5.1
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.Encoding]::UTF8

# ----------------------------------------------------------------
#  VALIDACION DE VERSION
# ----------------------------------------------------------------
$psVersion = $PSVersionTable.PSVersion
if ($psVersion.Major -lt 7) {
    Write-Host ""
    Write-Host "  =============================================="
    Write-Host "   generar-docx -- Requisito no cumplido"
    Write-Host "  =============================================="
    Write-Host ""
    Write-Host "  Este script requiere PowerShell 7 o superior."
    Write-Host ""
    Write-Host "  Version instalada : $($psVersion.Major).$($psVersion.Minor)"
    Write-Host "  Version requerida : 7.0 o superior"
    Write-Host ""
    Write-Host "  Como actualizar:"
    Write-Host "  1. Abre Microsoft Store y busca 'PowerShell'"
    Write-Host "  2. O descarga el instalador desde:"
    Write-Host "     https://aka.ms/powershell"
    Write-Host ""
    Write-Host "  Una vez instalado, abre 'PowerShell 7' (no 'Windows PowerShell')"
    Write-Host "  y vuelve a ejecutar este script."
    Write-Host ""
    Read-Host "  Presiona Enter para salir"
    exit 1
}

# Habilitar ANSI en Windows
try {
    Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
public class AnsiConsole {
    [DllImport("kernel32.dll")] public static extern IntPtr GetStdHandle(int n);
    [DllImport("kernel32.dll")] public static extern bool GetConsoleMode(IntPtr h, out uint m);
    [DllImport("kernel32.dll")] public static extern bool SetConsoleMode(IntPtr h, uint m);
    public static void Enable() {
        var h = GetStdHandle(-11); uint m;
        GetConsoleMode(h, out m); SetConsoleMode(h, m | 4);
    }
}
'@ -Language CSharp
    [AnsiConsole]::Enable()
} catch { }

$SCRIPT_DIR = $PSScriptRoot

# ----------------------------------------------------------------
#  COLORES
# ----------------------------------------------------------------
$ESC = [char]27
$R       = "${ESC}[0m"
$BOLD    = "${ESC}[1m"
$DIM     = "${ESC}[2m"
$BRED    = "${ESC}[1;31m"
$BGREEN  = "${ESC}[1;32m"
$BYELLOW = "${ESC}[1;33m"
$BCYAN   = "${ESC}[1;36m"
$WHITE   = "${ESC}[37m"
$BG_CYAN = "${ESC}[46m"

# ----------------------------------------------------------------
#  CONFIG
# ----------------------------------------------------------------
$APP_TITLE    = "generar-docx"
$APP_SUBTITLE = "Conversor Ryndem  .md -> .docx"
$APP_VERSION  = "v2.0"
$ACCENT       = $BCYAN
$SELECT_BG    = $BG_CYAN
$SELECT_FG    = "$BOLD$WHITE"

$MENU_OPTIONS = @(
    "[>]  Convertir un archivo .md"
    "[*]  Conversion masiva  (batch)"
    "[=]  Ver plantillas disponibles"
    "[?]  Verificar entorno"
    "[x]  Salir"
)

# ----------------------------------------------------------------
#  MOTOR DEL MENU
# ----------------------------------------------------------------
function Hide-Cursor { [Console]::CursorVisible = $false }
function Show-Cursor { [Console]::CursorVisible = $true }

function Draw-Menu([int]$Selected, [string[]]$Options) {
    [Console]::Clear()
    $w    = 54
    $line = [string]([char]0x2550) * ($w - 4)

    Write-Host "  $ACCENT${BOLD}╔${line}╗$R"
    Write-Host "  $ACCENT${BOLD}║$R  $BOLD$($APP_TITLE.PadRight($w - 8))$R  $ACCENT${BOLD}║$R"
    Write-Host "  $ACCENT${BOLD}╚${line}╝$R"
    Write-Host "  $DIM$APP_SUBTITLE$R    $DIM$APP_VERSION$R"
    Write-Host ""

    for ($i = 0; $i -lt $Options.Count; $i++) {
        $label = $Options[$i].PadRight($w - 10)
        if ($i -eq $Selected) {
            Write-Host "  ${SELECT_BG}${SELECT_FG}  >>  $label  $R"
        } else {
            Write-Host "  $DIM      $label$R"
        }
    }

    Write-Host ""
    Write-Host "  ${DIM}Arriba/Abajo  *  Enter  *  Esc/Q Salir$R"
}

function Select-Option([string[]]$Options) {
    $sel = 0; $count = $Options.Count
    Hide-Cursor
    try {
        while ($true) {
            Draw-Menu -Selected $sel -Options $Options
            $key = [Console]::ReadKey($true)
            switch ($key.Key) {
                ([ConsoleKey]::UpArrow)   { if ($sel -gt 0)          { $sel-- }; break }
                ([ConsoleKey]::DownArrow) { if ($sel -lt $count - 1) { $sel++ }; break }
                ([ConsoleKey]::Home)      { $sel = 0;            break }
                ([ConsoleKey]::End)       { $sel = $count - 1;   break }
                ([ConsoleKey]::Enter)     { return $sel }
                ([ConsoleKey]::Escape)    { return -1 }
            }
            if ($key.KeyChar -eq 'q' -or $key.KeyChar -eq 'Q') { return -1 }
        }
    } finally {
        Show-Cursor
    }
}

# ----------------------------------------------------------------
#  HELPERS DE UI
# ----------------------------------------------------------------
function Msg-Ok([string]$T)   { Write-Host "  ${BGREEN}[OK]$R  $T" }
function Msg-Err([string]$T)  { Write-Host "  ${BRED}[ER]$R  $T" }
function Msg-Info([string]$T) { Write-Host "  ${BCYAN}[i]$R   $T" }
function Msg-Warn([string]$T) { Write-Host "  ${BYELLOW}[!]$R   $T" }

function Show-Header([string]$Title) {
    Write-Host ""
    Write-Host "  $ACCENT${BOLD}-- $Title --$R"
    Write-Host ""
}

function Wait-Key {
    Write-Host ""
    Write-Host -NoNewline "  ${DIM}Enter para volver al menu...$R"
    [Console]::ReadKey($true) | Out-Null
}

# ----------------------------------------------------------------
#  ACCIONES
# ----------------------------------------------------------------
function Action-Convertir {
    Show-Header "Convertir archivo .md"

    try {
        Add-Type -AssemblyName System.Windows.Forms -ErrorAction Stop
        $dlg = New-Object System.Windows.Forms.OpenFileDialog
        $dlg.Title            = "Seleccionar archivo Markdown"
        $dlg.Filter           = "Archivos Markdown (*.md)|*.md|Todos los archivos (*.*)|*.*"
        $dlg.InitialDirectory = [Environment]::GetFolderPath('MyDocuments')

        [Console]::Clear()
        Msg-Info "Selecciona el archivo .md en el dialogo de Windows..."
        Write-Host ""

        if ($dlg.ShowDialog() -eq 'OK') {
            $mdPath = $dlg.FileName
            Write-Host ""
            Msg-Info "Archivo : $mdPath"
            Write-Host ""
            & python "$SCRIPT_DIR\convertir.py" $mdPath
        } else {
            Msg-Warn "Seleccion cancelada."
        }
    } catch {
        # Fallback: input manual
        Write-Host -NoNewline "  Ruta del archivo .md: "
        $mdPath = (Read-Host).Trim('"').Trim("'")
        if ($mdPath -and (Test-Path $mdPath)) {
            & python "$SCRIPT_DIR\convertir.py" $mdPath
        } else {
            Msg-Err "Archivo no encontrado: $mdPath"
        }
    }
}

function Action-Batch {
    Show-Header "Conversion masiva"

    try {
        Add-Type -AssemblyName System.Windows.Forms -ErrorAction Stop
        $dlg = New-Object System.Windows.Forms.FolderBrowserDialog
        $dlg.Description        = "Selecciona la carpeta con archivos .md"
        $dlg.ShowNewFolderButton = $false

        [Console]::Clear()
        Msg-Info "Selecciona la carpeta en el dialogo de Windows..."
        Write-Host ""

        if ($dlg.ShowDialog() -eq 'OK') {
            $folder = $dlg.SelectedPath
            Write-Host ""
            Msg-Info "Carpeta : $folder"
            Write-Host ""
            & python "$SCRIPT_DIR\batch_convert.py" --input $folder
        } else {
            Msg-Warn "Seleccion cancelada."
        }
    } catch {
        Write-Host -NoNewline "  Ruta de la carpeta: "
        $folder = (Read-Host).Trim('"').Trim("'")
        if ($folder -and (Test-Path $folder)) {
            & python "$SCRIPT_DIR\batch_convert.py" --input $folder
        } else {
            Msg-Err "Carpeta no encontrada: $folder"
        }
    }
}

function Action-Plantillas {
    Show-Header "Plantillas disponibles"

    $tplDir = Join-Path $SCRIPT_DIR "Plantillas en Drive"
    if (-not (Test-Path $tplDir)) {
        Msg-Err "Carpeta 'Plantillas en Drive' no encontrada."
        return
    }

    $files = Get-ChildItem "$tplDir\*.docx" -ErrorAction SilentlyContinue
    if ($files.Count -eq 0) {
        Msg-Warn "No hay plantillas .docx en la carpeta."
    } else {
        foreach ($f in $files) {
            $size = "{0:N0} KB" -f ($f.Length / 1KB)
            Write-Host "  ${BGREEN}[=]$R  $($f.Name)  $DIM($size)$R"
        }
    }
}

function Action-Verificar {
    Show-Header "Verificar entorno"

    # Python
    try {
        $pyVer = & python --version 2>&1
        Msg-Ok "Python      : $pyVer"
    } catch {
        Msg-Err "Python no encontrado en PATH"
    }

    # python-docx
    $docxVer = & python -c "import docx; print(docx.__version__)" 2>&1
    if ($LASTEXITCODE -eq 0) {
        Msg-Ok "python-docx : $docxVer"
    } else {
        Msg-Err "python-docx no instalado  ->  pip install python-docx"
    }

    # Plantilla principal
    $tpl = Join-Path $SCRIPT_DIR "Plantillas en Drive\Plantilla_Ryndem.docx"
    if (Test-Path $tpl) {
        Msg-Ok "Plantilla   : Plantilla_Ryndem.docx encontrada"
    } else {
        Msg-Warn "Plantilla_Ryndem.docx no encontrada en 'Plantillas en Drive'"
    }

    # Scripts del core
    Write-Host ""
    foreach ($s in @('convertir.py', 'batch_convert.py', 'core\converter.py', 'core\validator.py')) {
        if (Test-Path (Join-Path $SCRIPT_DIR $s)) {
            Msg-Ok "$s"
        } else {
            Msg-Err "$s  -- no encontrado"
        }
    }
}

# ----------------------------------------------------------------
#  LOOP PRINCIPAL
# ----------------------------------------------------------------
try {
    while ($true) {
        $choice = Select-Option -Options $MENU_OPTIONS

        if ($choice -lt 0) {
            Write-Host ""
            Write-Host "  ${DIM}Hasta luego.$R"
            Write-Host ""
            exit 0
        }

        [Console]::Clear()

        switch ($choice) {
            0 { Action-Convertir  }
            1 { Action-Batch      }
            2 { Action-Plantillas }
            3 { Action-Verificar  }
            4 {
                Write-Host ""
                Write-Host "  ${DIM}Hasta luego.$R"
                Write-Host ""
                exit 0
            }
        }

        Wait-Key
    }
} finally {
    Show-Cursor
}
