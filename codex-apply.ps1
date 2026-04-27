param(
    [string]$ProjectPath = ".",
    [string]$PatchFile,
    [switch]$Clipboard,
    [switch]$CheckOnly,
    [switch]$UseGitApply = $true,
    [switch]$NoBackup
)

$ErrorActionPreference = "Stop"

function Write-Info($msg) { Write-Host "[INFO] $msg" -ForegroundColor Cyan }
function Write-Ok($msg)   { Write-Host "[OK]   $msg" -ForegroundColor Green }
function Write-Warn2($msg){ Write-Host "[WARN] $msg" -ForegroundColor Yellow }
function Write-Err2($msg) { Write-Host "[ERR]  $msg" -ForegroundColor Red }

function Pause-End {
    Write-Host ""
    Write-Host "Presioná ENTER para cerrar..." -ForegroundColor Magenta
    Read-Host
}

function Test-CommandExists([string]$Name) {
    return $null -ne (Get-Command $Name -ErrorAction SilentlyContinue)
}

function Get-PatchText {
    param([string]$PatchFile, [bool]$Clipboard)

    if ($PatchFile) {
        if (-not (Test-Path -LiteralPath $PatchFile)) {
            throw "No existe el archivo de parche: $PatchFile"
        }
        return Get-Content -LiteralPath $PatchFile -Raw -Encoding UTF8
    }

    if ($Clipboard) {
        if (-not (Get-Command Get-Clipboard -ErrorAction SilentlyContinue)) {
            throw "Get-Clipboard no está disponible en esta versión de PowerShell."
        }
        return Get-Clipboard -Raw
    }

    if (Get-Command Get-Clipboard -ErrorAction SilentlyContinue) {
        return Get-Clipboard -Raw
    }

    throw "Indicá -PatchFile o usá -Clipboard en una consola compatible."
}

try {
    $resolvedProject = (Resolve-Path -LiteralPath $ProjectPath).Path
    Write-Info "Proyecto: $resolvedProject"

    $patchText = Get-PatchText -PatchFile $PatchFile -Clipboard $Clipboard.IsPresent

    if ([string]::IsNullOrWhiteSpace($patchText)) {
        throw "El parche está vacío."
    }

    if ($patchText -notmatch "(?m)^(diff --git |--- |\*\*\* )") {
        Write-Warn2 "No parece un patch/diff estándar. Igual voy a intentar aplicarlo."
    }

    $tempPatch = Join-Path $env:TEMP ("codex-patch-" + [guid]::NewGuid().ToString() + ".patch")
    Set-Content -LiteralPath $tempPatch -Value $patchText -Encoding UTF8
    Write-Info "Patch temporal: $tempPatch"

    Push-Location $resolvedProject

    try {
        if ($UseGitApply -and (Test-CommandExists "git")) {

            Write-Info "Usando git apply"

            & git apply --check $tempPatch

            if ($LASTEXITCODE -ne 0) {
                throw "git apply --check encontró conflictos."
            }

            Write-Ok "El parche pasa la validación."

            if ($CheckOnly) {
                Write-Ok "Modo verificación: no se hicieron cambios."
                Pause-End
                return
            }

            & git apply --reject --whitespace=nowarn $tempPatch

            if ($LASTEXITCODE -ne 0) {
                throw "git apply no pudo aplicar todo el parche. Revisá archivos .rej si se generaron."
            }

            Write-Ok "Parche aplicado correctamente."
            Write-Host ""
            Write-Host "Siguiente paso recomendado:" -ForegroundColor White
            Write-Host "  git diff" -ForegroundColor Gray
            Write-Host "  o bien abrí el proyecto BV6 y probá compilar." -ForegroundColor Gray
        }
        else {
            throw "No encontré git. Instalá Git for Windows y volvé a ejecutar el script."
        }
    }
    finally {
        Pop-Location

        if (Test-Path -LiteralPath $tempPatch) {
            Remove-Item -LiteralPath $tempPatch -Force -ErrorAction SilentlyContinue
        }
    }

    Pause-End
}
catch {
    Write-Err2 $_.Exception.Message
    Pause-End
    exit 1
}