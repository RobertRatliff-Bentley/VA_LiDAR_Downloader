<#
    VA LiDAR Downloader - Installer
    Created by Robert Ratliff

    Installs every Python library VA_LiDAR_Downloader.py needs into MicroStation 2026's
    Python (PowerPlatformPython) and copies the macro into a WorkSet Macros folder.

    Uses the bundled .\wheels folder when present (works offline / behind the VDOT proxy),
    otherwise downloads from PyPI.

    Usage (normally just double-click Install_VA_LiDAR.bat):
        .\install.ps1 [-PythonExe <path>] [-MacroFolder <path>] [-SkipOptional] [-Online] [-NoPause]
#>
[CmdletBinding()]
param(
    [string]$PythonExe = "",
    [string]$MacroFolder = "",
    [switch]$SkipOptional,
    [switch]$Online,
    [switch]$NoPause
)

# "Continue": pip writes harmless warnings to stderr, which "Stop" would turn into fatal errors.
$ErrorActionPreference = "Continue"
$here      = Split-Path -Parent $MyInvocation.MyCommand.Path
$wheelDir  = Join-Path $here "wheels"
$reqFile   = Join-Path $here "requirements.txt"
$optFile   = Join-Path $here "requirements-optional.txt"
$conFile   = Join-Path $here "constraints.txt"
$macroFile = Join-Path $here "macro\VA_LiDAR_Downloader.py"
$vbaFile   = Join-Path $here "macro\VA_LiDAR_Downloader.mvba"
$logFile   = Join-Path $env:TEMP "VA_LiDAR_Install.log"

function Write-Step($msg)  { Write-Host ""; Write-Host "==> $msg" -ForegroundColor Cyan }
function Write-Ok($msg)    { Write-Host "    [OK]   $msg" -ForegroundColor Green }
function Write-Warn2($msg) { Write-Host "    [WARN] $msg" -ForegroundColor Yellow }
function Write-Err($msg)   { Write-Host "    [FAIL] $msg" -ForegroundColor Red }

function Finish([int]$code) {
    try { Stop-Transcript | Out-Null } catch {}
    Write-Host ""
    Write-Host "Log file: $logFile"
    if (-not $NoPause) { Read-Host "Press Enter to close" | Out-Null }
    exit $code
}

try { Start-Transcript -Path $logFile -Force | Out-Null } catch {}

Write-Host "=============================================================" -ForegroundColor Blue
Write-Host "  VA LiDAR Downloader - Python Library Installer"              -ForegroundColor Blue
Write-Host "  Created by Robert Ratliff"                                    -ForegroundColor Blue
Write-Host "=============================================================" -ForegroundColor Blue

# --- 1. Administrator check -------------------------------------------------------------
Write-Step "Checking permissions"
$isAdmin = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()
           ).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
if ($isAdmin) { Write-Ok "Running as Administrator" }
else { Write-Warn2 "Not running as Administrator - installing into C:\ProgramData may fail. Use Install_VA_LiDAR.bat." }

# --- 2. MicroStation must be closed (it locks numpy/pyproj DLLs) ---------------------------
Write-Step "Checking that MicroStation is closed"
while (Get-Process -Name "microstation" -ErrorAction SilentlyContinue) {
    Write-Warn2 "MicroStation is running. Save your work and close it, then press Enter (or type S to skip this check)."
    $ans = Read-Host
    if ($ans -match '^[sS]') { break }
}
Write-Ok "Ready"

# --- 3. Locate MicroStation's Python ----------------------------------------------------
Write-Step "Locating MicroStation's Python"
if (-not $PythonExe) {
    $candidates = @(
        "C:\ProgramData\Bentley\PowerPlatformPython\python\python.exe",
        "$env:ProgramData\Bentley\PowerPlatformPython\python\python.exe",
        "$env:LOCALAPPDATA\Bentley\PowerPlatformPython\python\python.exe"
    )
    foreach ($c in $candidates) { if (Test-Path $c) { $PythonExe = $c; break } }
}
if (-not $PythonExe -or -not (Test-Path $PythonExe)) {
    Write-Err "MicroStation Python not found. Run MicroStation once with Python enabled, or pass -PythonExe <path>."
    Finish 1
}
$pyVer = (& $PythonExe -c "import sys;print('%d.%d' % sys.version_info[:2])").Trim()
Write-Ok "$PythonExe (Python $pyVer)"
if ($pyVer -ne "3.12") { Write-Warn2 "Expected Python 3.12 (MicroStation 2026). Bundled wheels may not match; will fall back to PyPI." }

# --- 4. Make sure pip works --------------------------------------------------------------
Write-Step "Checking pip"
& $PythonExe -m pip --version 2>$null | Out-Null
if ($LASTEXITCODE -ne 0) {
    Write-Warn2 "pip not available - bootstrapping with ensurepip"
    & $PythonExe -m ensurepip --upgrade
    if ($LASTEXITCODE -ne 0) { Write-Err "Could not install pip."; Finish 1 }
}
Write-Ok ((& $PythonExe -m pip --version 2>$null) -join " ")

$pipCommon = @("-m", "pip", "install", "--disable-pip-version-check", "--no-warn-script-location",
               "--only-binary=:all:", "-c", $conFile)
$haveWheels = (-not $Online) -and (Test-Path $wheelDir) -and
              ((Get-ChildItem $wheelDir -Filter *.whl -ErrorAction SilentlyContinue | Measure-Object).Count -gt 0)

function Install-Packages([string[]]$pipArgs, [string]$label) {
    if ($haveWheels) {
        Write-Host "    Installing $label from bundled wheels (offline)..."
        & $PythonExe @pipCommon "--no-index" "--find-links" $wheelDir @pipArgs
        if ($LASTEXITCODE -eq 0) { return $true }
        Write-Warn2 "Offline install incomplete - retrying from PyPI"
    } else {
        Write-Host "    Installing $label from PyPI (internet required)..."
    }
    & $PythonExe @pipCommon @pipArgs
    return ($LASTEXITCODE -eq 0)
}

# --- 5. Required libraries ---------------------------------------------------------------
Write-Step "Installing required libraries (numpy, pyproj, laspy, lazrs, matplotlib, contourpy, Pillow)"
if (Install-Packages @("-r", $reqFile) "required libraries") { Write-Ok "Required libraries installed" }
else { Write-Err "Required libraries failed to install. See the log."; Finish 1 }

# --- 6. Optional libraries (never fatal) -------------------------------------------------
if (-not $SkipOptional) {
    Write-Step "Installing optional accelerators (rasterio, scipy)"
    foreach ($pkg in (Get-Content $optFile | Where-Object { $_ -and -not $_.StartsWith("#") })) {
        $pkg = $pkg.Trim()
        if (Install-Packages @($pkg) $pkg) { Write-Ok "$pkg installed" }
        else { Write-Warn2 "$pkg could not be installed - the app will use its built-in fallback" }
    }
}

# --- 7. Verify imports -------------------------------------------------------------------
Write-Step "Verifying libraries"
$verify = @'
import importlib
req = ["numpy", "pyproj", "laspy", "lazrs", "matplotlib", "contourpy", "PIL", "PyQt5"]
opt = ["rasterio", "scipy"]
bad = 0
for name in req + opt:
    try:
        m = importlib.import_module(name)
        print("    [OK]   %-11s %s" % (name, getattr(m, "__version__", "")))
    except Exception as e:
        tag = "FAIL" if name in req else "--  "
        bad += name in req
        print("    [%s] %-11s %s" % (tag, name, "not installed (optional)" if name in opt else e))
try:
    import laspy
    assert laspy.LazBackend.Lazrs.is_available()
    print("    [OK]   LAZ decompression available")
except Exception:
    print("    [FAIL] LAZ decompression (lazrs) unavailable"); bad += 1
raise SystemExit(1 if bad else 0)
'@
$verify | & $PythonExe -
$verifyOk = ($LASTEXITCODE -eq 0)

# --- 8. Copy the macro -------------------------------------------------------------------
Write-Step "Installing macros (VA_LiDAR_Downloader.py and VA_LiDAR_Downloader.mvba)"
if (-not (Test-Path $macroFile) -and -not (Test-Path $vbaFile)) {
    Write-Warn2 "No macros found in the package - skipping"
} else {
    if (-not $MacroFolder) {
        $found = @(Get-ChildItem "C:\ProgramData\Bentley\MicroStation 2026\Configuration\WorkSpaces\*\WorkSets\*\Standards\Macros" `
                       -Directory -ErrorAction SilentlyContinue | Select-Object -ExpandProperty FullName)
        if ($found.Count -eq 0) {
            Write-Warn2 "No WorkSet Macros folder found automatically."
            $MacroFolder = Read-Host "    Enter a Macros folder path (blank to skip)"
        } else {
            Write-Host "    Choose where to install the macro:"
            for ($i = 0; $i -lt $found.Count; $i++) { Write-Host ("      [{0}] {1}" -f ($i + 1), $found[$i]) }
            Write-Host "      [0] Skip"
            $sel = Read-Host "    Number (default 1)"
            if (-not $sel) { $sel = "1" }
            if ($sel -match '^\d+$' -and [int]$sel -ge 1 -and [int]$sel -le $found.Count) { $MacroFolder = $found[[int]$sel - 1] }
        }
    }
    if ($MacroFolder) {
        New-Item -ItemType Directory -Force -Path $MacroFolder | Out-Null
        foreach ($src in @($macroFile, $vbaFile)) {
            if (-not (Test-Path $src)) { Write-Warn2 "$(Split-Path -Leaf $src) not found in the package - skipping"; continue }
            $name = Split-Path -Leaf $src
            $dest = Join-Path $MacroFolder $name
            if (Test-Path $dest) {
                try { Copy-Item $dest "$dest.bak" -Force -ErrorAction Stop; Write-Ok "Backed up existing $name to $name.bak" }
                catch { Write-Warn2 "Could not back up $name (is it loaded in MicroStation?)" }
            }
            try { Copy-Item $src $dest -Force -ErrorAction Stop; Write-Ok "Copied to $dest" }
            catch { Write-Err "Could not copy $name - close MicroStation and rerun. $_" }
        }
    } else {
        Write-Warn2 "Macro copy skipped"
    }
}

Write-Host ""
if ($verifyOk) {
    Write-Host "Installation complete. Start MicroStation and run VA_LiDAR_Downloader.py from the Python Manager," -ForegroundColor Green
    Write-Host "or the VBA version with the key-in:  vba run [VA_LiDAR_Downloader]modMain.Main" -ForegroundColor Green
    Finish 0
} else {
    Write-Err "One or more required libraries failed verification. See the log."
    Finish 1
}
