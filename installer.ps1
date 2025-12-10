# PowerShell installer+builder for a portable EPL_Polling_GUI.exe on clean Windows.
$ErrorActionPreference = "Stop"
Set-StrictMode -Version Latest

# --- Config ---
$PythonVersion = "3.11.9"
$PlaywrightVersion = "1.57.0" # 1.48.0 недоступен для скачивания на PyPI
$Packages = @(
    "pyee==13.0.0",
    "typing_extensions==4.15.0",
    "openpyxl==3.1.5",
    "odfpy==1.4.1",
    "tkinterdnd2==0.4.2",
    "fpdf2==2.7.9",
    "pyinstaller==6.11.0"
)
$AppName = "elektor"

function Get-PythonInstallerUrl {
    param($Version)
    $arch = $env:PROCESSOR_ARCHITECTURE.ToLower()
    switch ($arch) {
        "amd64" { return "https://www.python.org/ftp/python/$Version/python-$Version-amd64.exe" }
        "arm64" { return "https://www.python.org/ftp/python/$Version/python-$Version-arm64.exe" }
        default { return "https://www.python.org/ftp/python/$Version/python-$Version.exe" }
    }
}

function Find-PythonExe {
    param($RequestedVersion)
    $candidates = @()

    $regPaths = @(
        "HKCU:\Software\Python\PythonCore\$RequestedVersion\InstallPath",
        "HKLM:\Software\Python\PythonCore\$RequestedVersion\InstallPath",
        "HKLM:\Software\WOW6432Node\Python\PythonCore\$RequestedVersion\InstallPath"
    )

    foreach ($rp in $regPaths) {
        try {
            $item = Get-Item $rp -ErrorAction Stop
            $pathVal = $item.GetValue("")
            if ($pathVal) {
                $exe = Join-Path $pathVal "python.exe"
                $candidates += $exe
            }
            $exeVal = $item.GetValue("ExecutablePath")
            if ($exeVal) { $candidates += $exeVal }
        } catch {
            continue
        }
    }

    $candidates += @(
        $PythonExe,
        (Join-Path $env:LOCALAPPDATA "elektor-python\python.exe"),
        (Join-Path $env:LocalAppData "Programs\Python\Python$($RequestedVersion.Replace('.',''))\python.exe"),
        (Join-Path $env:LocalAppData "Programs\Python\Python$($RequestedVersion.Replace('.',''))-arm64\python.exe"),
        (Join-Path $env:LocalAppData "Programs\Python\Python311\python.exe"),
        (Join-Path $env:ProgramFiles "Python$($RequestedVersion.Replace('.',''))\python.exe"),
        (Join-Path $env:ProgramFiles "Python311\python.exe"),
        (Join-Path $env:ProgramFiles "Python311-arm64\python.exe"),
        (Join-Path ${env:ProgramFiles(x86)} "Python$($RequestedVersion.Replace('.',''))\python.exe")
    ) | Where-Object { $_ -and $_ -ne "" }

    foreach ($p in $candidates) {
        if (Test-Path $p) { return $p }
    }

    $probe = Get-ChildItem -Path $env:LocalAppData,$env:ProgramFiles,${env:ProgramFiles(x86)} -Filter python.exe -Recurse -ErrorAction SilentlyContinue |
        Where-Object { $_.FullName -match "Python$($RequestedVersion.Replace('.',''))" } |
        Select-Object -First 1
    if ($probe) {
        return $probe.FullName
    }
    return $null
}

# --- Paths ---
$Root = Split-Path -Parent $MyInvocation.MyCommand.Definition
$Resources = Join-Path $Root "resources"
$ScriptToPack = Join-Path $Resources "gui_app.py"
$IconPath = Join-Path $Resources "app.ico"
Set-Location $Root
$PyDir = Join-Path $env:LOCALAPPDATA "elektor-python"
$PythonExe = $null
$InstallerPath = Join-Path $Root "python-installer.exe"

# --- Locate or install Python runtime (with Tk) ---
$foundExe = Find-PythonExe -RequestedVersion "3.11"
if ($foundExe) {
    $PythonExe = $foundExe
    Write-Host "==> Using existing Python: $PythonExe"
} else {
    if (Test-Path $PyDir) { Remove-Item $PyDir -Recurse -Force }
    if (Test-Path $InstallerPath) { Remove-Item $InstallerPath -Force }
    New-Item -ItemType Directory -Force -Path $PyDir | Out-Null

    $arch = $env:PROCESSOR_ARCHITECTURE.ToLower()
    $localInstaller = $null
    if ($arch -eq "amd64") {
        $localInstaller = Join-Path $Resources "python\python-$PythonVersion-amd64.exe"
    } elseif ($arch -eq "arm64") {
        $localInstaller = Join-Path $Resources "python\python-$PythonVersion-arm64.exe"
    }

    if ($localInstaller -and (Test-Path $localInstaller)) {
        Write-Host "==> Using bundled Python installer: $localInstaller"
        Copy-Item -Force $localInstaller $InstallerPath
    } else {
        $pyUrl = Get-PythonInstallerUrl -Version $PythonVersion
        Write-Host "==> Downloading Python $PythonVersion installer ($pyUrl)"
        [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
        $maxAttempts = 3
        for ($i=1; $i -le $maxAttempts; $i++) {
            try {
                Invoke-WebRequest -Uri $pyUrl -OutFile $InstallerPath -UseBasicParsing
                break
            } catch {
                Write-Host "Download attempt $i failed: $($_.Exception.Message)" -ForegroundColor Yellow
                if ($i -eq $maxAttempts) { throw }
                Start-Sleep -Seconds 3
            }
        }
    }

    Write-Host "==> Installing local Python runtime (with Tk) to $PyDir"
    $installArgs = @(
        "/quiet",
        "InstallAllUsers=0",
        "Include_pip=1",
        "Include_tcltk=1",
        "PrependPath=0",
        "AppendPath=0",
        "SimpleInstall=1",
        "TargetDir=$PyDir"
    )
    $proc = Start-Process -FilePath $InstallerPath -ArgumentList $installArgs -NoNewWindow -PassThru -Wait
    if ($proc.ExitCode -ne 0) { throw "Python installer failed with exit code $($proc.ExitCode)" }
    try {
        Remove-Item $InstallerPath -Force -ErrorAction Stop
    } catch {
        Write-Host "Installer cleanup skipped (access denied); will ignore."
    }
    $PythonExe = Join-Path $PyDir "python.exe"
}

# Find python.exe (TargetDir sometimes ignored on ARM/AMD64).
$foundExe = Find-PythonExe -RequestedVersion "3.11"
if ($foundExe) { $PythonExe = $foundExe }

if (-not (Test-Path $PythonExe)) {
    Write-Host "Python 3.11 not found, scanning for any python.exe..." -ForegroundColor Yellow
    $probeAny = Get-ChildItem -Path $env:LOCALAPPDATA,$env:ProgramFiles,${env:ProgramFiles(x86)},$env:SystemDrive\ -Filter python.exe -Recurse -ErrorAction SilentlyContinue | Select-Object -First 1
    if ($probeAny) {
        $PythonExe = $probeAny.FullName
        Write-Host "Using detected Python: $PythonExe" -ForegroundColor Yellow
    }
}

if (-not (Test-Path $PythonExe)) {
    throw "Python runtime not found (installer may have failed). Install Python 3.11 locally and rerun."
}
$env:PATH = "$(Split-Path $PythonExe);$env:PATH"

$env:PATH = "$PyDir;$PyDir\Scripts;$env:PATH"

# --- Install packages ---
Write-Host "==> Installing packages (без playwright deps): $($Packages -join ', ')"
& $PythonExe -m pip install --no-warn-script-location $Packages
if ($LASTEXITCODE -ne 0) { throw "pip install failed with exit code $LASTEXITCODE" }

Write-Host "==> Installing playwright==$PlaywrightVersion (no-deps to skip greenlet build)"
& $PythonExe -m pip install --no-deps --no-warn-script-location "playwright==$PlaywrightVersion"
if ($LASTEXITCODE -ne 0) { throw "pip install playwright failed with exit code $LASTEXITCODE" }

# --- Install Chromium inside package ---
Write-Host "==> Downloading Chromium into package (PLAYWRIGHT_BROWSERS_PATH=0)"
$env:PLAYWRIGHT_BROWSERS_PATH = "0"
& $PythonExe -m playwright install chromium
if ($LASTEXITCODE -ne 0) { throw "playwright install failed with exit code $LASTEXITCODE" }

# --- Build with PyInstaller ---
$iconArgs = @()
if (Test-Path $IconPath) { $iconArgs = @("--icon", $IconPath) }
Write-Host "==> Building $AppName.exe"
Push-Location $Resources
& $PythonExe -m PyInstaller `
    --name $AppName `
    --onefile `
    --noconsole `
    --clean `
    --collect-all playwright `
    --collect-all openpyxl `
    --collect-all odf `
    --collect-all odfpy `
    --collect-all fpdf `
    --collect-all tkinterdnd2 `
    --collect-data playwright `
    --collect-submodules playwright `
    --add-data "$IconPath;." `
    @iconArgs `
    $ScriptToPack
if ($LASTEXITCODE -ne 0) { throw "pyinstaller failed with exit code $LASTEXITCODE" }
Pop-Location

$builtExe = Join-Path $Resources "dist\$AppName.exe"
if (-not (Test-Path $builtExe)) { throw "Built EXE not found at $builtExe" }
$targetExe = Join-Path $Root "$AppName.exe"
Copy-Item -Force $builtExe $targetExe
Write-Host "Copied to $targetExe"

# Cleanup build artifacts
Write-Host "==> Cleaning up build artifacts"
Get-ChildItem -Path $Resources -Recurse -Force -Include "__pycache__", "*.spec", "build", "dist" | ForEach-Object {
    try { Remove-Item $_.FullName -Recurse -Force -ErrorAction SilentlyContinue } catch {}
}
if (Test-Path $PyDir) { try { Remove-Item $PyDir -Recurse -Force -ErrorAction SilentlyContinue } catch {} }
if (Test-Path $InstallerPath) { try { Remove-Item $InstallerPath -Force -ErrorAction SilentlyContinue } catch {} }

Write-Host "Done: $targetExe"
