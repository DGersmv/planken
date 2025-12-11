# Planken Excel Add-in Installation Script
# Requires administrator rights

Write-Host "========================================" -ForegroundColor Cyan
Write-Host "Installing Planken Add-in for Excel" -ForegroundColor Cyan
Write-Host "========================================" -ForegroundColor Cyan
Write-Host ""

# Check if files exist
$vstoPath = Join-Path $PSScriptRoot "bin\Debug\Planken.vsto"
$dllPath = Join-Path $PSScriptRoot "bin\Debug\Planken.dll"

if (-not (Test-Path $vstoPath)) {
    Write-Host "ERROR: Planken.vsto file not found at:" -ForegroundColor Red
    Write-Host $vstoPath -ForegroundColor Red
    Write-Host ""
    Write-Host "Make sure the project is built (bin\Debug\Planken.vsto should exist)" -ForegroundColor Yellow
    exit 1
}

if (-not (Test-Path $dllPath)) {
    Write-Host "ERROR: Planken.dll file not found at:" -ForegroundColor Red
    Write-Host $dllPath -ForegroundColor Red
    exit 1
}

Write-Host "[OK] Add-in files found" -ForegroundColor Green
Write-Host ""

# Detect Office version
Write-Host "Detecting Microsoft Office version..." -ForegroundColor Yellow

$officeVersions = @(
    @{Path = "HKLM:\SOFTWARE\Microsoft\Office\16.0\Excel\InstallRoot"; Version = "16.0"; Name = "Office 2016/2019/365"},
    @{Path = "HKLM:\SOFTWARE\Microsoft\Office\15.0\Excel\InstallRoot"; Version = "15.0"; Name = "Office 2013"},
    @{Path = "HKLM:\SOFTWARE\Microsoft\Office\14.0\Excel\InstallRoot"; Version = "14.0"; Name = "Office 2010"},
    @{Path = "HKLM:\SOFTWARE\WOW6432Node\Microsoft\Office\16.0\Excel\InstallRoot"; Version = "16.0"; Name = "Office 2016/2019/365 (32-bit)"},
    @{Path = "HKLM:\SOFTWARE\WOW6432Node\Microsoft\Office\15.0\Excel\InstallRoot"; Version = "15.0"; Name = "Office 2013 (32-bit)"},
    @{Path = "HKLM:\SOFTWARE\WOW6432Node\Microsoft\Office\14.0\Excel\InstallRoot"; Version = "14.0"; Name = "Office 2010 (32-bit)"}
)

$foundVersion = $null
foreach ($version in $officeVersions) {
    if (Test-Path $version.Path) {
        $foundVersion = $version
        Write-Host "[OK] Found version: $($version.Name)" -ForegroundColor Green
        break
    }
}

if (-not $foundVersion) {
    Write-Host "WARNING: Could not detect Office version automatically." -ForegroundColor Yellow
    Write-Host "Will use version 16.0 (Office 2016/2019/365)" -ForegroundColor Yellow
    $foundVersion = @{Version = "16.0"; Name = "Office (assumed 2016/2019/365)"}
}

$majorVersion = $foundVersion.Version
Write-Host ""

# Registry path
$regPath = "HKCU:\Software\Microsoft\Office\$majorVersion\Excel\Options"

Write-Host "Registry path: $regPath" -ForegroundColor Cyan
Write-Host ""

# Create registry key if it doesn't exist
if (-not (Test-Path $regPath)) {
    Write-Host "Creating registry key..." -ForegroundColor Yellow
    New-Item -Path $regPath -Force | Out-Null
    Write-Host "[OK] Key created" -ForegroundColor Green
}

# Find existing OPEN parameters
Write-Host "Checking for existing add-ins..." -ForegroundColor Yellow
$existingParams = Get-ItemProperty -Path $regPath -ErrorAction SilentlyContinue | 
    Get-Member -MemberType NoteProperty | 
    Where-Object { $_.Name -like "OPEN*" } |
    Select-Object -ExpandProperty Name

# Check if add-in is already installed
$alreadyInstalled = $false
foreach ($paramName in $existingParams) {
    $value = (Get-ItemProperty -Path $regPath).$paramName
    if ($value -like "*Planken.vsto*") {
        Write-Host "Found existing installation in parameter: $paramName" -ForegroundColor Yellow
        Write-Host ""
        $response = Read-Host "Add-in is already installed. Reinstall? (Y/N)"
        if ($response -eq "Y" -or $response -eq "y") {
            Remove-ItemProperty -Path $regPath -Name $paramName -Force
            Write-Host "[OK] Old installation removed" -ForegroundColor Green
        } else {
            Write-Host "Installation cancelled." -ForegroundColor Yellow
            exit 0
        }
        $alreadyInstalled = $true
        break
    }
}

# Find free parameter name
if (-not $alreadyInstalled) {
    $counter = 1
    $paramName = "OPEN"
    while (Get-ItemProperty -Path $regPath -Name $paramName -ErrorAction SilentlyContinue) {
        $paramName = "OPEN$counter"
        $counter++
    }
} else {
    $paramName = "OPEN"
    $counter = 1
    while (Get-ItemProperty -Path $regPath -Name $paramName -ErrorAction SilentlyContinue) {
        $paramName = "OPEN$counter"
        $counter++
    }
}

# Install add-in
Write-Host ""
Write-Host "Installing add-in..." -ForegroundColor Yellow
Write-Host "Registry parameter: $paramName" -ForegroundColor Cyan
Write-Host "File path: $vstoPath" -ForegroundColor Cyan

$regValue = "/R `"$vstoPath`""
Set-ItemProperty -Path $regPath -Name $paramName -Value $regValue -Type String

if ($?) {
    Write-Host ""
    Write-Host "========================================" -ForegroundColor Green
    Write-Host "[OK] Add-in successfully installed!" -ForegroundColor Green
    Write-Host "========================================" -ForegroundColor Green
    Write-Host ""
    Write-Host "Next steps:" -ForegroundColor Yellow
    Write-Host "1. Close Excel if it's open" -ForegroundColor White
    Write-Host "2. Start Excel again" -ForegroundColor White
    Write-Host "3. Check for '227 Tools' tab in the ribbon" -ForegroundColor White
    Write-Host ""
    Write-Host "If add-in doesn't appear:" -ForegroundColor Yellow
    Write-Host "- Make sure VSTO Runtime is installed" -ForegroundColor White
    Write-Host "- Check Excel security settings" -ForegroundColor White
    Write-Host "- See ИНСТРУКЦИЯ_ПО_УСТАНОВКЕ.md for details" -ForegroundColor White
    Write-Host ""
} else {
    Write-Host ""
    Write-Host "ERROR: Failed to install add-in" -ForegroundColor Red
    Write-Host "Check registry access permissions" -ForegroundColor Red
    exit 1
}
