# Planken Excel Add-in Uninstallation Script

Write-Host "========================================" -ForegroundColor Cyan
Write-Host "Uninstalling Planken Add-in from Excel" -ForegroundColor Cyan
Write-Host "========================================" -ForegroundColor Cyan
Write-Host ""

# Detect Office version
$officeVersions = @(
    @{Path = "HKLM:\SOFTWARE\Microsoft\Office\16.0\Excel\InstallRoot"; Version = "16.0"},
    @{Path = "HKLM:\SOFTWARE\Microsoft\Office\15.0\Excel\InstallRoot"; Version = "15.0"},
    @{Path = "HKLM:\SOFTWARE\Microsoft\Office\14.0\Excel\InstallRoot"; Version = "14.0"},
    @{Path = "HKLM:\SOFTWARE\WOW6432Node\Microsoft\Office\16.0\Excel\InstallRoot"; Version = "16.0"},
    @{Path = "HKLM:\SOFTWARE\WOW6432Node\Microsoft\Office\15.0\Excel\InstallRoot"; Version = "15.0"},
    @{Path = "HKLM:\SOFTWARE\WOW6432Node\Microsoft\Office\14.0\Excel\InstallRoot"; Version = "14.0"}
)

$foundVersion = $null
foreach ($version in $officeVersions) {
    if (Test-Path $version.Path) {
        $foundVersion = $version
        break
    }
}

if (-not $foundVersion) {
    Write-Host "WARNING: Could not detect Office version automatically." -ForegroundColor Yellow
    Write-Host "Will use version 16.0" -ForegroundColor Yellow
    $foundVersion = @{Version = "16.0"}
}

$majorVersion = $foundVersion.Version
$regPath = "HKCU:\Software\Microsoft\Office\$majorVersion\Excel\Options"

Write-Host "Searching for installed add-in..." -ForegroundColor Yellow

if (-not (Test-Path $regPath)) {
    Write-Host "Add-in not found (registry key does not exist)" -ForegroundColor Yellow
    exit 0
}

# Find parameters mentioning Planken
$params = Get-ItemProperty -Path $regPath -ErrorAction SilentlyContinue | 
    Get-Member -MemberType NoteProperty | 
    Where-Object { $_.Name -like "OPEN*" }

$found = $false
foreach ($param in $params) {
    $value = (Get-ItemProperty -Path $regPath).$($param.Name)
    if ($value -like "*Planken.vsto*" -or $value -like "*Planken*") {
        Write-Host "Found installation in parameter: $($param.Name)" -ForegroundColor Cyan
        Write-Host "Value: $value" -ForegroundColor Gray
        
        $response = Read-Host "Remove this parameter? (Y/N)"
        if ($response -eq "Y" -or $response -eq "y") {
            Remove-ItemProperty -Path $regPath -Name $param.Name -Force
            if ($?) {
                Write-Host "[OK] Parameter $($param.Name) removed" -ForegroundColor Green
                $found = $true
            } else {
                Write-Host "ERROR: Failed to remove parameter" -ForegroundColor Red
            }
        }
    }
}

if (-not $found) {
    Write-Host "Planken add-in not found in registry" -ForegroundColor Yellow
} else {
    Write-Host ""
    Write-Host "========================================" -ForegroundColor Green
    Write-Host "[OK] Add-in removed!" -ForegroundColor Green
    Write-Host "========================================" -ForegroundColor Green
    Write-Host ""
    Write-Host "Restart Excel to apply changes" -ForegroundColor Yellow
}
