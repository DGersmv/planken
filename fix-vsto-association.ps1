# Fix VSTO file association issue with Excel

Write-Host "========================================" -ForegroundColor Cyan
Write-Host "Fixing .vsto file association" -ForegroundColor Cyan
Write-Host "========================================" -ForegroundColor Cyan
Write-Host ""

# Remove .vsto association with Excel
Write-Host "Removing .vsto association with Excel..." -ForegroundColor Yellow

$vstoKey = "HKCU:\Software\Microsoft\Windows\CurrentVersion\Explorer\FileExts\.vsto"
if (Test-Path $vstoKey) {
    Remove-Item -Path $vstoKey -Recurse -Force -ErrorAction SilentlyContinue
    Write-Host "[OK] .vsto association removed" -ForegroundColor Green
} else {
    Write-Host "[INFO] .vsto association not found" -ForegroundColor Gray
}

# Remove add-in from Excel registry (if incorrectly installed)
Write-Host ""
Write-Host "Checking add-in installation in registry..." -ForegroundColor Yellow

$officeVersions = @("16.0", "15.0", "14.0")
foreach ($version in $officeVersions) {
    $regPath = "HKCU:\Software\Microsoft\Office\$version\Excel\Options"
    if (Test-Path $regPath) {
        $params = Get-ItemProperty -Path $regPath -ErrorAction SilentlyContinue | 
            Get-Member -MemberType NoteProperty | 
            Where-Object { $_.Name -like "OPEN*" }
        
        foreach ($param in $params) {
            $value = (Get-ItemProperty -Path $regPath).$($param.Name)
            if ($value -like "*Planken.vsto*") {
                Write-Host "Found installation in parameter: $($param.Name)" -ForegroundColor Cyan
                Write-Host "Value: $value" -ForegroundColor Gray
                
                $response = Read-Host "Remove this registry entry? (Y/N)"
                if ($response -eq "Y" -or $response -eq "y") {
                    Remove-ItemProperty -Path $regPath -Name $param.Name -Force
                    Write-Host "[OK] Entry removed" -ForegroundColor Green
                }
            }
        }
    }
}

Write-Host ""
Write-Host "========================================" -ForegroundColor Green
Write-Host "Done!" -ForegroundColor Green
Write-Host "========================================" -ForegroundColor Green
Write-Host ""
Write-Host "Recommendations:" -ForegroundColor Yellow
Write-Host "1. Close Excel completely" -ForegroundColor White
Write-Host "2. Use Visual Studio (F5) to run the add-in" -ForegroundColor White
Write-Host "3. DO NOT open .vsto file directly by double-clicking" -ForegroundColor White
Write-Host ""
