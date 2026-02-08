
# SMART TOOLS: Uninstaller
$clsid = "{6F863920-7F21-4D4A-9E12-32B0A3C26123}"
$progId = "SmartTools.ExcelAddIn"

Write-Host "--- Uninstalling Smart Tools ---" -ForegroundColor Cyan

# Remove Excel Add-in Key
$addInPath = "HKCU:\Software\Microsoft\Office\Excel\Addins\$progId"
if (Test-Path $addInPath) { 
    Remove-Item $addInPath -Recurse -Force 
    Write-Host "Removed Excel Integration."
}

# Remove Class Keys
$classesPath = "HKCU:\Software\Classes"
$progIdPath = "$classesPath\$progId"
$clsidPath = "$classesPath\CLSID\$clsid"

if (Test-Path $progIdPath) { 
    Remove-Item $progIdPath -Recurse -Force 
    Write-Host "Removed ProgID."
}
if (Test-Path $clsidPath) { 
    Remove-Item $clsidPath -Recurse -Force 
    Write-Host "Removed CLSID."
}

Write-Host "--- UNINSTALL COMPLETE ---" -ForegroundColor Green
Write-Host "The DLL can now be safely deleted."
