
# SMART TOOLS: Portable One-Click Installer
$scriptPath = $PSScriptRoot
$dllPath = Join-Path $scriptPath "SmartTools_Core.dll"
$clsid = "{6F863920-7F21-4D4A-9E12-32B0A3C26123}"
$progId = "SmartTools.ExcelAddIn"

Write-Host "--- Initializing Smart Tools Installation ---" -ForegroundColor Cyan
Write-Host "Target DLL: $dllPath"

if (-not (Test-Path $dllPath)) {
    Write-Host "ERROR: SmartTools_Core.dll not found in the installer folder!" -ForegroundColor Red
    pause
    exit
}

# Define Registry Paths (Current User Classes)
$classesPath = "HKCU:\Software\Classes"
$progIdPath = "$classesPath\$progId"
$clsidPath = "$classesPath\CLSID\$clsid"

# 1. Create ProgID
Write-Host "Configuring ProgID..." -ForegroundColor Gray
if (-not (Test-Path $progIdPath)) { New-Item $progIdPath -Force }
Set-ItemProperty $progIdPath -Name "(Default)" -Value "SmartTools.SmartToolsAddIn"
if (-not (Test-Path "$progIdPath\CLSID")) { New-Item "$progIdPath\CLSID" -Force }
Set-ItemProperty "$progIdPath\CLSID" -Name "(Default)" -Value $clsid

# 2. Create CLSID Entry
Write-Host "Configuring CLSID..." -ForegroundColor Gray
if (-not (Test-Path $clsidPath)) { New-Item $clsidPath -Force }
Set-ItemProperty $clsidPath -Name "(Default)" -Value "SmartTools.SmartToolsAddIn"

# 3. InprocServer32 (The Engine)
Write-Host "Linking to .NET Runtime..." -ForegroundColor Gray
$inprocPath = "$clsidPath\InprocServer32"
if (-not (Test-Path $inprocPath)) { New-Item $inprocPath -Force }
Set-ItemProperty $inprocPath -Name "(Default)" -Value "mscoree.dll"
Set-ItemProperty $inprocPath -Name "ThreadingModel" -Value "Both"
Set-ItemProperty $inprocPath -Name "Class" -Value "SmartTools.SmartToolsAddIn"
Set-ItemProperty $inprocPath -Name "Assembly" -Value "SmartTools_Core, Version=0.0.0.0, Culture=neutral, PublicKeyToken=null"
Set-ItemProperty $inprocPath -Name "RuntimeVersion" -Value "v4.0.30319"
Set-ItemProperty $inprocPath -Name "CodeBase" -Value "file:///$($dllPath.Replace('\', '/'))"

# 4. Version Subkey
$versionPath = "$inprocPath\0.0.0.0"
if (-not (Test-Path $versionPath)) { New-Item $versionPath -Force }
Set-ItemProperty $versionPath -Name "Class" -Value "SmartTools.SmartToolsAddIn"
Set-ItemProperty $versionPath -Name "Assembly" -Value "SmartTools_Core, Version=0.0.0.0, Culture=neutral, PublicKeyToken=null"
Set-ItemProperty $versionPath -Name "RuntimeVersion" -Value "v4.0.30319"
Set-ItemProperty $versionPath -Name "CodeBase" -Value "file:///$($dllPath.Replace('\', '/'))"

# 5. ProgId Subkey
if (-not (Test-Path "$clsidPath\ProgId")) { New-Item "$clsidPath\ProgId" -Force }
Set-ItemProperty "$clsidPath\ProgId" -Name "(Default)" -Value $progId

# 6. Excel Integration
Write-Host "Linking to Excel Ribbon..." -ForegroundColor Gray
$addInPath = "HKCU:\Software\Microsoft\Office\Excel\Addins\$progId"
if (-not (Test-Path $addInPath)) { New-Item $addInPath -Force }
Set-ItemProperty $addInPath -Name "FriendlyName" -Value "Smart Tools (Pro)"
Set-ItemProperty $addInPath -Name "Description" -Value "Advanced Find & Replace with formatting preservation"
Set-ItemProperty $addInPath -Name "LoadBehavior" -Value 3
Set-ItemProperty $addInPath -Name "CommandLineSafe" -Value 1

Write-Host "--- INSTALLATION SUCCESSFUL! ---" -ForegroundColor Green
Write-Host "Please close and restart all Excel windows." -ForegroundColor Yellow
