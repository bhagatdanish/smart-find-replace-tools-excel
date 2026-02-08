
# SMART TOOLS: Non-Admin COM Registration Script
$dllPath = "C:\Users\bhaga\Downloads\adil\SmartTools_DLL\bin\SmartTools_Core.dll"
$clsid = "{6F863920-7F21-4D4A-9E12-32B0A3C26123}"
$progId = "SmartTools.ExcelAddIn"

Write-Host "Registering COM Add-in for current user..." -ForegroundColor Cyan

# Define Registry Paths (Current User Classes)
$classesPath = "HKCU:\Software\Classes"
$progIdPath = "$classesPath\$progId"
$clsidPath = "$classesPath\CLSID\$clsid"

# 1. Create ProgID
if (-not (Test-Path $progIdPath)) { New-Item $progIdPath -Force }
Set-ItemProperty $progIdPath -Name "(Default)" -Value "SmartTools.SmartToolsAddIn"
if (-not (Test-Path "$progIdPath\CLSID")) { New-Item "$progIdPath\CLSID" -Force }
Set-ItemProperty "$progIdPath\CLSID" -Name "(Default)" -Value $clsid

# 2. Create CLSID Entry
if (-not (Test-Path $clsidPath)) { New-Item $clsidPath -Force }
Set-ItemProperty $clsidPath -Name "(Default)" -Value "SmartTools.SmartToolsAddIn"

# 3. InprocServer32
$inprocPath = "$clsidPath\InprocServer32"
if (-not (Test-Path $inprocPath)) { New-Item $inprocPath -Force }
Set-ItemProperty $inprocPath -Name "(Default)" -Value "mscoree.dll"
Set-ItemProperty $inprocPath -Name "ThreadingModel" -Value "Both"
Set-ItemProperty $inprocPath -Name "Class" -Value "SmartTools.SmartToolsAddIn"
Set-ItemProperty $inprocPath -Name "Assembly" -Value "SmartTools_Core, Version=0.0.0.0, Culture=neutral, PublicKeyToken=null"
Set-ItemProperty $inprocPath -Name "RuntimeVersion" -Value "v4.0.30319"
Set-ItemProperty $inprocPath -Name "CodeBase" -Value "file:///$($dllPath.Replace('\', '/'))"

# 4. InprocServer32 Version Subkey
$versionPath = "$inprocPath\0.0.0.0"
if (-not (Test-Path $versionPath)) { New-Item $versionPath -Force }
Set-ItemProperty $versionPath -Name "Class" -Value "SmartTools.SmartToolsAddIn"
Set-ItemProperty $versionPath -Name "Assembly" -Value "SmartTools_Core, Version=0.0.0.0, Culture=neutral, PublicKeyToken=null"
Set-ItemProperty $versionPath -Name "RuntimeVersion" -Value "v4.0.30319"
Set-ItemProperty $versionPath -Name "CodeBase" -Value "file:///$($dllPath.Replace('\', '/'))"

# 5. ProgId Subkey under CLSID
if (-not (Test-Path "$clsidPath\ProgId")) { New-Item "$clsidPath\ProgId" -Force }
Set-ItemProperty "$clsidPath\ProgId" -Name "(Default)" -Value $progId

# 6. Ensure Excel Add-in Key exists (already should, but to be safe)
$addInPath = "HKCU:\Software\Microsoft\Office\Excel\Addins\$progId"
if (-not (Test-Path $addInPath)) { New-Item $addInPath -Force }
Set-ItemProperty $addInPath -Name "FriendlyName" -Value "Smart Tools (Native DLL)"
Set-ItemProperty $addInPath -Name "Description" -Value "Advanced tools for Excel"
Set-ItemProperty $addInPath -Name "LoadBehavior" -Value 3
Set-ItemProperty $addInPath -Name "CommandLineSafe" -Value 1

Write-Host "Registration SUCCESSFUL! Please RESTART Excel." -ForegroundColor Green
