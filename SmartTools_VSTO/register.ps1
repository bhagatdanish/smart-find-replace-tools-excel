# Smart Tools Excel Add-in Registration Script
# Run this script as Administrator to register the Add-in for Excel

$AddInName = "SmartTools"
$ManifestPath = "$PSScriptRoot\bin\Release\SmartTools.vsto|vstolocal"
$RegistryPath = "HKCU:\Software\Microsoft\Office\Excel\Addins\$AddInName"

Write-Host "Registering Smart Tools Add-in..." -ForegroundColor Cyan

if (-not (Test-Path $RegistryPath)) {
    New-Item -Path $RegistryPath -Force | Out-Null
}

New-ItemProperty -Path $RegistryPath -Name "Description" -Value "Advanced productivity tools for Excel" -PropertyType String -Force | Out-Null
New-ItemProperty -Path $RegistryPath -Name "FriendlyName" -Value "Smart Tools" -PropertyType String -Force | Out-Null
New-ItemProperty -Path $RegistryPath -Name "Manifest" -Value $ManifestPath -PropertyType String -Force | Out-Null
New-ItemProperty -Path $RegistryPath -Name "LoadBehavior" -Value 3 -PropertyType DWord -Force | Out-Null

Write-Host "Success! Smart Tools has been registered." -ForegroundColor Green
Write-Host "Please restart Excel to see the new 'Smart Tools' tab."
