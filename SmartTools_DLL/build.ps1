
# Smart Tools Standalone DLL Build Script

$csc = "C:\Windows\Microsoft.NET\Framework64\v4.0.30319\csc.exe"
$regasm = "C:\Windows\Microsoft.NET\Framework64\v4.0.30319\RegAsm.exe"

# Locate DLLs
$excelDll = (Get-ChildItem -Path "C:\Program Files\Microsoft Office" -Filter "Microsoft.Office.Interop.Excel.dll" -Recurse -ErrorAction SilentlyContinue | Select-Object -First 1 -ExpandProperty FullName)
$officeDll = (Get-ChildItem -Path "C:\Program Files\Microsoft Office" -Filter "OFFICE.dll" -Recurse -ErrorAction SilentlyContinue | Select-Object -First 1 -ExpandProperty FullName)

$extDll = "C:\Program Files\Microsoft Visual Studio\2022\Community\Common7\IDE\PublicAssemblies\extensibility.dll"
# Using /link (Embed Interop Types) for maximum compatibility across Excel versions
& $csc /target:library /out:bin\SmartTools_Core.dll /platform:x64 /link:"$excelDll" /link:"$officeDll" /reference:"$extDll" /reference:"System.dll" /reference:"System.Windows.Forms.dll" /reference:"System.Drawing.dll" /reference:"Microsoft.VisualBasic.dll" SmartTools_Vanilla.cs FindReplaceDialog.cs

if ($LASTEXITCODE -eq 0) {
    Write-Host "Successfully compiled DLL!" -ForegroundColor Green
    Write-Host "Registering for COM..." -ForegroundColor Cyan
    & $regasm /codebase bin\SmartTools_Vanilla.dll
    
    # Add to Excel Registry
    $regPath = "HKCU:\Software\Microsoft\Office\Excel\Addins\SmartTools.ExcelAddIn"
    if (-not (Test-Path $regPath)) { New-Item $regPath -Force }
    Set-ItemProperty $regPath -Name "FriendlyName" -Value "Smart Tools (Native DLL)"
    Set-ItemProperty $regPath -Name "Description" -Value "Advanced tools for Excel"
    Set-ItemProperty $regPath -Name "LoadBehavior" -Value 3
    Set-ItemProperty $regPath -Name "CommandLineSafe" -Value 1
    
    # Cleanup old incorrect key if exists
    $oldPath = "HKCU:\Software\Microsoft\Office\Excel\Addins\SmartTools.Vanilla"
    if (Test-Path $oldPath) { Remove-Item $oldPath -Recurse -Force }
    
    Write-Host "Registration Complete. Restart Excel to try." -ForegroundColor Green
}
else {
    Write-Host "Compilation Failed." -ForegroundColor Red
}
