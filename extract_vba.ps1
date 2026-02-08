
$xlamPath = "C:\Users\bhaga\Downloads\adil\FindReplaceKeepFormat.xlam"
$outputPath = "C:\Users\bhaga\Downloads\adil\vba_source.txt"

Write-Host "Starting Excel to extract VBA (Verbose)..." -ForegroundColor Cyan

$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false

try {
    $workbook = $excel.Workbooks.Open($xlamPath)
    $vbaProject = $workbook.VBProject
    
    Write-Host "Project Name: $($vbaProject.Name)" -ForegroundColor Green
    Write-Host "Component Count: $($vbaProject.VBComponents.Count)" -ForegroundColor Green
    
    $code = ""
    foreach ($component in $vbaProject.VBComponents) {
        Write-Host "Reading Component: $($component.Name) (Type: $($component.Type))" -ForegroundColor Cyan
        $lineCount = $component.CodeModule.CountOfLines
        Write-Host "Lines: $lineCount" -ForegroundColor Cyan
        
        $code += "------------------------------------------`r`n"
        $code += "COMPONENT: $($component.Name) (Type: $($component.Type))`r`n"
        $code += "------------------------------------------`r`n"
        if ($lineCount -gt 0) {
            $code += $component.CodeModule.Lines(1, $lineCount)
        }
        else {
            $code += "[No code in this component]"
        }
        $code += "`r`n`r`n"
    }
    
    $code | Out-File -FilePath $outputPath -Encoding utf8
    if ($code.Length -gt 50) {
        Write-Host "SUCCESS! $outputPath contains code." -ForegroundColor Green
    }
    else {
        Write-Host "WARNING! Extracted code is very short/empty." -ForegroundColor Yellow
    }
}
catch {
    Write-Host "FAILED to extract VBA. Reason: $($_.Exception.Message)" -ForegroundColor Red
}
finally {
    if ($workbook) { $workbook.Close($false) }
    $excel.Quit()
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null
}
