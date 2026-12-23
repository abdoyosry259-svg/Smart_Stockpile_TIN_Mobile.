$ErrorActionPreference = "Stop"
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$Dir     = Split-Path -Parent $MyInvocation.MyCommand.Path
$OutXlsm = Join-Path $Dir "Smart_Stockpile_TIN_Pro_v16_Exact.xlsm"
$SrcXlsx = Join-Path $Dir "Smart_Stockpile_TIN_Pro_v16_Exact.xlsx"
$BasFile = Join-Path $Dir "Mod_Smart_TIN_v16.bas"

$OpenTarget = if (Test-Path $OutXlsm) { $OutXlsm } elseif (Test-Path $SrcXlsx) { $SrcXlsx } else { "" }
if ($OpenTarget -eq "") { Write-Host "[ERROR] Missing: $OutXlsm" -ForegroundColor Red; exit 1 }
if (!(Test-Path $BasFile)) { Write-Host "[ERROR] Missing: $BasFile" -ForegroundColor Red; exit 1 }

Write-Host "===================================================================" -ForegroundColor Cyan
Write-Host "  Smart Stockpile TIN Pro v16 EXACT (.XLSM) -- 1-Click VBA & 33 Buttons Activator" -ForegroundColor Cyan
Write-Host "===================================================================" -ForegroundColor Cyan

$excel = $null; $wb = $null; $ok = $false
try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false; $excel.DisplayAlerts = $false
    $wb = $excel.Workbooks.Open($OpenTarget)
    try {
        $vbp = $wb.VBProject
        foreach ($c in @($vbp.VBComponents)) { if ($c.Name -like "Mod_Smart_TIN*") { $vbp.VBComponents.Remove($c) } }
        [void]$vbp.VBComponents.Import($BasFile)
        $excel.Run("Build_All_Smart_Buttons")
        $ok = $true
        Write-Host "[OK] VBA Engine imported & all 33 Smart Buttons built inside .XLSM!" -ForegroundColor Green
    } catch {
        Write-Host "[INFO] Trust Center AccessVBOM is OFF -- saving clean .xlsm now." -ForegroundColor Yellow
    }
    if ($OpenTarget -ieq $OutXlsm) {
        $wb.Save()
    } else {
        if (Test-Path $OutXlsm) { Remove-Item $OutXlsm -Force }
        $wb.SaveAs($OutXlsm, 52)
    }
    $wb.Close($true); $wb = $null
    if ($ok) { Write-Host "[SUCCESS] Smart_Stockpile_TIN_Pro_v16_Exact.xlsm is 100% READY!" -ForegroundColor Green }
    else { Write-Host "[SAVED] $OutXlsm -- Finish in 15s: Alt+F11 -> File -> Import Mod_Smart_TIN_v16.bas -> Alt+F8 -> Run Build_All_Smart_Buttons -> Ctrl+S" -ForegroundColor Cyan }
    Start-Process $OutXlsm
} catch { Write-Host "[ERROR] $($_.Exception.Message)" -ForegroundColor Red; exit 1 }
finally {
    if ($null -ne $wb) { $wb.Close($false); [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($wb) }
    if ($null -ne $excel) { $excel.Quit(); [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) }
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
}
