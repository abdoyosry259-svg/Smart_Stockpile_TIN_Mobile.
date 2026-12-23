<#
.SYNOPSIS
    Smart Stockpile TIN v11 Mobile <-> Smart_Stockpile_TIN_Pro_v16_Exact.xlsm One-Click Sync Engine
.DESCRIPTION
    Safely imports Smart_TIN_v11_Sync.json into Smart_Stockpile_TIN_Pro_v16_Exact.xlsm (or .xlsx):
      1. Optional Project Identity -> 02_Settings!C6:C10
      2. Master Log -> 03_Master_Log (Input cols only, zero formula overwrites!)
      3. Gate Tickets -> 09_Gate_Tickets_Log
      4. FDT Compaction Lab -> 10_FDT_Quality_Log
    Creates an automatic timestamped backup before saving and prevents COM Int32->String errors.
#>
[CmdletBinding()]
param([string]$ExcelFile = "", [string]$JsonFile = "")
$ErrorActionPreference = "Stop"
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8

function Safe-Str { param($v); if ($null -eq $v) { return "" }; return [string]$v.ToString().Trim() }
function Safe-Dbl {
    param($v)
    if ($null -eq $v -or "$v".Trim() -eq "") { return [double]0.0 }
    $o = [double]0.0
    if ([double]::TryParse("$v", [System.Globalization.NumberStyles]::Any, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$o)) { return $o }
    return [double]0.0
}

$Dir = Split-Path -Parent $MyInvocation.MyCommand.Path
if ([string]::IsNullOrWhiteSpace($ExcelFile)) {
    $found = Get-ChildItem -Path $Dir -Filter "Smart_Stockpile_TIN_Pro_v16*.xls*" | Sort-Object Extension -Descending | Select-Object -First 1
    if ($null -eq $found) { Write-Host "[ERROR] Place Smart_Stockpile_TIN_Pro_v16_Exact.xlsm (or .xlsx) in this folder!" -ForegroundColor Red; exit 1 }
    $ExcelFile = $found.FullName
}
if ([string]::IsNullOrWhiteSpace($JsonFile)) {
    $j = Get-ChildItem -Path $Dir -Filter "*.json" | Sort-Object LastWriteTime -Descending | Select-Object -First 1
    if ($null -eq $j) { Write-Host "[ERROR] No .json sync file found in folder: $Dir" -ForegroundColor Red; exit 1 }
    $JsonFile = $j.FullName
}

Write-Host "=== Smart TIN v16 Exact Mobile -> v16 Exact XLSM One-Click Sync ===" -ForegroundColor Cyan
Write-Host "Excel Target : $ExcelFile"
Write-Host "JSON Source  : $JsonFile"

$ts = Get-Date -Format "yyyyMMdd_HHmmss"
$bak = "$ExcelFile.$ts.bak"
Copy-Item -Path $ExcelFile -Destination $bak -Force
Write-Host "[OK] Auto-Backup created: $bak" -ForegroundColor Green

$payload = (Get-Content -Path $JsonFile -Raw -Encoding UTF8) | ConvertFrom-Json
$logItems = @(); $tktItems = @(); $fdtItems = @()
if ($payload -is [System.Array]) { $logItems = $payload } else {
    if ($null -ne $payload.masterLog)   { $logItems = @($payload.masterLog) }
    if ($null -ne $payload.gateTickets) { $tktItems = @($payload.gateTickets) }
    if ($null -ne $payload.fdtLog)      { $fdtItems = @($payload.fdtLog) }
}

$excel = $null; $wb = $null
try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false; $excel.DisplayAlerts = $false
    $wb = $excel.Workbooks.Open($ExcelFile)

    # 1. Sync Optional Project Identity -> 02_Settings!C6:C10 (only if provided in JSON)
    if ($null -ne $payload.identity) {
        $wsSet = $wb.Worksheets.Item("02_Settings")
        if ((Safe-Str $payload.identity.projectName) -ne "") { $wsSet.Cells.Item(6,3).Value2  = [string](Safe-Str $payload.identity.projectName) }
        if ((Safe-Str $payload.identity.client) -ne "")      { $wsSet.Cells.Item(7,3).Value2  = [string](Safe-Str $payload.identity.client) }
        if ((Safe-Str $payload.identity.consultant) -ne "")  { $wsSet.Cells.Item(8,3).Value2  = [string](Safe-Str $payload.identity.consultant) }
        if ((Safe-Str $payload.identity.executor) -ne "")    { $wsSet.Cells.Item(9,3).Value2  = [string](Safe-Str $payload.identity.executor) }
        if ((Safe-Str $payload.identity.refNo) -ne "")       { $wsSet.Cells.Item(10,3).Value2 = [string](Safe-Str $payload.identity.refNo) }
    }

    # 1b. Sync Custom English Materials -> 02_Settings!A22:C23
    if ($null -ne $payload.customMaterials) {
        $wsSetM = $wb.Worksheets.Item("02_Settings")
        $cmList = @($payload.customMaterials)
        for ($ci = 0; $ci -lt [Math]::Min(2, $cmList.Count); $ci++) {
            $cm = $cmList[$ci]; $rr = 22 + $ci
            if ((Safe-Str $cm.name) -ne "") {
                $wsSetM.Cells.Item($rr, 1).Value2 = [string](Safe-Str $cm.name)
                $wsSetM.Cells.Item($rr, 2).Value2 = [double](Safe-Dbl $cm.density)
                $wsSetM.Cells.Item($rr, 3).Value2 = [double](Safe-Dbl $cm.bank)
            }
        }
    }

    # 2. Sync Master Log -> 03_Master_Log (Input cols: 1,2,3,5,6,7,8,9,10,11,12,13,14,19)
    $wsLog = $wb.Worksheets.Item("03_Master_Log")
    $exLog = @{}
    for ($r=6; $r -le 205; $r++) { $idv = Safe-Str ($wsLog.Cells.Item($r,1).Value2); if ($idv -ne "") { $exLog[$idv] = $r } }
    $aLog=0; $uLog=0
    foreach ($it in $logItems) {
        $sid = Safe-Str $it.id; if ($sid -eq "") { continue }
        if ($exLog.ContainsKey($sid)) { $tr = [int]$exLog[$sid]; $uLog++ } else {
            $tr = 6; while ($tr -le 205 -and (Safe-Str ($wsLog.Cells.Item($tr,1).Value2)) -ne "") { $tr++ }
            if ($tr -gt 205) { break }; $exLog[$sid] = $tr; $aLog++
        }
        $wsLog.Cells.Item($tr,1).Value2  = [string]$sid
        $wsLog.Cells.Item($tr,2).Value2  = [string](Safe-Str $it.wir)
        $wsLog.Cells.Item($tr,3).Value2  = [string]($(if((Safe-Str $it.date)-ne ""){Safe-Str $it.date}else{(Get-Date -Format "yyyy-MM-dd")}))
        $wsLog.Cells.Item($tr,5).Value2  = [string]($(if((Safe-Str $it.zone)-ne ""){Safe-Str $it.zone}else{"Zone A"}))
        $wsLog.Cells.Item($tr,6).Value2  = [string]("Mobile-v16")
        $wsLog.Cells.Item($tr,7).Value2  = [string](Safe-Str $it.material)
        $wsLog.Cells.Item($tr,8).Value2  = [string]($(if((Safe-Str $it.surveyType)-ne ""){Safe-Str $it.surveyType}else{"كومة جديدة | Stockpile"}))
        $wsSt = Safe-Str $it.wirStatus
        $xlSt = if ($wsSt -eq "Code A") { "معتمد | Approved" } elseif ($wsSt -eq "Code C") { "مرفوض | Rejected" } else { "قيد المراجعة | Under Review" }
        $wsLog.Cells.Item($tr,9).Value2  = [string]$xlSt
        $wsLog.Cells.Item($tr,10).Value2 = [double](Safe-Dbl $it.area2d)
        $wsLog.Cells.Item($tr,11).Value2 = [double](Safe-Dbl $it.area3d)
        $wsLog.Cells.Item($tr,12).Value2 = [double](Safe-Dbl $it.fillVol)
        $wsLog.Cells.Item($tr,13).Value2 = [double](Safe-Dbl $it.cutVol)
        $wsLog.Cells.Item($tr,14).Value2 = [double](Safe-Dbl $it.rockVol)
        $wsLog.Cells.Item($tr,19).Value2 = [double](Safe-Dbl $it.manualTickets)
    }

    # 3. Sync Gate Tickets -> 09_Gate_Tickets_Log (Input cols: 1..10)
    $aTkt = 0
    if ($tktItems.Count -gt 0) {
        $wsTkt = $wb.Worksheets.Item("09_Gate_Tickets_Log")
        $exTkt = @{}
        for ($r=6; $r -le 505; $r++) { $tv = Safe-Str ($wsTkt.Cells.Item($r,1).Value2); if ($tv -ne "") { $exTkt[$tv] = $r } }
        foreach ($tk in $tktItems) {
            $tNo = Safe-Str $tk.ticketNo; if ($tNo -eq "" -or $exTkt.ContainsKey($tNo)) { continue }
            $tr = 6; while ($tr -le 505 -and (Safe-Str ($wsTkt.Cells.Item($tr,1).Value2)) -ne "") { $tr++ }
            if ($tr -gt 505) { break }; $exTkt[$tNo] = $tr
            $wsTkt.Cells.Item($tr,1).Value2  = [string]$tNo
            $wsTkt.Cells.Item($tr,2).Value2  = [string](Safe-Str $tk.date)
            $wsTkt.Cells.Item($tr,3).Value2  = [string]($(if((Safe-Str $tk.time)-ne ""){Safe-Str $tk.time}else{"08:00"}))
            $wsTkt.Cells.Item($tr,4).Value2  = [string](Safe-Str $tk.surveyId)
            $wsTkt.Cells.Item($tr,5).Value2  = [string]($(if((Safe-Str $tk.zone)-ne ""){Safe-Str $tk.zone}else{"Zone A"}))
            $wsTkt.Cells.Item($tr,6).Value2  = [string]($(if((Safe-Str $tk.material)-ne ""){Safe-Str $tk.material}else{"Sand"}))
            $wsTkt.Cells.Item($tr,7).Value2  = [string](Safe-Str $tk.plate)
            $wsTkt.Cells.Item($tr,8).Value2  = [string](Safe-Str $tk.driver)
            $wsTkt.Cells.Item($tr,9).Value2  = [double](Safe-Dbl $tk.grossWt)
            $wsTkt.Cells.Item($tr,10).Value2 = [double](Safe-Dbl $tk.tareWt)
            $aTkt++
        }
    }

    # 4. Sync FDT Quality Lab -> 10_FDT_Quality_Log (Input cols: 1..9, 12, 13)
    $aFdt = 0
    if ($fdtItems.Count -gt 0) {
        $wsFdt = $wb.Worksheets.Item("10_FDT_Quality_Log")
        $exFdt = @{}
        for ($r=6; $r -le 205; $r++) { $fv = Safe-Str ($wsFdt.Cells.Item($r,1).Value2); if ($fv -ne "") { $exFdt[$fv] = $r } }
        foreach ($fd in $fdtItems) {
            $rep = Safe-Str $fd.reportNo; if ($rep -eq "" -or $exFdt.ContainsKey($rep)) { continue }
            $tr = 6; while ($tr -le 205 -and (Safe-Str ($wsFdt.Cells.Item($tr,1).Value2)) -ne "") { $tr++ }
            if ($tr -gt 205) { break }; $exFdt[$rep] = $tr
            $moist = Safe-Dbl $fd.moisture
            if ($moist -gt 1.0) { $moist = $moist / 100.0 } # Convert 8.5 -> 0.085 for Excel % formatting!
            $wsFdt.Cells.Item($tr,1).Value2  = [string]$rep
            $wsFdt.Cells.Item($tr,2).Value2  = [string](Safe-Str $fd.date)
            $wsFdt.Cells.Item($tr,3).Value2  = [string](Safe-Str $fd.surveyId)
            $wsFdt.Cells.Item($tr,4).Value2  = [string]($(if((Safe-Str $fd.zone)-ne ""){Safe-Str $fd.zone}else{"Zone A"}))
            $wsFdt.Cells.Item($tr,5).Value2  = [string](Safe-Str $fd.layer)
            $wsFdt.Cells.Item($tr,6).Value2  = [string]($(if((Safe-Str $fd.point)-ne ""){Safe-Str $fd.point}else{"PT-1"}))
            $wsFdt.Cells.Item($tr,7).Value2  = [double](Safe-Dbl $fd.mdd)
            $wsFdt.Cells.Item($tr,8).Value2  = [double](Safe-Dbl $fd.fdd)
            $wsFdt.Cells.Item($tr,9).Value2  = [double]$moist
            $wsFdt.Cells.Item($tr,12).Value2 = [string]($(if((Safe-Str $fd.lab)-ne ""){Safe-Str $fd.lab}else{"المختبر المعتمد"}))
            $wsFdt.Cells.Item($tr,13).Value2 = [string](Safe-Str $fd.notes)
            $aFdt++
        }
    }

    $wb.Save()
    Write-Host "[SUCCESS] Synced! MasterLog: +$aLog added / $uLog updated | Tickets: +$aTkt | FDT Lab: +$aFdt" -ForegroundColor Green
}
catch {
    Write-Host "[ERROR] Sync aborted safely (backup preserved): $($_.Exception.Message)" -ForegroundColor Red; exit 1
}
finally {
    if ($null -ne $wb) { $wb.Close($false); [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($wb) }
    if ($null -ne $excel) { $excel.Quit(); [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) }
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
}
