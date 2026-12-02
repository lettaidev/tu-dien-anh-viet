<#
.SYNOPSIS
  Run the EN->VI sentence regression set (test-cau.tsv) through TuDienAnhViet.bas in a hidden Word.

.DESCRIPTION
  Starts an invisible Word via COM, imports TuDienAnhViet.bas into a throwaway document,
  runs ChayKiemTra, prints FAIL rows from ket-qua-kiem-tra.txt and closes Word without saving.

  Exit codes:
    0  all requested rows pass (the known-wrong group "da-biet-loi" is not gated on a full run)
    1  at least one FAIL, or no rows ran
    2  Word refuses programmatic access to the VBA project (enable it once, see message)
    3  the macro reported ERR: (dictionary/test file not loaded, VBA runtime error) or no result file
    4  other Word/COM failure

.PARAMETER Group
  Only run rows of this group (first column of test-cau.tsv). Default: all rows.

.PARAMETER ShowPass
  Also print PASS rows.
#>
param(
    [string]$Group = "",
    [switch]$ShowPass
)

$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8

$root = Split-Path -Parent $PSScriptRoot
$bas = Join-Path $root 'TuDienAnhViet.bas'
$resultFile = Join-Path $root 'ket-qua-kiem-tra.txt'
$knownWrongGroup = 'da-biet-loi'
# Imported under a unique module name so Run() never resolves to the copy installed in Normal.dotm
$moduleName = 'TuDienAnhVietKiemTra'

function Invoke-RegressionRun {
    $word = $null
    $doc = $null
    $ownsWord = $false
    $exitCode = 4

    try {
        if (-not (Test-Path $bas)) {
            Write-Host "Module not found: $bas" -ForegroundColor Red
            return $exitCode
        }
        if (Test-Path $resultFile) { Remove-Item $resultFile -Force }

        # Only quit Word at the end if this script started a new WINWORD process
        # (never close a Word session the user already had open).
        $pidsBefore = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object { $_.Id })
        $word = New-Object -ComObject Word.Application
        $pidsAfter = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object { $_.Id })
        $ownsWord = @($pidsAfter | Where-Object { $pidsBefore -notcontains $_ }).Count -gt 0
        if (-not $ownsWord) {
            # COM attached to an existing Word: never hide it or run test code inside the user's session.
            Write-Host "Word COM attached to an already running Word instead of starting a new one; aborting." -ForegroundColor Red
            return $exitCode
        }
        $word.Visible = $false
        $word.DisplayAlerts = 0
        $doc = $word.Documents.Add()

        try {
            $component = $doc.VBProject.VBComponents.Import($bas)
            $component.Name = $moduleName
        }
        catch {
            Write-Host "Word does not allow programmatic access to the VBA project." -ForegroundColor Yellow
            Write-Host "Enable it once: Word > File > Options > Trust Center > Trust Center Settings >"
            Write-Host "  Macro Settings > tick 'Trust access to the VBA project object model'."
            Write-Host "(This script never changes that setting itself.)  Detail: $($_.Exception.Message)"
            $exitCode = 2
            return $exitCode
        }

        # Word COM declares Run arguments ByRef, so PowerShell must pass [ref] values.
        $groupArg = $Group
        $summary = [string]$word.Run("$moduleName.ChayKiemTra", [ref]$groupArg)

        if ($summary.StartsWith('ERR:')) {
            Write-Host $summary -ForegroundColor Red
            $exitCode = 3
            return $exitCode
        }

        # The macro reads test-cau.tsv and writes the result next to the dictionary (DUONG_DAN_TU_DIEN).
        if (-not (Test-Path $resultFile)) {
            Write-Host "No result file at $resultFile. Does DUONG_DAN_TU_DIEN in the .bas point to this repo folder?" -ForegroundColor Red
            $exitCode = 3
            return $exitCode
        }
        $rows = @(Get-Content -Path $resultFile -Encoding UTF8 | Where-Object { $_ -and -not $_.StartsWith('#') })
        if ($rows.Count -eq 0) {
            Write-Host "No test rows ran (summary $summary). Check the -Group name." -ForegroundColor Red
            $exitCode = 1
            return $exitCode
        }

        $gatedFails = 0
        $groupTotals = [ordered]@{}
        foreach ($row in $rows) {
            $cols = $row -split "`t"
            $status, $grp = $cols[0], $cols[1]
            if (-not $groupTotals.Contains($grp)) { $groupTotals[$grp] = @(0, 0) }
            $groupTotals[$grp][1]++
            if ($status -eq 'PASS') {
                $groupTotals[$grp][0]++
                if ($ShowPass) { Write-Host "PASS [$grp] $($cols[2])  =>  $($cols[3])" -ForegroundColor DarkGreen }
                continue
            }
            if ($Group -or $grp -ne $knownWrongGroup) { $gatedFails++ }
            Write-Host "FAIL [$grp] $($cols[2])" -ForegroundColor Red
            Write-Host "     got:      $($cols[3])"
            Write-Host "     expected: $($cols[4])"
        }

        Write-Host ""
        foreach ($g in $groupTotals.Keys) {
            Write-Host ("{0,-14} {1}/{2}" -f $g, $groupTotals[$g][0], $groupTotals[$g][1])
        }
        Write-Host "TOTAL          $summary   (result file: $resultFile)"

        $exitCode = if ($gatedFails -gt 0) { 1 } else { 0 }
    }
    catch {
        Write-Host "Regression run failed: $($_.Exception.Message)" -ForegroundColor Red
        $exitCode = 4
    }
    finally {
        if ($doc) {
            try { $doc.Close([ref]0) } catch { Write-Host "Could not close test document: $($_.Exception.Message)" }
            [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($doc)
        }
        if ($word) {
            if ($ownsWord) { try { $word.Quit([ref]0) } catch { Write-Host "Could not quit Word: $($_.Exception.Message)" } }
            [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($word)
        }
        [GC]::Collect()
        [GC]::WaitForPendingFinalizers()
    }
    return $exitCode
}

exit (Invoke-RegressionRun)
