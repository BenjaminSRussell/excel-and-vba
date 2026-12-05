# Runs the MatchProductionToDemand logic in REAL Excel through COM (Excel's own Range.Sort, End(xlUp), cell/date
# coercion via Evaluate(DATEVALUE/VALUE)) on the fixture workbooks made by tests/parity.py, saving <name>.excel.xlsx.
# The VBA project itself cannot be imported without enabling "Trust access to the VBA project object model"
# (a security setting we do not touch), so the macro body is transcribed 1:1 into COM calls here.
param([string]$Dir, [int]$N = 40)
$ErrorActionPreference = 'Stop'
$m = [System.Reflection.Missing]::Value
$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false; $xl.DisplayAlerts = $false
function SetV($cell, $v) { [void][System.__ComObject].InvokeMember('Value2', [Reflection.BindingFlags]::SetProperty, $null, $cell, @([object]$v)) }
function Sheet($wb, $name) { foreach ($s in $wb.Worksheets) { if ($s.Name -ieq $name) { return $s } }; return $null }
function ToDouble($v) { if ($null -eq $v) { return 0.0 }; if ($v -is [string]) { $r = $xl.Evaluate("VALUE(""$v"")"); if ($r -is [int] -and $r -lt 0) { throw "Type mismatch" }; return [double]$r }; return [double]$v }
function ToDate($v) { if ($null -eq $v) { return 0.0 }; if ($v -is [string]) { $r = $xl.Evaluate("DATEVALUE(""$v"")"); if ($r -isnot [double] -and $r -isnot [int]) { throw "Type mismatch" }; return [double]$r }; return [double]$v }
$ok = 0; $skipped = 0
try {
  for ($i = 0; $i -lt $N; $i++) {
    $src = Join-Path $Dir "rand$i.xlsx"; if (-not (Test-Path $src)) { continue }
    $wb = $xl.Workbooks.Open($src)
    try {
      $wd = Sheet $wb 'Demand'; $wp = Sheet $wb 'Production'
      $ld = $wd.Cells($wd.Rows.Count, 1).End(-4162).Row; $lp = $wp.Cells($wp.Rows.Count, 1).End(-4162).Row
      if ($ld -lt 2 -or $lp -lt 2) { throw "no rows" }
      $wr = Sheet $wb 'Reconciliation Report'
      if ($null -eq $wr) { $wr = $wb.Worksheets.Add([System.Reflection.Missing]::Value, $wb.Worksheets.Item($wb.Worksheets.Count)); $wr.Name = 'Reconciliation Report' } else { $wr.Cells.Clear() | Out-Null }
      $h = 'Demand ID','Demand Quantity','Fulfillment Quantity','Production ID','Production Quantity'
      for ($c = 0; $c -lt 5; $c++) { SetV ($wr.Cells(1, $c + 1)) ($h[$c]) }
      $wr.Rows(1).Font.Bold = $true
      $next = 2
      $wd.Range("A2:D$ld").Sort($wd.Columns(3), 1, $m, $m, 1, $m, 1, 2) | Out-Null
      $wp.Range("A2:D$lp").Sort($wp.Columns(3), 1, $m, $m, 1, $m, 1, 2) | Out-Null
      $rem = @{}; $lots = @{}
      for ($d = 2; $d -le $ld; $d++) { $lots[$d] = ''; if ($null -ne $wd.Cells($d, 4).Value2 -and "$($wd.Cells($d, 4).Value2)" -ne '') { $rem[$d] = 0.0 } else { $rem[$d] = ToDouble $wd.Cells($d, 2).Value2 } }
      for ($p = 2; $p -le $lp; $p++) {
        $pid_ = "$($wp.Cells($p, 1).Value2)"; $pq = ToDouble $wp.Cells($p, 2).Value2; $pdate = ToDate $wp.Cells($p, 3).Value2; $prem = $pq
        for ($d = 2; $d -le $ld; $d++) {
          if ($prem -le 0) { break }
          $ddate = ToDate $wd.Cells($d, 3).Value2
          if ($rem[$d] -gt 0 -and $pdate -le $ddate) {
            $f = [Math]::Min($prem, $rem[$d]); $rem[$d] -= $f; $prem -= $f
            if ($lots[$d] -eq '') { $lots[$d] = $pid_ } else { $lots[$d] = $lots[$d] + ', ' + $pid_ }
            SetV ($wr.Cells($next, 1)) ($wd.Cells($d, 1).Value2); SetV ($wr.Cells($next, 2)) ($wd.Cells($d, 2).Value2)
            SetV ($wr.Cells($next, 3)) ($f); SetV ($wr.Cells($next, 4)) ($pid_); SetV ($wr.Cells($next, 5)) ($pq)
            $next++
            if ($rem[$d] -le 0) { SetV ($wd.Cells($d, 4)) ($lots[$d]); $wd.Range($wd.Cells($d, 1), $wd.Cells($d, 4)).Interior.Color = 144 + 238 * 256 + 144 * 65536 }
          }
        }
        $c4 = $wp.Cells($p, 4); [void][System.__ComObject].InvokeMember("Value2", [Reflection.BindingFlags]::SetProperty, $null, $c4, @([object]$prem))
      }
      $wb.SaveAs((Join-Path $Dir "rand$i.excel.xlsx"), 51); $ok++
    } catch { $skipped++ ; "case ${i}: $($_.Exception.Message) $($_.InvocationInfo.PositionMessage)" | Write-Host }
    finally { $wb.Close($false) | Out-Null }
  }
} finally { $xl.Quit(); [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl) }
"excel cases saved: $ok, errored/skipped: $skipped"
