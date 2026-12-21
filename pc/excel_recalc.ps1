# Opens each workbook in Excel, recalculates and saves, so the formula results are stored in the file
# (openpyxl writes formulas without results). Skips a workbook that is already open in Excel.
# Usage: powershell -File excel_recalc.ps1 "path1.xlsx" "path2.xlsx" ...
param([Parameter(ValueFromRemainingArguments = $true)][string[]]$Paths)
$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false; $xl.DisplayAlerts = $false
try {
  foreach ($p in $Paths) {
    try {
      $fs = [System.IO.File]::Open($p, 'Open', 'ReadWrite', 'None'); $fs.Close()
    } catch { Write-Output "SKIPPED (open elsewhere): $p"; continue }
    $wb = $xl.Workbooks.Open($p)
    $xl.CalculateFull()
    $wb.Save(); $wb.Close($false)
    Write-Output "recalculated: $p"
  }
} finally {
  $xl.Quit(); [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
}
