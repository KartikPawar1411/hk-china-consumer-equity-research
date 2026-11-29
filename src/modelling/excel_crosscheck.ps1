# Optional QC: recalculate the model in Microsoft Excel and compare every output with the
# LibreOffice results in data/processed/model_outputs.json. Windows + Excel only.
# Usage (from repo root):  powershell -ExecutionPolicy Bypass -File src/modelling/excel_crosscheck.ps1
$p = (Resolve-Path "model\consumer_equity_model.xlsx").Path
$spec = Get-Content "model\run_spec.json" -Raw | ConvertFrom-Json
$lo = (Get-Content "data\processed\model_outputs.json" -Raw | ConvertFrom-Json).base
$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false; $xl.DisplayAlerts = $false
$rx = '^''([^'']+)''!\$?([A-Z]+)\$?(\d+)$'
$n = 0; $bad = 0
try {
  $wb = $xl.Workbooks.Open($p, 0, $true)
  $xl.CalculateFullRebuild()
  foreach ($prop in $spec.outputs.PSObject.Properties) {
    $m = [regex]::Match($prop.Value, $rx)
    $e = $wb.Worksheets.Item($m.Groups[1].Value).Range($m.Groups[2].Value + $m.Groups[3].Value).Value2
    $l = $lo.($prop.Name); $n++
    if (($e -is [double]) -and ($l -is [double] -or $l -is [int] -or $l -is [long] -or $l -is [decimal])) {
      if ([math]::Abs($e - $l) -gt 1e-6 * [math]::Max(1, [math]::Abs($l))) { $bad++; "DIFF $($prop.Name): Excel $e vs LibreOffice $l" }
    } elseif ("$e" -ne "$l") { $bad++; "DIFF $($prop.Name): Excel '$e' vs LibreOffice '$l'" }
  }
  $wb.Close($false)
} finally { $xl.Quit(); [System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl) | Out-Null }
"$n outputs compared; $bad differences"
