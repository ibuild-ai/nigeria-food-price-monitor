param([string]$Workbook, [string]$OutDir)
# Opens the workbook in Excel, recalculates, saves cached values, and exports
# sheet snapshots as PNG (range -> picture -> chart -> PNG) plus a dashboard PDF.
$ErrorActionPreference = "Stop"
$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false
$xl.DisplayAlerts = $false
try {
  $wb = $xl.Workbooks.Open($Workbook)
  $xl.CalculateFull()
  $d = $wb.Worksheets.Item("Dashboard")
  "KPIs: " + (($d.Range("B8:E8").Value2) -join " | ")
  "Ranks: " + (($wb.Worksheets.Item("Commodity Summary").Range("L2:L27").Value2) -join ",")
  "Top3: " + $d.Range("H8").Text + " | basket: " + (($wb.Worksheets.Item("Food Basket").Range("F5:F12").Value2) -join ",")
  $s = $wb.Worksheets.Item("Commodity Summary")
  $errs = 0
  foreach ($c in $s.UsedRange.Cells) { if ($c.Text -like "#*") { $errs++ } }
  "Summary error cells: $errs"

  function Snap($sheet, $addr, $file) {
    $sheet.Activate()
    $rng = $sheet.Range($addr)
    for ($t = 0; $t -lt 5; $t++) { try { $rng.CopyPicture(1, 2) | Out-Null; break } catch { Start-Sleep -Milliseconds 700 } }
    $co = $sheet.ChartObjects().Add(0, 0, $rng.Width, $rng.Height)
    $co.Activate()
    $co.Chart.ChartArea.Format.Line.Visible = 0
    Start-Sleep -Milliseconds 400
    $co.Chart.Paste()
    $co.Chart.Export($file) | Out-Null
    $co.Delete()
  }
  $d.Activate()
  $xl.ActiveWindow.Zoom = 100
  Snap $d "A1:L36" (Join-Path $OutDir "excel-dashboard.png")
  Snap $wb.Worksheets.Item("YoY Heatmap") "A1:H31" (Join-Path $OutDir "excel-heatmap.png")
  Snap $wb.Worksheets.Item("Commodity Summary") "A1:L27" (Join-Path $OutDir "excel-summary.png")
  $d.Activate()
  $d.Range("A1").Select() | Out-Null
  $wb.Save()
  $d.PageSetup.Orientation = 2
  $d.PageSetup.Zoom = $false
  $d.PageSetup.FitToPagesWide = 1
  $d.PageSetup.FitToPagesTall = 1
  $d.ExportAsFixedFormat(0, (Join-Path $OutDir "excel-dashboard.pdf"))
  $wb.Close($true)
} finally {
  $xl.Quit()
  [System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl) | Out-Null
}
